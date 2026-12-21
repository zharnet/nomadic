"""Чтение, проверка и сохранение исправленного экземпляра DOCX."""

from dataclasses import dataclass
from pathlib import Path
from shutil import copyfileobj
from tempfile import TemporaryFile
from zipfile import BadZipFile

from docx import Document
from docx.document import Document as WordDocument
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from docx.shared import RGBColor, Twips
from lxml.etree import XMLSyntaxError

from . import profile


class DocumentError(Exception):
    """Сообщение об ошибке, которое можно показать пользователю."""


@dataclass(frozen=True)
class Issue:
    location: str
    parameter: str
    actual: str
    expected: str


def _open_docx(path: Path) -> WordDocument:
    if path.suffix.casefold() != ".docx":
        raise DocumentError("Выберите документ с расширением .docx.")
    try:
        return Document(str(path))
    except (PackageNotFoundError, BadZipFile, KeyError, ValueError, XMLSyntaxError, OSError) as exc:
        raise DocumentError("Не удалось открыть DOCX. Проверьте формат и доступность файла.") from exc


def _format_mm(value):
    return f"{_number(round(value.mm, 2))} мм" if value is not None else "Не задано"


def _number(value):
    return f"{value:g}".replace(".", ",")


def _equal_length(actual, expected):
    return actual is not None and actual.twips == expected.twips


def _check_sections(document, fix):
    for index, section in enumerate(document.sections, 1):
        location = f"Раздел {index}"
        width, height = section.page_width, section.page_height
        if (
            not _equal_length(width, profile.PAGE_WIDTH)
            or not _equal_length(height, profile.PAGE_HEIGHT)
            or section.orientation != WD_ORIENT.PORTRAIT
        ):
            orientation = "книжная" if section.orientation == WD_ORIENT.PORTRAIT else "альбомная"
            size = (
                f"{_number(width.mm)} × {_number(height.mm)} мм, {orientation}"
                if width is not None and height is not None
                else "Не задано"
            )
            yield Issue(location, "Формат страницы", size, "A4, книжная")
            if fix:
                section.orientation = WD_ORIENT.PORTRAIT
                section.page_width = profile.PAGE_WIDTH
                section.page_height = profile.PAGE_HEIGHT

        for attribute, label, expected in profile.MARGINS:
            actual = getattr(section, attribute)
            if not _equal_length(actual, expected):
                yield Issue(location, label, _format_mm(actual), _format_mm(expected))
                if fix:
                    setattr(section, attribute, expected)


def _style_chain(style):
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style
        style = style.base_style


def _elements_in_styles(styles, tag):
    return [style.element.find(qn(tag)) for style in styles]


def _first_attribute(elements, child, attribute):
    """Ищет атрибут от прямого форматирования к стилям и умолчаниям."""
    path = "/".join(qn(part) for part in child.split("/"))
    for element in elements:
        if element is None:
            continue
        node = element.find(path)
        if node is not None:
            value = node.get(qn(attribute))
            if value is not None:
                return value
    return None


def _format_number(value):
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _eligible_paragraph(paragraph, styles):
    if not paragraph.text.strip():
        return False

    special_styles = ("heading", "title", "subtitle", "caption", "list", "toc", "index",
                      "заголовок", "название", "список", "оглавление", "подпись")
    if any(
        name.casefold().replace(" ", "").startswith(special_styles)
        for style in styles
        for name in (style.style_id, style.name or "")
    ):
        return False

    properties = [paragraph._p.pPr, *_elements_in_styles(styles, "w:pPr")]
    if _first_attribute(properties, "w:outlineLvl", "w:val") not in (None, "9"):
        return False
    if _first_attribute(properties, "w:numPr/w:numId", "w:val") not in (None, "0"):
        return False

    special_tags = {
        qn(tag) for tag in ("w:drawing", "w:pict", "w:instrText", "w:fldSimple", "m:oMath", "m:oMathPara")
    }
    return not any(node.tag in special_tags for node in paragraph._p.iter())


def _check_paragraph_format(paragraph, location, properties, fix):
    paragraph_format = paragraph.paragraph_format
    alignment = _first_attribute(properties, "w:jc", "w:val") or "left"
    if alignment != "both":
        labels = {"left": "По левому краю", "right": "По правому краю", "center": "По центру",
                  "start": "По началу строки", "end": "По концу строки",
                  "distribute": "Распределённое"}
        yield Issue(location, "Выравнивание", labels.get(alignment, alignment), "По ширине")
        if fix:
            paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    line = _format_number(_first_attribute(properties, "w:spacing", "w:line"))
    line_rule = _first_attribute(properties, "w:spacing", "w:lineRule") or "auto"
    if line_rule != "auto" or (line or 240) != round(profile.LINE_SPACING * 240):
        if line_rule == "auto":
            actual = _number((line or 240) / 240)
        elif line is None:
            actual = "Не задано"
        else:
            prefix = "Точно" if line_rule == "exact" else "Не менее"
            actual = f"{prefix} {_number(line / 20)} пт"
        yield Issue(location, "Межстрочный интервал", actual, _number(profile.LINE_SPACING))
        if fix:
            paragraph_format.line_spacing = profile.LINE_SPACING

    indent = _first_line_indent(properties)
    if indent != profile.FIRST_LINE_INDENT.twips:
        actual = f"{_number(round(Twips(indent).cm, 2))} см" if isinstance(indent, int) else indent
        yield Issue(location, "Абзацный отступ", actual, "1,25 см")
        if fix:
            paragraph_format.first_line_indent = profile.FIRST_LINE_INDENT
            indentation = paragraph._p.pPr.ind
            for name in ("w:firstLineChars", "w:hangingChars"):
                indentation.attrib.pop(qn(name), None)


def _first_line_indent(properties):
    for props in properties:
        if props is None:
            continue
        indentation = props.find(qn("w:ind"))
        if indentation is None:
            continue
        for field in ("w:hangingChars", "w:firstLineChars", "w:hanging", "w:firstLine"):
            value = _format_number(indentation.get(qn(field)))
            if value is not None:
                if field.endswith("Chars"):
                    return f"{_number(value / 100)} симв."
                return -value if field == "w:hanging" else value
    return 0


def _visible_runs(paragraph):
    for part in paragraph.iter_inner_content():
        runs = part.runs if hasattr(part, "runs") else [part]
        yield from (run for run in runs if run.text.strip())


def _effective_font(properties, script):
    theme_attribute = f"w:{script}Theme"
    name_attribute = f"w:{script}"
    for element in properties:
        if element is None or (fonts := element.find(qn("w:rFonts"))) is None:
            continue
        if fonts.get(qn(theme_attribute)) is not None:
            return "Шрифт темы"
        if (font := fonts.get(qn(name_attribute))) is not None:
            return font
    return None


def _effective_color(properties):
    for element in properties:
        if element is None or (color := element.find(qn("w:color"))) is None:
            continue
        if color.get(qn("w:themeColor")) is not None:
            return "Цвет темы"
        if (value := color.get(qn("w:val"))) is not None:
            return profile.TEXT_COLOR if value == "auto" else value.upper()
    return profile.TEXT_COLOR


def _set_font_name(run):
    run.font.name = profile.FONT_NAME
    fonts = run._r.rPr.rFonts
    for theme in ("w:asciiTheme", "w:hAnsiTheme"):
        fonts.attrib.pop(qn(theme), None)


def _format_font_values(values):
    return ", ".join(sorted(set(values)))


def _check_runs(paragraph, location, para_fonts, default_font, fix):
    bad_names, bad_sizes, bad_colors = [], [], []
    for run in _visible_runs(paragraph):
        char_fonts = _elements_in_styles(_style_chain(run.style), "w:rPr")
        layers = [run._r.rPr, *char_fonts, *para_fonts, default_font]
        names = [_effective_font(layers, script) for script in ("ascii", "hAnsi")]
        if any(name is None or name.casefold() != profile.FONT_NAME.casefold() for name in names):
            bad_names.extend(name or "Не задано" for name in names)
            if fix:
                _set_font_name(run)

        size = _format_number(_first_attribute(layers, "w:sz", "w:val"))
        if size != round(profile.FONT_SIZE.pt * 2):
            bad_sizes.append(f"{_number(size / 2)} пт" if size is not None else "Не задано")
            if fix:
                run.font.size = profile.FONT_SIZE

        color = _effective_color(layers)
        if color != profile.TEXT_COLOR:
            bad_colors.append(f"#{color}" if len(color) == 6 else color)
            if fix:
                run.font.color.rgb = RGBColor.from_string(profile.TEXT_COLOR)

    if bad_names:
        yield Issue(location, "Шрифт", _format_font_values(bad_names), profile.FONT_NAME)
    if bad_sizes:
        yield Issue(location, "Размер шрифта", _format_font_values(bad_sizes), "14 пт")
    if bad_colors:
        yield Issue(location, "Цвет текста", _format_font_values(bad_colors), "Чёрный")


def _inspect(document, fix=False):
    yield from _check_sections(document, fix)

    styles = document.styles.element
    default_paragraph = styles.find(f"{qn('w:docDefaults')}/{qn('w:pPrDefault')}/{qn('w:pPr')}")
    default_font = styles.find(f"{qn('w:docDefaults')}/{qn('w:rPrDefault')}/{qn('w:rPr')}")

    for index, paragraph in enumerate(document.paragraphs, 1):
        paragraph_styles = list(_style_chain(paragraph.style))
        if not _eligible_paragraph(paragraph, paragraph_styles):
            continue

        location = f"Абзац {index}"
        ppr = [paragraph._p.pPr, *_elements_in_styles(paragraph_styles, "w:pPr"), default_paragraph]
        fonts = _elements_in_styles(paragraph_styles, "w:rPr")
        yield from _check_paragraph_format(paragraph, location, ppr, fix)
        yield from _check_runs(paragraph, location, fonts, default_font, fix)


def check_document(source: Path) -> list[Issue]:
    """Возвращает найденные отклонения, не изменяя документ."""
    return list(_inspect(_open_docx(source)))


def format_copy(source: Path, target: Path) -> list[Issue]:
    """Исправляет распознанные отклонения и записывает отдельный файл."""
    if target.suffix.casefold() != ".docx":
        raise DocumentError("Исправленная копия должна иметь расширение .docx.")
    if source.resolve() == target.resolve():
        raise DocumentError("Для копии выберите другое имя файла.")

    document = _open_docx(source)
    issues = list(_inspect(document, fix=True))
    created = False
    try:
        with TemporaryFile() as staging:
            document.save(staging)
            staging.seek(0)
            with target.open("xb") as output:
                created = True
                copyfileobj(staging, output)
    except FileExistsError as exc:
        raise DocumentError("Такой файл уже существует. Выберите другое имя.") from exc
    except OSError as exc:
        if created:
            target.unlink(missing_ok=True)
        raise DocumentError("Не удалось сохранить копию. Проверьте путь и права на запись.") from exc
    return issues
