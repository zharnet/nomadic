import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

from normadoc.formatting import DocumentError, check_document, format_copy


class FormattingTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.source = Path(temporary.name) / "Вход.docx"
        self.target = Path(temporary.name) / "Результат.docx"

    def test_corrects_document_preserving_content_and_source(self):
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("Первый ").bold = True
        color_run = paragraph.add_run("абзац.")
        color_run.font.color.rgb = RGBColor.from_string("884433")
        document.save(self.source)
        original = self.source.read_bytes()

        before = check_document(self.source)
        self.assertIn("Цвет текста", {issue.parameter for issue in before})
        self.assertEqual(len(before), 11)
        self.assertEqual(format_copy(self.source, self.target), before)
        self.assertEqual(check_document(self.target), [])
        self.assertEqual(self.source.read_bytes(), original)
        result = Document(self.target).paragraphs[0]
        self.assertEqual(result.text, "Первый абзац.")
        self.assertTrue(result.runs[0].bold)

    def test_recognizes_compliant_inherited_paragraph_style(self):
        document = Document()
        section = document.sections[0]
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.left_margin, section.right_margin = Mm(30), Mm(10)
        section.top_margin = section.bottom_margin = Mm(20)
        normal = document.styles["Normal"]
        normal.font.name, normal.font.size = "Times New Roman", Pt(14)
        normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        normal.paragraph_format.line_spacing = 1.5
        normal.paragraph_format.first_line_indent = Mm(12.5)
        style = document.styles.add_style("Основной текст курсовой", WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = normal
        document.add_paragraph("Оформление задано базовым стилем.", style=style)
        document.save(self.source)

        self.assertEqual(check_document(self.source), [])

    def test_corrects_each_section(self):
        document = Document()
        document.add_paragraph("Проверка нескольких разделов.")
        section = document.add_section(WD_SECTION_START.NEW_PAGE)
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = Mm(297), Mm(210)
        document.save(self.source)

        self.assertIn("Раздел 2", {issue.location for issue in check_document(self.source)})
        format_copy(self.source, self.target)
        for section in Document(self.target).sections:
            self.assertEqual(section.orientation, WD_ORIENT.PORTRAIT)
            self.assertEqual(section.right_margin.twips, Mm(10).twips)

    def test_preserves_structural_styles_tables_and_numbering(self):
        document = Document()
        heading = document.add_heading("Заголовок раздела", level=1)
        heading.runs[0].font.size = Pt(20)
        document.add_paragraph("Пункт", style="List Number")
        direct_list = document.add_paragraph("Прямое форматирование списка")
        num_id = OxmlElement("w:numId")
        num_id.set(qn("w:val"), "5")
        direct_list._p.get_or_add_pPr().get_or_add_numPr().append(num_id)
        table = document.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "Строка таблицы"
        table.cell(0, 0).paragraphs[0].runs[0].font.size = Pt(10)
        document.save(self.source)

        self.assertTrue(all(issue.location.startswith("Раздел") for issue in check_document(self.source)))
        format_copy(self.source, self.target)
        copy = Document(self.target)
        self.assertEqual(copy.paragraphs[0].runs[0].font.size.pt, 20)
        self.assertEqual(copy.paragraphs[1].style.name, "List Number")
        self.assertEqual(copy.paragraphs[2]._p.pPr.numPr.numId.val, 5)
        self.assertEqual(copy.tables[0].cell(0, 0).paragraphs[0].runs[0].font.size.pt, 10)

    def test_corrects_direct_theme_font_and_character_indent(self):
        document = Document()
        paragraph = document.add_paragraph("Шрифт темы и отступ в символах.")
        paragraph.paragraph_format.first_line_indent = Mm(12.5)
        paragraph._p.pPr.ind.set(qn("w:firstLineChars"), "200")
        run = paragraph.runs[0]
        run.font.name = "Times New Roman"
        run._r.rPr.rFonts.set(qn("w:hAnsiTheme"), "minorHAnsi")
        document.save(self.source)

        before = {issue.parameter: issue.actual for issue in check_document(self.source)}
        self.assertIn("Шрифт темы", before["Шрифт"])
        self.assertEqual(before["Абзацный отступ"], "2 симв.")
        format_copy(self.source, self.target)
        self.assertEqual(check_document(self.target), [])

    def test_displays_indent_in_centimeters(self):
        document = Document()
        paragraph = document.add_paragraph("Абзац для проверки отступа.")
        paragraph.paragraph_format.first_line_indent = Mm(10)
        document.save(self.source)

        issue = next(item for item in check_document(self.source) if item.parameter == "Абзацный отступ")
        self.assertEqual((issue.actual, issue.expected), ("1 см", "1,25 см"))
        format_copy(self.source, self.target)
        self.assertEqual(Document(self.target).paragraphs[0].paragraph_format.first_line_indent.twips,
                         Mm(12.5).twips)

    def test_preserves_paragraphs_with_office_math(self):
        document = Document()
        for inline in (True, False):
            paragraph = document.add_paragraph("Перед формулой " if inline else "Формула ")
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.runs[0].font.size = Pt(11)
            equation = OxmlElement("m:oMath")
            run = OxmlElement("m:r")
            text = OxmlElement("m:t")
            text.text = "x+1"
            run.append(text)
            equation.append(run)
            if inline:
                paragraph._p.append(equation)
            else:
                display = OxmlElement("m:oMathPara")
                display.append(equation)
                paragraph._p.append(display)
        document.add_paragraph("Обычный абзац.")
        document.save(self.source)
        original = [paragraph._p.xml for paragraph in Document(self.source).paragraphs[:2]]

        issues = check_document(self.source)
        self.assertTrue(any(issue.location == "Абзац 3" for issue in issues))
        self.assertFalse(any(issue.location in {"Абзац 1", "Абзац 2"} for issue in issues))
        self.assertEqual(format_copy(self.source, self.target), issues)
        result = Document(self.target)
        self.assertEqual([paragraph._p.xml for paragraph in result.paragraphs[:2]], original)
        self.assertEqual(result.paragraphs[2].alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)

    def test_rejects_writing_over_input_or_existing_output(self):
        Document().save(self.source)
        self.target.write_bytes(b"existing")
        with self.assertRaisesRegex(DocumentError, "другое имя"):
            format_copy(self.source, self.source)
        with self.assertRaisesRegex(DocumentError, "уже существует"):
            format_copy(self.source, self.target)
        self.assertEqual(self.target.read_bytes(), b"existing")

    def test_reports_damaged_document(self):
        self.source.write_bytes(b"invalid")
        with self.assertRaisesRegex(DocumentError, "Не удалось открыть"):
            check_document(self.source)

    def test_rejects_non_docx_input(self):
        with self.assertRaisesRegex(DocumentError, "расширением"):
            check_document(Path("Документ.pdf"))


if __name__ == "__main__":
    unittest.main()
