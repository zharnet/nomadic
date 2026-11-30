"""Создаёт пробный документ для демонстрации проверки."""

import argparse
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt, RGBColor


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", nargs="?", type=Path, default=Path("Пример.docx"))
    args = parser.parse_args()
    if args.output.suffix.lower() != ".docx":
        parser.error("Укажите имя файла с расширением .docx.")

    document = Document()
    section = document.sections[0]
    section.left_margin = Mm(20)
    section.right_margin = Mm(25)
    document.add_heading("Пример для проверки оформления", level=1)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.line_spacing = 1.0
    run = paragraph.add_run(
        "В этом абзаце специально изменены шрифт, размер текста, "
        "цвет и межстрочный интервал."
    )
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor.from_string("245B91")
    document.add_paragraph(
        "Следующий абзац использует стандартные параметры редактора. "
        "Откройте документ в приложении и сравните значения до и после исправления."
    )

    with args.output.open("xb") as file:
        document.save(file)
    print(f"Создано: {args.output}")


if __name__ == "__main__":
    main()
