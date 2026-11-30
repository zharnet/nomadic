"""Параметры оформления курсовых работ РТУ МИРЭА."""

from docx.shared import Mm, Pt

PROFILE_NAME = "РТУ МИРЭА · Курсовая работа"
PAGE_WIDTH = Mm(210)
PAGE_HEIGHT = Mm(297)
MARGINS = (
    ("left_margin", "Левое поле", Mm(30)),
    ("right_margin", "Правое поле", Mm(10)),
    ("top_margin", "Верхнее поле", Mm(20)),
    ("bottom_margin", "Нижнее поле", Mm(20)),
)
FONT_NAME = "Times New Roman"
FONT_SIZE = Pt(14)
TEXT_COLOR = "000000"
LINE_SPACING = 1.5
FIRST_LINE_INDENT = Mm(12.5)
