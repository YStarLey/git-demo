# -*- coding: utf-8 -*-
"""Генерация журнала проверок результатов работы ИИ-агента в формате .docx."""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = "Times New Roman"
OUT = "Журнал_проверок_ИИ-агента.docx"

HEADER_FILL = "D9E2F3"
SUBHEADER_FILL = "EDF2FA"


def set_cell_fill(cell, color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tc_pr.append(shd)


def repeat_header_row(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def no_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def set_cell_margins(table, top=60, bottom=60, left=80, right=80):
    tbl_pr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{tag}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tbl_pr.append(mar)


def write_cell(cell, text, bold=False, size=9, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(1)
    pf.space_after = Pt(1)
    pf.line_spacing = 1.0
    run = p.add_run(text)
    run.bold = bold
    run.font.name = FONT
    run.font.size = Pt(size)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return p


def add_heading(doc, text, size=14, space_before=10, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.bold = True
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(0x1F, 0x3B, 0x63)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return p


def add_para(doc, text, size=11, italic=False, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    run.italic = italic
    run.font.name = FONT
    run.font.size = Pt(size)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return p


def add_page_number_footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Журнал проверок ИИ-агента — стр. ")
    run.font.name = FONT
    run.font.size = Pt(9)

    fld_char_begin = OxmlElement("w:fldChar")
    fld_char_begin.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = "PAGE"
    fld_char_end = OxmlElement("w:fldChar")
    fld_char_end.set(qn("w:fldCharType"), "end")

    run2 = p.add_run()
    run2.font.name = FONT
    run2.font.size = Pt(9)
    run2._r.append(fld_char_begin)
    run2._r.append(instr_text)
    run2._r.append(fld_char_end)


doc = Document()

# Базовый стиль документа
style = doc.styles["Normal"]
style.font.name = FONT
style.font.size = Pt(11)
style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

# Параметры страницы: A4, альбомная
section = doc.sections[0]
section.orientation = WD_ORIENT.LANDSCAPE
section.page_width = Cm(29.7)
section.page_height = Cm(21.0)
section.left_margin = Cm(1.5)
section.right_margin = Cm(1.5)
section.top_margin = Cm(1.5)
section.bottom_margin = Cm(1.5)
add_page_number_footer(section)

# Титул
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(2)
run = p.add_run("ЖУРНАЛ ПРОВЕРОК РЕЗУЛЬТАТОВ РАБОТЫ ИИ-АГЕНТА")
run.bold = True
run.font.name = FONT
run.font.size = Pt(16)
run.font.color.rgb = RGBColor(0x1F, 0x3B, 0x63)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(10)
run = p.add_run("Журнал обучения программированию с помощью ИИ  •  Учебный проект")
run.italic = True
run.font.name = FONT
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

add_para(doc, "ФИО обучающегося: ______________________________________     "
              "Период ведения: с ____________ по ____________", size=11)
add_para(doc, "Инструмент / модель ИИ-агента: ______________________________________     "
              "Среда разработки: ______________________________", size=11)

add_heading(doc, "Правила ведения журнала", size=12, space_before=8, space_after=4)
rules = [
    "Каждая строка таблицы — одна проверка результата работы ИИ-агента.",
    "Поле «ID сценария» не меняется при повторных проверках: по нему видно, что проверяется тот же случай.",
    "Поле «Тип проверки» принимает значения «новый» или «повторная»: так виден и новый случай, и повторная проверка прежнего сценария.",
    "В поле «Что ввёл» фиксируется точный текст запроса (промпта) или входные данные, при необходимости — ссылка на файл.",
    "В поле «Совпало» ставится «да» или «нет»; при «нет» в поле «Вывод» указывается, что именно расходится и что нужно доработать.",
]
for r in rules:
    p = doc.add_paragraph(r, style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Cm(0.7)
    for run in p.runs:
        run.font.name = FONT
        run.font.size = Pt(10.5)

add_heading(doc, "1. Журнал проверок", size=13, space_before=10, space_after=4)

headers = ["№", "Дата", "ID\nсценария", "Тип\nпроверки", "Что ввёл (запрос / входные данные)",
           "Что ожидал увидеть", "Что получил", "Совпало\n(да/нет)", "Вывод и что доработать"]
widths = [Cm(0.9), Cm(2.0), Cm(1.8), Cm(2.0), Cm(5.2), Cm(4.4), Cm(4.4), Cm(1.6), Cm(4.4)]

rows = [
    ["1", "26.11.2026", "SC-01", "новый",
     "«Сделай калькулятор сметы по СБЦП 81-2001-05: на вход xlsx, на выход сумма по позициям»",
     "Рабочий скрипт, сумма сходится с ручным расчётом, корректная обработка пустых ячеек",
     "Скрипт падает на пустом файле, сумма завышена на 12 %",
     "нет",
     "Добавить проверку входных данных; уточнить коэффициенты и повторить сценарий SC-01"],
    ["2", "27.11.2026", "SC-01", "повторная",
     "Тот же запрос + «добавь валидацию входного файла и поясни формулу суммы»",
     "Скрипт не падает на пустом файле, сумма сходится с ручным расчётом",
     "Скрипт не падает, сумма сходится, добавлены сообщения об ошибках",
     "да",
     "Сценарий закрыт; перенести формулу в основную смету"],
    ["3", "", "", "", "", "", "", "", ""],
    ["4", "", "", "", "", "", "", "", ""],
    ["5", "", "", "", "", "", "", "", ""],
    ["6", "", "", "", "", "", "", "", ""],
    ["7", "", "", "", "", "", "", "", ""],
    ["8", "", "", "", "", "", "", "", ""],
]

table = doc.add_table(rows=1, cols=len(headers))
table.style = "Table Grid"
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.autofit = False
set_cell_margins(table)

hdr = table.rows[0]
repeat_header_row(hdr)
no_row_split(hdr)
for i, (text, w) in enumerate(zip(headers, widths)):
    cell = hdr.cells[i]
    cell.width = w
    write_cell(cell, text, bold=True, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_fill(cell, HEADER_FILL)

for r_idx, data in enumerate(rows):
    row = table.add_row()
    no_row_split(row)
    for i, (text, w) in enumerate(zip(data, widths)):
        cell = row.cells[i]
        cell.width = w
        align = WD_ALIGN_PARAGRAPH.CENTER if i in (0, 1, 2, 3, 7) else WD_ALIGN_PARAGRAPH.LEFT
        write_cell(cell, text, size=9, align=align)

# --- Сводка по сценариям ---
add_heading(doc, "2. Сводка по сценариям", size=13, space_before=12, space_after=4)

sum_headers = ["ID сценария", "Краткое описание сценария", "Проверок всего",
               "Повторных", "Текущий статус"]
sum_widths = [Cm(2.6), Cm(12.5), Cm(3.2), Cm(2.8), Cm(5.6)]
sum_rows = [
    ["SC-01", "Расчёт сметы по СБЦП 81-2001-05 из файла xlsx", "2", "1", "закрыт"],
    ["SC-02", "", "", "", ""],
    ["SC-03", "", "", "", ""],
    ["SC-04", "", "", "", ""],
    ["SC-05", "", "", "", ""],
]

table2 = doc.add_table(rows=1, cols=len(sum_headers))
table2.style = "Table Grid"
table2.alignment = WD_TABLE_ALIGNMENT.CENTER
table2.autofit = False
set_cell_margins(table2)

hdr2 = table2.rows[0]
repeat_header_row(hdr2)
no_row_split(hdr2)
for i, (text, w) in enumerate(zip(sum_headers, sum_widths)):
    cell = hdr2.cells[i]
    cell.width = w
    write_cell(cell, text, bold=True, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_fill(cell, HEADER_FILL)

for data in sum_rows:
    row = table2.add_row()
    no_row_split(row)
    for i, (text, w) in enumerate(zip(data, sum_widths)):
        cell = row.cells[i]
        cell.width = w
        align = WD_ALIGN_PARAGRAPH.LEFT if i == 1 else WD_ALIGN_PARAGRAPH.CENTER
        write_cell(cell, text, size=9, align=align)

# --- Как редактировать ---
add_heading(doc, "3. Как редактировать журнал в Word", size=13, space_before=12, space_after=4)
tips = [
    "Добавить строку: щёлкните правой кнопкой мыши по любой ячейке таблицы → «Вставить» → «Вставить строки ниже» (или поставьте курсор в последнюю ячейку и нажмите Tab).",
    "Добавить столбец: правой кнопкой по ячейке → «Вставить» → «Вставить столбцы справа».",
    "Удалить строку или столбец: выделите строку/столбец и нажмите «Удалить» в контекстном меню.",
    "Ширина столбцов: перетащите границу между заголовками; высота строк подстраивается автоматически.",
    "Шапка таблицы повторяется на каждой странице автоматически — новые строки можно добавлять без ограничений.",
    "Длинные тексты: для переноса строки внутри ячейки нажмите Shift+Enter.",
]
for t in tips:
    p = doc.add_paragraph(t, style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Cm(0.7)
    for run in p.runs:
        run.font.name = FONT
        run.font.size = Pt(10.5)

doc.save(OUT)
print("OK:", OUT)
