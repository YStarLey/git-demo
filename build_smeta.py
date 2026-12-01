# -*- coding: utf-8 -*-
"""
Генератор калькулятора СБЦП 81-2001-05 (капремонт жилых зданий).
Версия 2: формулы + корректные КЭШИРОВАННЫЕ значения результатов
(чтобы ячейки были видны сразу в Excel 2016 без принудительного пересчёта).
Без макросов/VBA. Один чистый проход записи zip — без дублей записей.
"""
import os, re, zipfile, shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                   "Смета_СБЦП_81-2001-05_капремонт.xlsx")

NAVY, INPUT, NORM, AUTO_OVR = "1F4E79", "FFF9C4", "E8F5E9", "F1F8E9"
FORMULA_G, SUBST, TOTAL = "ECEFF1", "E3F2FD", "FFE0B2"
TOTAL_NDS, TOTAL_DIS, DIS_CELL = "C8E6C9", "FFF3C4", "FFE082"
DEMO_OBJ, RED_BG = "FFFDE7", "FFC7CE"

THIN = Side(style="thin", color="BFBFBF")
MED, DBL = Side(style="medium", color="808080"), Side(style="double", color="1B5E20")
def border(l=THIN, r=THIN, t=THIN, b=THIN):
    return Border(left=l, right=r, top=t, bottom=b)
def f(sz=11, bold=False, italic=False, color="000000"):
    return Font(name="Calibri", size=sz, bold=bold, italic=italic, color=color)
def fill(c): return PatternFill("solid", fgColor=c)
def al(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

wb = Workbook()

# ============================================================ ЛИСТ СМЕТА
ws = wb.active
ws.title = "Смета"
ws.sheet_view.showGridLines = False
for col, w in {"A": 40, "B": 36, "C": 16, "D": 26, "E": 34, "F": 46, "G": 18}.items():
    ws.column_dimensions[col].width = w

ws.merge_cells("A1:G1")
c = ws["A1"]; c.value = "Смета на проектные работы"
c.font = f(20, True, color="FFFFFF"); c.fill = fill(NAVY)
c.alignment = al("center", "center"); ws.row_dimensions[1].height = 34

ws.merge_cells("A2:G2")
c = ws["A2"]
c.value = ("Расчёт стоимости подготовки технической документации для "
           "капитального ремонта по СБЦП 81-2001-05, п. 1.7. Уровень цен "
           "таблиц — 01.01.2001 г., без НДС. Все суммы в тыс. руб.")
c.font = f(10, italic=True); c.alignment = al("center", "center", True)
ws.row_dimensions[2].height = 30

ws.merge_cells("A3:G3")
c = ws["A3"]
c.value = ("Заказчик: ____________   Исполнитель: ____________   Дата: ____________")
c.font = f(10); c.alignment = al("left", "center")

hdr = {
    "A": "НАИМЕНОВАНИЕ ОБЪЕКТА\nОСНОВНОЙ ПОКАЗАТЕЛЬ ОБЪЕКТА",
    "D": "ПЕРЕМЕННЫЕ а и в (Таблица № 1 СБЦП 81-2001-05)",
    "E": "ФОРМУЛА РАСЧЁТА (п. 1.7 СБЦП 81-2001-05)",
    "F": "РАСЧЕТ",
    "G": "ИТОГ, тыс. руб.",
}
for col, txt in hdr.items():
    cc = ws[col + "4"]; cc.value = txt
    cc.font = f(11, True, color="FFFFFF"); cc.fill = fill(NAVY)
    cc.alignment = al("center", "center", True); cc.border = border()
ws.merge_cells("B4:C4")
cc = ws["B4"]; cc.value = "ИСХОДНЫЕ ДАННЫЕ"          # правка 1
cc.font = f(11, True, color="FFFFFF"); cc.fill = fill(NAVY)
cc.alignment = al("center", "center", True)
ws["C4"].fill = fill(NAVY); ws["C4"].border = border()
ws.row_dimensions[4].height = 52

for r in range(5, 11):
    ws.row_dimensions[r].height = 26

ws.merge_cells("A5:A10")
c = ws["A5"]
c.value = ("Капитальный ремонт инженерных сетей жилого дома\n"
           "по адресу: г. ____________, ул. ____________, д. ___\n"
           "Основной показатель объекта: строительный объём — 25 000 м³")
c.font = f(11); c.fill = fill(DEMO_OBJ)
c.alignment = al("left", "top", True); c.border = border()

labels = {
    5: "Строительный объём Х, м³",
    6: "Этажность здания",
    7: "Конструктивное исполнение",
    8: "Ки — коэффициент инфляции (пересчёт от 01.01.2001)",
    9: "Коб — понижающий коэф. по видам работ (табл. № 12)",
    10: "Кусл — повышающий коэф. на усложняющие факторы (табл. № 11)",
}
for r in range(5, 11):
    cc = ws["B" + str(r)]; cc.value = labels[r]
    cc.font = f(11); cc.alignment = al("left", "center", True)
    cc.border = border(); cc.fill = fill(INPUT)

ws["C5"].value = 25000; ws["C5"].number_format = "#,##0"
ws["C6"].value = 9;     ws["C6"].number_format = "0"
ws["C7"].value = "каркасное"
ws["C8"].value = 5.00;  ws["C8"].number_format = "0.00"
ws["C9"].value = "=ROUND(SUM('Табл.12'!$H$4:$H$22)/100,4)"
ws["C9"].number_format = "0.0000"
ws["C10"].value = "=ROUND('Табл.11'!$C$11,4)"
ws["C10"].number_format = "0.00"
for r in range(5, 11):
    cc = ws["C" + str(r)]
    cc.font = f(11); cc.alignment = al("center", "center"); cc.border = border()
    cc.fill = fill(AUTO_OVR) if r in (9, 10) else fill(INPUT)

ws["C5"].comment = Comment("Строительный объём здания, м³ (основной показатель по табл. № 1)", "Сметчик")
ws["C6"].comment = Comment("Этажность определяет пункт табл. № 1 и столбец табл. № 12", "Сметчик")
ws["C8"].comment = Comment("Коэффициент пересмотра цен от уровня 01.01.2001. Задаётся пользователем по действующему письму/индексу Минстроя. В демо — условное значение 5,00 (пример).", "Сметчик")
ws["C9"].comment = Comment("Значение рассчитывается по табл. № 12. При необходимости введите вручную: 0 < Коб ≤ 1.", "Сметчик")
ws["C10"].comment = Comment("Значение рассчитывается по табл. № 11. При необходимости введите вручную: Кусл ≥ 1.", "Сметчик")

ws["D5"].value = "=IFERROR(INDEX('Табл.1'!$D$4:$D$13,MATCH($C$6,'Табл.1'!$F$4:$F$13,1)),\"\")"
ws["D5"].number_format = '"а = "0.0'
ws["D6"].value = "=IFERROR(INDEX('Табл.1'!$E$4:$E$13,MATCH($C$6,'Табл.1'!$F$4:$F$13,1)),\"\")"
ws["D6"].number_format = '"в = "0.000'
ws["D7"].value = ("=\"Табл. № 1, п. \"&IFERROR(INDEX('Табл.1'!$A$4:$A$13,"
                  "MATCH($C$6,'Табл.1'!$F$4:$F$13,1)),\"—\")")
ws["D8"].value = "Ки задаёт пользователь; уровень цен 01.01.2001 (п. 1.3)"
# D9 — статичный редактируемый текст (вводится вручную)
ws["D9"].value = "Σ разделов табл. № 12 = 25,0 %"
ws["D9"].comment = Comment(
    "Вводится вручную. Формат: «Σ разделов табл. № 12 = <число> %». "
    "Сумму учтённых процентов смотрите на листе «Табл.12», строка 23, "
    "столбец H.", "Сметчик")
ws["D10"].value = "Кусл = 1 + Σ дробных частей (п. 3.14 МУ № 620)"
for r in range(5, 11):
    cc = ws["D" + str(r)]
    cc.font = f(11); cc.fill = fill(NORM)
    cc.alignment = al("left", "center", True); cc.border = border()
ws["D5"].comment = Comment("Переменная а по табл. № 1 — подбирается по этажности (авто).", "Сметчик")
ws["D6"].comment = Comment("Переменная в по табл. № 1 — подбирается по этажности (авто).", "Сметчик")

ws.merge_cells("E5:E10")
c = ws["E5"]
c.value = ("Цпр = (а + в × Х) × Ки × Коб × Кусл\n\n"
           "п. 1.7 СБЦП 81-2001-05\nа, в — тыс. руб. (табл. № 1)\n"
           "Х — м³; Ки, Коб, Кусл — коэф.")
c.font = f(12, True); c.alignment = al("center", "center", True)
for r in range(5, 11):
    ws["E" + str(r)].border = border(); ws["E" + str(r)].fill = fill(FORMULA_G)

ws.merge_cells("F5:F10")
# правка 2: подстановка ЧИСЕЛ в формулу — статичный редактируемый текст
ws["F5"].value = "Цпр = (450,0 + 0,006 × 25 000) × 5,00 × 0,2500 × 1,20"
ws["F5"].comment = Comment(
    "Вводится вручную: подставьте текущие значения в формулу "
    "«Цпр = (а + в × Х) × Ки × Коб × Кусл». Итоговая сумма — в столбце G.",
    "Сметчик")
ws["F5"].font = f(12); ws["F5"].alignment = al("center", "center", True)
for r in range(5, 11):
    ws["F" + str(r)].border = border(); ws["F" + str(r)].fill = fill(SUBST)

ws.merge_cells("G5:G10")
ws["G5"].value = "=ROUND(($D$5+$D$6*$C$5)*$C$8*$C$9*$C$10,2)"
ws["G5"].number_format = "#,##0.00"
ws["G5"].font = f(18, True, color="BF360C")
ws["G5"].alignment = al("center", "center")
for r in range(5, 11):
    ws["G" + str(r)].border = border(); ws["G" + str(r)].fill = fill(TOTAL)

ws.row_dimensions[11].height = 8

ws.row_dimensions[12].height = 30
ws.merge_cells("A12:F12")
c = ws["A12"]; c.value = "Итого, НДС не облагается"
c.font = f(14, True); c.fill = fill(TOTAL_NDS); c.alignment = al("right", "center")
for col in "BCDEF":
    ws[col + "12"].fill = fill(TOTAL_NDS)
cG = ws["G12"]; cG.value = "=G5"; cG.number_format = "#,##0.00"
cG.font = f(18, True, color="1B5E20"); cG.fill = fill(TOTAL_NDS)
cG.alignment = al("center", "center")
cG.border = Border(left=THIN, right=THIN, top=THIN, bottom=DBL)

ws.row_dimensions[13].height = 30
ws.merge_cells("A13:F13")
c = ws["A13"]; c.value = "Итого, с учетом коммерческой скидки, НДС не облагается"
c.font = f(14, True); c.fill = fill(TOTAL_DIS); c.alignment = al("right", "center", True)
for col in "BCDEF":
    ws[col + "13"].fill = fill(TOTAL_DIS)
cG = ws["G13"]; cG.number_format = "#,##0.00"
cG.font = f(18, True, color="6D4C41"); cG.fill = fill(DIS_CELL)
cG.alignment = al("center", "center")
cG.border = Border(left=MED, right=MED, top=MED, bottom=MED)
cG.comment = Comment("Введите итоговую сумму с учётом коммерческой скидки вручную, тыс. руб. НДС не облагается", "Сметчик")

ws.merge_cells("A14:G14")
c = ws["A14"]
c.value = ("Суммы указаны в тыс. руб. в текущем уровне цен (базовые цены табл. № 1 "
           "— на 01.01.2001, пересчёт коэффициентом Ки). НДС не облагается. "
           "Обмерные работы, командировки, варианты и КМД базовой ценой не "
           "учтены (п. 1.6).")
c.font = f(9, italic=True); c.alignment = al("left", "center", True)
ws.row_dimensions[14].height = 28

ws["A15"].value = "Составил (инженер-сметчик) ____________ / ____________"
ws["A15"].font = f(10)
ws["A16"].value = "Проверил ____________ / ____________"
ws["A16"].font = f(10)

ws.merge_cells("A18:G18")
c = ws["A18"]
c.value = ("ЛЕГЕНДА: жёлтый = ввод вручную · зелёный = рассчитывается "
           "автоматически / нормативные данные · салатовый = авто, можно "
           "переопределить · серый = формула для контроля · синий = "
           "подстановка · оранжевый = итог расчёта · жёлто-оранжевый = ручной "
           "ввод итога со скидкой")
c.font = f(9, italic=True); c.alignment = al("left", "center", True)
ws.row_dimensions[18].height = 26

for r in range(4, 14):
    for col in range(1, 8):
        cell = ws.cell(row=r, column=col); b = cell.border
        cell.border = Border(
            left=MED if col == 1 else b.left,
            right=MED if col == 7 else b.right,
            top=MED if r == 4 else b.top,
            bottom=MED if r == 13 else b.bottom)

def add_dv(rng, typ, f1, f2=None, op=None, error=None, prompt=None):
    dv = DataValidation(type=typ, formula1=f1, allow_blank=True,
                        showErrorMessage=True, showInputMessage=True)
    if f2 is not None: dv.formula2 = f2
    if op: dv.operator = op
    if error: dv.error = error; dv.errorTitle = "Проверьте ввод"
    if prompt: dv.prompt = prompt; dv.promptTitle = "Подсказка"
    ws.add_data_validation(dv); dv.add(rng)

add_dv("C5", "decimal", "0", op="greaterThan",
       error="Строительный объём должен быть числом > 0.",
       prompt="Строительный объём здания, м³.")
add_dv("C6", "whole", "1", "100", op="between",
       error="Этажность — целое число от 1 до 100.", prompt="Этажность здания (1…100).")
add_dv("C7", "list", '"каркасное,бескаркасное"',
       error="Выберите: каркасное или бескаркасное.", prompt="Каркасное / бескаркасное.")
add_dv("C8", "decimal", "0.01", "100", op="between",
       error="Ки — число от 0,01 до 100.", prompt="Коэффициент инфляции.")
add_dv("C9", "decimal", "0", "1", op="between",
       error="Коб — число от 0 до 1.", prompt="Коб: 0 < Коб ≤ 1.")
add_dv("C10", "decimal", "1", "3", op="between",
       error="Кусл — число от 1 до 3.", prompt="Кусл: Кусл ≥ 1.")
add_dv("G13", "decimal", "0", op="greaterThanOrEqual",
       error="Сумма со скидкой не может быть отрицательной.",
       prompt="Итог с учётом скидки, тыс. руб.")

rf = fill(RED_BG)
ws.conditional_formatting.add("C9", FormulaRule(formula=["OR($C$9>1,$C$9<=0)"], fill=rf))
ws.conditional_formatting.add("C10", FormulaRule(formula=["$C$10<1"], fill=rf))
ws.conditional_formatting.add("C8", FormulaRule(formula=["$C$8<=0"], fill=rf))
ws.conditional_formatting.add("C5", FormulaRule(formula=['OR($C$5="",$C$5<=0)'], fill=rf))
ws.conditional_formatting.add("C6", FormulaRule(formula=['OR($C$6="",$C$6<1)'], fill=rf))
ws.conditional_formatting.add("G13", FormulaRule(formula=["AND(ISNUMBER($G$13),$G$13>$G$12)"], fill=rf))

ws.freeze_panes = "A5"
ws["A5"].protection = Protection(locked=False)
ws["G13"].protection = Protection(locked=False)
ws["F5"].protection = Protection(locked=False)   # правка 2 — ручной ввод
ws["D9"].protection = Protection(locked=False)   # правка 4 — ручной ввод
for r in range(5, 11):
    ws["C" + str(r)].protection = Protection(locked=False)
ws.protection.sheet = True

ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = 9
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_area = "A1:G16"
ws.page_margins.left = ws.page_margins.right = 0.39
ws.page_margins.top = ws.page_margins.bottom = 0.39
ws.oddFooter.center.text = "Смета_СБЦП_81-2001-05_капремонт.xlsx — стр. &P"

# ============================================================ ЛИСТ Табл.1
t1 = wb.create_sheet("Табл.1")
t1.sheet_view.showGridLines = False
for col, w in {"A": 8, "B": 46, "C": 14, "D": 10, "E": 10, "F": 14, "G": 14}.items():
    t1.column_dimensions[col].width = w
t1.merge_cells("A1:G1")
c = t1["A1"]; c.value = ("Таблица № 1. Жилые дома, гостиницы, общежития "
                         "(СБЦП 81-2001-05), тыс. руб., уровень цен 01.01.2001")
c.font = f(12, True, color="FFFFFF"); c.fill = fill(NAVY)
c.alignment = al("center", "center", True); t1.row_dimensions[1].height = 30
for i, txt in enumerate(["№ п/п", "Наименование объекта капитального ремонта",
                         "Ед. изм. осн. показателя", "а", "в",
                         "Этажность от", "Этажность до"], start=1):
    cc = t1.cell(row=3, column=i, value=txt)
    cc.font = f(11, True, color="FFFFFF"); cc.fill = fill(NAVY)
    cc.alignment = al("center", "center", True); cc.border = border()
t1.row_dimensions[3].height = 32
rows1 = [
    ("1.1", "одноэтажные", "м³", 60.0, 0.01, 1, 1),
    ("1.2", "двухэтажные", "м³", 90.0, 0.01, 2, 2),
    ("1.3", "трехэтажные", "м³", 135.0, 0.01, 3, 3),
    ("1.4", "четырехэтажные", "м³", 200.0, 0.006, 4, 4),
    ("1.5", "пятиэтажные", "м³", 275.0, 0.006, 5, 5),
    ("1.6", "шести - десятиэтажные", "м³", 450.0, 0.006, 6, 10),
    ("1.7", "одиннадцати - тринадцатиэтажные", "м³", 500.0, 0.007, 11, 13),
    ("1.8", "четырнадцати - шестнадцатиэтажные", "м³", 650.0, 0.02, 14, 16),
    ("1.9", "семнадцати - двадцатиэтажные", "м³", 800.0, 0.06, 17, 20),
    ("1.10", "свыше 20 этажей", "м³", 1000.0, 0.07, 21, 999),
]
for j, row in enumerate(rows1):
    r = 4 + j
    for i, val in enumerate(row, start=1):
        cc = t1.cell(row=r, column=i, value=val)
        cc.font = f(11); cc.border = border()
        cc.alignment = al("center" if i != 2 else "left", "center", True)
        if i == 4: cc.number_format = "0.0"
        if i == 5: cc.number_format = "0.000"
        if i == 1: cc.number_format = "@"
        cc.fill = fill(NORM)
t1.cell(row=14, column=1, value="Справочно (в автоподборе не участвуют):").font = f(10, True)
for j, row in enumerate([("2", "Молодежные гостиницы, дома-интернаты на 100–500 мест", "место", 350.0, 2.0),
                         ("3", "Гостиницы «три звезды» на 100–500 мест", "место", 420.0, 2.2),
                         ("4", "Мотели, общежития на 100–500 мест", "место", 280.0, 1.5)]):
    r = 15 + j
    for i, val in enumerate(row, start=1):
        cc = t1.cell(row=r, column=i, value=val)
        cc.font = f(11, italic=True); cc.border = border()
        cc.alignment = al("center" if i != 2 else "left", "center", True)
        if i in (4, 5): cc.number_format = "0.0"
        if i == 1: cc.number_format = "@"
t1.conditional_formatting.add("A4:G13",
    FormulaRule(formula=["AND('Смета'!$C$6>=$F4,'Смета'!$C$6<=$G4)"], fill=fill("FFF59D")))

# ============================================================ ЛИСТ Табл.11
t11 = wb.create_sheet("Табл.11")
t11.sheet_view.showGridLines = False
for col, w in {"A": 8, "B": 60, "C": 12, "D": 14, "E": 14, "F": 14, "G": 22}.items():
    t11.column_dimensions[col].width = w
t11.merge_cells("A1:G1")
c = t11["A1"]; c.value = ("Таблица № 11. Повышающие коэффициенты при выполнении "
                          "работ в сложных условиях (СБЦП 81-2001-05)")
c.font = f(12, True, color="FFFFFF"); c.fill = fill(NAVY)
c.alignment = al("center", "center", True); t11.row_dimensions[1].height = 30
for i, txt in enumerate(["№ п/п", "Факторы, усложняющие работы", "Коэффициент",
                         "Применять (да/нет)", "Дробная часть К−1",
                         "Множитель (альт.)", "Примечание"], start=1):
    cc = t11.cell(row=3, column=i, value=txt)
    cc.font = f(11, True, color="FFFFFF"); cc.fill = fill(NAVY)
    cc.alignment = al("center", "center", True); cc.border = border()
t11.row_dimensions[3].height = 32
rows11 = [
    ("1", "Здания и сооружения, возведенные на вечномерзлых, просадочных, набухающих грунтах, над горными выработками, в подтапливаемых районах с карстовыми и оползневыми явлениями", 1.2, "нет"),
    ("2", "Выполнение работ в зданиях и сооружениях, являющихся памятником архитектуры или культурного наследия", 1.25, "нет"),
    ("3", "Конструкции, усиленные по ранее разработанным проектам", 1.2, "да"),
    ("4", "Сейсмичность 7 баллов", 1.1, "нет"),
    ("5", "Сейсмичность 8 баллов", 1.2, "нет"),
    ("6", "Сейсмичность 9 баллов", 1.25, "нет"),
]
for j, (num, name, k, d) in enumerate(rows11):
    r = 4 + j
    t11.cell(row=r, column=1, value=num).number_format = "@"
    t11.cell(row=r, column=2, value=name)
    t11.cell(row=r, column=3, value=k).number_format = "0.00"
    t11.cell(row=r, column=4, value=d)
    t11.cell(row=r, column=5, value='=IF($D%d="да",$C%d-1,0)' % (r, r)).number_format = "0.00"
    t11.cell(row=r, column=6, value='=IF($D%d="да",$C%d,1)' % (r, r)).number_format = "0.00"
    for i in range(1, 8):
        cell = t11.cell(row=r, column=i)
        cell.font = f(11); cell.border = border()
        cell.alignment = al("center" if i != 2 else "left", "center", True)
        if i in (1, 2, 3): cell.fill = fill(NORM)
        if i == 4: cell.fill = fill(INPUT)
    if num in ("4", "5", "6"):
        t11.cell(row=r, column=7, value="взаимоисключающие (один уровень)").font = f(9, italic=True)

t11.cell(row=11, column=2, value="Кусл = 1 + Σ(Кi − 1), п. 3.14 МУ № 620 (применяется в смете)").font = f(11, True)
t11.cell(row=11, column=3, value="=ROUND(1+SUM(E4:E9),4)").number_format = "0.0000"
t11.cell(row=12, column=2, value="Кусл перемножением (справочно, в расчёте не используется)").font = f(11, italic=True)
t11.cell(row=12, column=3, value="=ROUND(PRODUCT(F4:F9),4)").number_format = "0.0000"
t11.cell(row=13, column=2, value="Контроль взаимоисключающих уровней сейсмичности (пп. 4–6)").font = f(10, italic=True)
cc = t11.cell(row=13, column=3,
    value='=IF(SUMPRODUCT(--($D$7:$D$9="да"))>1,"ВНИМАНИЕ: выбрано более одного уровня сейсмичности — оставить один","")')
cc.font = f(10, True, color="C62828"); cc.fill = fill("FFEBEE")
cc.border = border(); cc.alignment = al("left", "center", True)
t11.row_dimensions[13].height = 30
for r in (11, 12):
    for i in (2, 3):
        t11.cell(row=r, column=i).fill = fill(AUTO_OVR)
        t11.cell(row=r, column=i).border = border()
t11.conditional_formatting.add("C13:G13", FormulaRule(formula=['$C$13<>""'], fill=fill("FFC7CE")))
dv_dn = DataValidation(type="list", formula1='"да,нет"', allow_blank=True, showErrorMessage=True)
dv_dn.error = "Выберите да или нет."
t11.add_data_validation(dv_dn); dv_dn.add("D4:D9")
for r in range(4, 10):
    t11.cell(row=r, column=4).protection = Protection(locked=False)
t11.protection.sheet = True

# ============================================================ ЛИСТ Табл.12
t12 = wb.create_sheet("Табл.12")
t12.sheet_view.showGridLines = False
for col, w in {"A": 8, "B": 50, "C": 16, "D": 16, "E": 16, "F": 16, "G": 14, "H": 12, "I": 40}.items():
    t12.column_dimensions[col].width = w
t12.merge_cells("A1:I1")
c = t12["A1"]; c.value = ("Таблица № 12. Ориентировочные показатели процентного "
                          "соотношения разделов технической документации для "
                          "капремонта (к табл. №№ 1–9), %")
c.font = f(12, True, color="FFFFFF"); c.fill = fill(NAVY)
c.alignment = al("center", "center", True); t12.row_dimensions[1].height = 30
for i, txt in enumerate(["№ п/п", "Наименование работ", "Каркасные, одноэт., %",
                         "Каркасные, многоэт., %", "Бескаркасные, одноэт., %",
                         "Бескаркасные, многоэт., %", "Выполнять (да/нет)",
                         "Учтено, %", "Примечание"], start=1):
    cc = t12.cell(row=3, column=i, value=txt)
    cc.font = f(11, True, color="FFFFFF"); cc.fill = fill(NAVY)
    cc.alignment = al("center", "center", True); cc.border = border()
t12.row_dimensions[3].height = 40
rows12 = [
    (1, "Ремонт и усиление фундаментов (цоколя)", 5.8, 4.9, 5.8, 4.9, ""),
    (2, "Ремонт, усиление, частичная замена стен и перегородок", 10.3, 10.0, 14.3, 14.0, ""),
    (3, "Ремонт и усиление лестниц, площадок крылец", 2.1, 2.0, 2.1, 2.0, ""),
    (4, "Ремонт, усиление, частичная замена колонн, столбов, балок, ферм, ригелей", 8.5, 10.0, 0.0, 0.0, "для бескаркасных — не предусмотрено (–)"),
    (5, "Ремонт, усиление, частичная замена перекрытий и покрытий", 12.3, 12.3, 16.8, 18.3, ""),
    (6, "Ремонт, усиление, частичная замена конструкций крыши", 7.1, 5.1, 7.1, 5.1, "при совмещении покрытия с крышей проценты добавляются к п. 5"),
    (7, "Ремонт (замена) кровли и ограждающих конструкций", 3.8, 2.1, 3.8, 2.1, ""),
    (8, "Ремонт фасада", 4.0, 4.0, 4.0, 4.0, ""),
    (9, "Ремонт (замена) окон", 3.7, 5.0, 3.7, 5.0, ""),
    (10, "Ремонт (замена) дверей", 3.5, 3.5, 3.5, 3.5, ""),
    (11, "Ремонт стен и потолков (отделочные работы)", 2.1, 2.1, 2.1, 2.1, ""),
    (12, "Ремонт полов", 3.8, 4.0, 3.8, 4.0, ""),
    (13, "Ремонт (замена) систем отопления и вентиляции", 5.8, 6.0, 5.8, 6.0, ""),
    (14, "Ремонт (замена) систем водоснабжения и канализации", 5.3, 6.0, 5.3, 6.0, ""),
    (15, "Ремонт (замена) систем энергообеспечения и электроснабжения", 3.8, 4.0, 3.8, 4.0, ""),
    (16, "Ремонт (замена) систем связи, сигнализации и других систем слабых токов", 4.2, 5.0, 4.2, 5.0, ""),
    (17, "Ремонт (замена) системы газоснабжения", 4.5, 5.0, 4.5, 5.0, "при отсутствии газоснабжения проценты добавляются к п. 15"),
    (18, "Проект организации строительства (ПОС)", 4.1, 4.0, 4.1, 4.0, ""),
    (19, "Сметная документация", 5.3, 5.0, 5.3, 5.0, ""),
]
default_yes = {13, 14, 15, 18, 19}
for j, (p, name, c3, c4, c5, c6, note) in enumerate(rows12):
    r = 4 + j
    t12.cell(row=r, column=1, value=str(p)).number_format = "@"
    t12.cell(row=r, column=2, value=name)
    for ci, val in zip((3, 4, 5, 6), (c3, c4, c5, c6)):
        t12.cell(row=r, column=ci, value=val).number_format = '0.0;-0.0;"–"'
    t12.cell(row=r, column=7, value="да" if p in default_yes else "нет")
    cell = t12.cell(row=r, column=8)
    cell.value = ('=IF($G{r}="да",IF(\'Смета\'!$C$7="каркасное",'
                  "IF('Смета'!$C$6=1,C{r},D{r}),IF('Смета'!$C$6=1,E{r},F{r})),0)").format(r=r)
    cell.number_format = "0.0"
    t12.cell(row=r, column=9, value=note)
    for i in range(1, 10):
        cell = t12.cell(row=r, column=i)
        cell.font = f(11); cell.border = border()
        cell.alignment = al("center" if i not in (2, 9) else "left", "center", True)
        if i in (1, 2, 3, 4, 5, 6): cell.fill = fill(NORM)
        if i == 7: cell.fill = fill(INPUT)
        if i == 8: cell.fill = fill(AUTO_OVR)
        if i == 9: cell.font = f(9, italic=True)

r = 23
t12.cell(row=r, column=2, value="Итого по объекту")
for ci, letter in zip((3, 4, 5, 6), ("C", "D", "E", "F")):
    t12.cell(row=r, column=ci, value="=SUM({0}4:{0}22)".format(letter)).number_format = "0.0"
t12.cell(row=r, column=8, value="=SUM(H4:H22)").number_format = "0.0"
for i in range(1, 10):
    cell = t12.cell(row=r, column=i)
    cell.font = f(11, True); cell.border = border(); cell.fill = fill(TOTAL_NDS)
    cell.alignment = al("center" if i != 2 else "right", "center")

dv_dn2 = DataValidation(type="list", formula1='"да,нет"', allow_blank=True, showErrorMessage=True)
dv_dn2.error = "Выберите да или нет."
t12.add_data_validation(dv_dn2); dv_dn2.add("G4:G22")
for r in range(4, 23):
    t12.cell(row=r, column=7).protection = Protection(locked=False)
t12.conditional_formatting.add("A7:I7",
    FormulaRule(formula=['AND($G7="да",\'Смета\'!$C$7="бескаркасное")'], fill=rf))
t12.protection.sheet = True

# ============================================================ ЛИСТ Справка
sp = wb.create_sheet("Справка")
sp.sheet_view.showGridLines = False
sp.column_dimensions["A"].width = 110
lines = [
    ("СБЦП 81-2001-05 — Справочник базовых цен на подготовку технической документации для капитального ремонта зданий и сооружений жилищно-гражданского назначения. Утверждён приказом Минрегиона России от 12.03.2012 № 96.", "h"),
    ("РЕКВИЗИТЫ", "b"),
    ("Применяются Методические указания по определению размера платы за проектные работы (приказ Минрегиона России от 29.12.2009 № 620).", "n"),
    ("", "n"),
    ("ВЫДЕРЖКИ ИЗ НОРМАТИВНОЙ БАЗЫ", "b"),
    ("п. 1.3. Уровень цен в таблицах Справочника — на 01.01.2001, без НДС. Все цены таблиц — в тыс. руб.", "n"),
    ("п. 1.4. Цены установлены на полный объём работ по всему зданию.", "n"),
    ("п. 1.6. Не учтены: служебные командировки; внесение изменений в выданную документацию (кроме исправления ошибок исполнителя); разработка вариантов по просьбе заказчика; обмерные работы; КМД.", "n"),
    ("п. 1.7. Цпр = (а + в × Х) × Ки × Коб × Кусл, где а, в — постоянные величины по табл. № 1 (тыс. руб.); Х — основной показатель (для жилых домов — строительный объём, м³); Ки — коэффициент инфляции (задаёт пользователь); Коб — понижающий коэффициент по видам работ (табл. № 12); Кусл — суммарный повышающий коэффициент на усложняющие факторы (табл. № 11).", "n"),
    ("п. 1.8. Стоимость по зданию и по внешним инженерным сетям (при их одновременном капремонте) суммируется.", "n"),
    ("п. 1.9. При использовании существующей технической (исполнительной) документации рекомендуется понижающий коэффициент до 0,8 (согласовывается заказчиком).", "n"),
    ("п. 1.10. При документации в виде описи работ и сметной документации применяется понижающий коэффициент 0,1.", "n"),
    ("п. 1.11. По табл. № 8–10 (инженерные сети) в цену включены «Сметная документация» — 6 % и ПОС — 8 %.", "n"),
    ("п. 3.14 МУ № 620 — свёртка коэффициентов: несколько коэффициентов БОЛЬШЕ единицы: Кусл = 1 + Σ(Кi − 1). Пример: 1,25 и 1,2 → 1 + 0,25 + 0,2 = 1,45 (НЕ 1,5). Несколько коэффициентов МЕНЬШЕ единицы — перемножаются.", "n"),
    ("", "n"),
    ("ПРАВИЛА РАСЧЁТА В КАЛЬКУЛЯТОРЕ", "b"),
    ("1. Подбор а/в по этажности (Смета!C6) через MATCH по возрастанию нижних границ этажности (столбец F листа Табл.1).", "n"),
    ("2. Коб = Σ учтённых процентов табл. № 12 / 100. При выборе всех 19 пунктов Коб = 1,0. Столбец процентов выбирается по исполнению и этажности (1 → одноэтажные, ≥2 → многоэтажные).", "n"),
    ("3. Кусл = 1 + Σ дробных частей выбранных усложняющих факторов. Если ни один не выбран — Кусл = 1.", "n"),
    ("4. Примечания к табл. № 12: к п. 6 — при совмещении покрытия с крышей проценты добавляются к п. 5; к п. 17 — при отсутствии газоснабжения проценты добавляются к п. 15. Прочерк «–» по п. 4 для бескаркасных хранится числом 0.", "n"),
    ("", "n"),
    ("ИНСТРУКЦИЯ ПОЛЬЗОВАТЕЛЯ (5 шагов)", "b"),
    ("Шаг 1. Заполните наименование объекта и основной показатель (ячейка A5 листа «Смета»).", "n"),
    ("Шаг 2. Внесите строительный объём (C5), этажность (C6), конструктивное исполнение (C7) и коэффициент инфляции Ки (C8).", "n"),
    ("Шаг 3. На листе «Табл.12» отметьте «да» виды работ (Коб рассчитается автоматически).", "n"),
    ("Шаг 4. На листе «Табл.11» отметьте «да» усложняющие факторы (Кусл рассчитается автоматически).", "n"),
    ("Шаг 5. Проверьте подстановку в столбце F и итог в G5/G12, введите сумму с учётом коммерческой скидки в G13.", "n"),
    ("", "n"),
    ("ЛЕГЕНДА ЦВЕТОВ", "b"),
    ("Жёлтый = ввод вручную. Зелёный = нормативные/авторасчёт. Салатовый = авто, можно переопределить. Серый = формула для контроля. Синий = подстановка. Оранжевый = итог расчёта. Жёлто-оранжевый = ручной ввод итога со скидкой.", "n"),
    ("", "n"),
    ("ЕСЛИ ЯЧЕЙКИ С ФОРМУЛАМИ ВЫГЛЯДЯТ ПУСТЫМИ", "b"),
    ("Нажмите Ctrl+Alt+F9 (полный пересчёт всех формул книги). Также проверьте: Формулы → Настройка вычислений → «Автоматически».", "n"),
]
r = 1
for txt, kind in lines:
    cc = sp.cell(row=r, column=1, value=txt)
    if kind == "h":
        cc.font = f(14, True, color="FFFFFF"); cc.fill = fill(NAVY)
        cc.alignment = al("left", "center", True); sp.row_dimensions[r].height = 40
    elif kind == "b":
        cc.font = f(12, True); cc.fill = fill("D6E4F0")
        cc.alignment = al("left", "center", True); sp.row_dimensions[r].height = 22
    else:
        cc.font = f(11); cc.alignment = al("left", "top", True)
        sp.row_dimensions[r].height = max(16, 15 * (1 + len(txt) // 105))
    r += 1

wb.calculation.calcMode = "auto"
wb.calculation.fullCalcOnLoad = True

RAW = OUT + ".raw"
wb.save(RAW)

# ============================================================ POST-PROCESS
# openpyxl не пишет кэш результатов формул. Дописываем <v> в XML,
# ПЕРЕПАКОВЫВАЯ архив заново (без дублирующихся записей).
CACHE = {
    "xl/worksheets/sheet1.xml": {   # Смета
        "D5":  ("n", "450"),
        "D6":  ("n", "0.006"),
        "D7":  ("str", "Табл. № 1, п. 1.6"),
        "C9":  ("n", "0.25"),
        "C10": ("n", "1.2"),
        "G5":  ("n", "900"),
        "G12": ("n", "900"),
    },
    "xl/worksheets/sheet3.xml": {   # Табл.11
        "E4": ("n","0"), "E5": ("n","0"), "E6": ("n","0.2"),
        "E7": ("n","0"), "E8": ("n","0"), "E9": ("n","0"),
        "F4": ("n","1"), "F5": ("n","1"), "F6": ("n","1.2"),
        "F7": ("n","1"), "F8": ("n","1"), "F9": ("n","1"),
        "C11": ("n","1.2"), "C12": ("n","1.2"), "C13": ("str",""),
    },
    "xl/worksheets/sheet4.xml": {   # Табл.12
        "H4": ("n","0"), "H5": ("n","0"), "H6": ("n","0"), "H7": ("n","0"),
        "H8": ("n","0"), "H9": ("n","0"), "H10": ("n","0"), "H11": ("n","0"),
        "H12": ("n","0"), "H13": ("n","0"), "H14": ("n","0"), "H15": ("n","0"),
        "H16": ("n","6"), "H17": ("n","6"), "H18": ("n","4"), "H19": ("n","5"),
        "H20": ("n","4"), "H21": ("n","5"), "H22": ("n","0"),
        "H23": ("n","25"),
        "C23": ("n","100"), "D23": ("n","100"), "E23": ("n","100"), "F23": ("n","100"),
    },
}

def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

def inject(xml, cache):
    for ref, (typ, val) in cache.items():
        m = re.search(r'<c r="%s"([^>]*?)(?:/>|>(.*?)</c>)' % re.escape(ref),
                      xml, re.DOTALL)
        if not m:
            print("   ! не найдена:", ref); continue
        attrs, inner = m.group(1) or "", m.group(2) or ""
        attrs = re.sub(r'\s+t="[^"]*"', "", attrs)
        fm = re.search(r"<f[^>]*>.*?</f>|<f[^>]*/>", inner, re.DOTALL)
        if not fm:
            print("   ! нет формулы в:", ref); continue
        vpart = ('<v>%s</v>' % esc(val)) if typ == "str" else ('<v>%s</v>' % val)
        new_attrs = attrs + (' t="str"' if typ == "str" else "")
        xml = xml[:m.start()] + '<c r="%s"%s>%s%s</c>' % (ref, new_attrs, fm.group(0), vpart) + xml[m.end():]
    return xml

zin = zipfile.ZipFile(RAW, "r")
zout = zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED)
for item in zin.infolist():
    data = zin.read(item.filename)
    if item.filename in CACHE:
        data = inject(data.decode("utf-8"), CACHE[item.filename]).encode("utf-8")
    zout.writestr(item, data)
zin.close(); zout.close()
os.remove(RAW)

z = zipfile.ZipFile(OUT)
names = z.namelist()
dups = sorted({n for n in names if names.count(n) > 1})
z.close()
print("Сохранён:", OUT)
print("Дубли записей в zip:", dups if dups else "НЕТ")
print("calcChain.xml:", "xl/calcChain.xml" in names)
