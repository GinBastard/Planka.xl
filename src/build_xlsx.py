# -*- coding: utf-8 -*-
"""Собирает книгу планировщика (xlsx). VBA добавляется отдельным шагом через Excel COM.
Данные пользователя переносит seed_user.py, затем inject.ps1."""
import os
from datetime import datetime, date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "base.xlsx")

HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
SUB_FONT = Font(italic=True, size=9, color="6E6E6E")
THIN = Side(style="thin", color="D2D2D2")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")

wb = Workbook()
wb.remove(wb.active)

SHEETS = ["Настройки", "Линии", "Продукты", "Сырьё", "Рецептуры", "Сотрудники",
          "Смены", "Праздники", "График", "Процессы", "Гант", "Сводка", "Справка"]

# Официальные нерабочие дни РФ 2026-2027 (можно править на листе «Праздники»)
HOLIDAYS = []
for _d in range(1, 9):
    HOLIDAYS.append((date(2026, 1, _d), "Новогодние каникулы"))
HOLIDAYS += [
    (date(2026, 2, 23), "День защитника Отечества"),
    (date(2026, 3, 9), "Перенос с 8 марта"),
    (date(2026, 5, 1), "Праздник Весны и Труда"),
    (date(2026, 5, 11), "Перенос с 9 мая"),
    (date(2026, 6, 12), "День России"),
    (date(2026, 11, 4), "День народного единства"),
]
for _d in range(1, 9):
    HOLIDAYS.append((date(2027, 1, _d), "Новогодние каникулы"))
HOLIDAYS += [
    (date(2027, 2, 23), "День защитника Отечества"),
    (date(2027, 3, 8), "Международный женский день"),
    (date(2027, 5, 1), "Праздник Весны и Труда"),
    (date(2027, 5, 9), "День Победы"),
    (date(2027, 6, 12), "День России"),
    (date(2027, 11, 4), "День народного единства"),
]
HOLIDAY_SET = {d for d, _ in HOLIDAYS}

OFF_FILL = PatternFill("solid", fgColor="FCE4D6")     # бледно-оранжевый
OFF_FILL_NIGHT = PatternFill("solid", fgColor="F8CBAD")


def is_day_off(d):
    return d.weekday() >= 5 or d in HOLIDAY_SET


for name in SHEETS:
    wb.create_sheet(name)


def title(ws, text, sub=""):
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT
    if sub:
        ws["A2"] = sub
        ws["A2"].font = SUB_FONT


def headers(ws, cols, row=3):
    for i, h in enumerate(cols, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.alignment = CENTER
        c.border = BOX
    ws.row_dimensions[row].height = 34


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def table_borders(ws, first_row, last_row, ncols):
    for r in range(first_row, last_row + 1):
        for c in range(1, ncols + 1):
            ws.cell(row=r, column=c).border = BOX


# ---------------------------------------------------------------- Настройки
ws = wb["Настройки"]
title(ws, "Планировщик производства",
      "Единый инструмент: справочники, смены, процессы и диаграмма Ганта.")
ws["A3"] = "Дата начала горизонта"
ws["A4"] = "Дней в горизонте"
ws["A5"] = "Шаг шкалы"
for r in (3, 4, 5):
    ws.cell(row=r, column=1).font = Font(bold=True)
    cell = ws.cell(row=r, column=2)
    cell.fill = PatternFill("solid", fgColor="FFF2CC")
    cell.border = BOX
ws["B3"] = date(2026, 12, 1)
ws["B3"].number_format = "dd.mm.yyyy"
ws["B4"] = 31
ws["B5"] = "1 час"
ws["A7"] = "Шаг: «1 час» или «30 минут». Длительность всегда округляется вверх."
ws["A7"].font = SUB_FONT
ws["A8"] = "Горизонт: до 92 дней. Смены (время) задаются на листе «Смены», люди — на листе «График»."
ws["A8"].font = SUB_FONT

# ---- палитра цветов процессов (столбец C — номер, D — образец цвета) ----
ws["C1"] = "Палитра цветов процессов"
ws["C1"].font = Font(bold=True, size=11)
ws["C2"] = "№"
ws["D2"] = "цвет"
for cell in (ws["C2"], ws["D2"]):
    cell.font = Font(bold=True, size=9)
    cell.alignment = Alignment(horizontal="center")
PALETTE = [
    "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5",
    "70AD47", "264478", "9E480E", "636363", "997300",
    "255E91", "43682B", "7B2E8E", "FF6384", "00B0F0",
    "92D050", "C00000", "7030A0", "00B0A0", "8C564B",
]
for i, hexc in enumerate(PALETTE):
    r = 3 + i
    ncell = ws.cell(row=r, column=3, value=i + 1)
    ncell.alignment = Alignment(horizontal="center")
    ncell.number_format = "0"
    sw = ws.cell(row=r, column=4)
    sw.fill = PatternFill("solid", fgColor=hexc)
    sw.border = BOX
ws["C25"] = "Залейте D3:D22 любыми цветами. В «Процессах» → «Цвет» пишется номер 1–20;"
ws["C25"].font = SUB_FONT
ws["C26"] = "этим цветом красится полоса процесса на «Ганте»."
ws["C26"].font = SUB_FONT

# ---- смены (бригады): название + цвет ----
TEAMS = [("Смена 1", "FFF2CC"), ("Смена 2", "DDEBF7"),
         ("Смена 3", "E2EFDA"), ("Праймер", "FCE4D6")]
ws["F1"] = "Смены (бригады)"
ws["F1"].font = Font(bold=True, size=11)
ws["F2"] = "Название"
ws["G2"] = "цвет"
for cell in (ws["F2"], ws["G2"]):
    cell.font = Font(bold=True, size=9)
    cell.alignment = Alignment(horizontal="center")
for i, (nm, hexc) in enumerate(TEAMS):
    r = 3 + i
    nc = ws.cell(row=r, column=6, value=nm)
    nc.border = BOX
    sw = ws.cell(row=r, column=7)
    sw.fill = PatternFill("solid", fgColor=hexc)
    sw.border = BOX
ws["F22"] = "Список можно дополнять: название пишется в столбец F, цвет — заливкой в G."
ws["F22"].font = SUB_FONT
ws["F23"] = "Эти названия выбираются в «Сотрудниках» и «Графике» (столбец «№ смены»)."
ws["F23"].font = SUB_FONT

ws["A10"] = "Порядок работы"
ws["A10"].font = Font(bold=True, size=11)
steps = [
    "1. Справочники: «Линии», «Продукты», «Сотрудники».",
    "2. Смены (время) и смены-бригады: здесь, на «Настройках» — названия бригад и цвета.",
    "3. График: коды Д/Н по дням месяца для каждого человека.",
    "4. «Процессы»: линия, продукт, количество, начало. Нажать кнопку.",
    "5. Смотреть «Гант» и «Сводку».",
]
for i, s in enumerate(steps):
    ws.cell(row=11 + i, column=1, value=s).font = Font(size=10)
widths(ws, {"A": 74, "B": 16, "C": 5, "D": 8, "E": 2, "F": 16, "G": 8})
ws.sheet_properties.tabColor = "1F4E79"

# ---------------------------------------------------------------- Линии
ws = wb["Линии"]
title(ws, "Линии и станки",
      "Тип линии (ПЭ / Адгезив / ЛУЭ) связывает линию с продуктами. "
      "Код линии должен совпадать с кодом в процессах.")
headers(ws, ["Код", "Название", "Тип линии", "Скорость, ед/мин", "Ручьи", "Люди", "Цвет",
             "Активен", "Цех"])
lines = [
    ("6-АДГ", "Линия 6 АДГ", "Адгезив", 25, 2, 2, "4472C4", "Да", "Основной"),
    ("7-АДГ", "Линия 7 АДГ", "Адгезив", 25, 2, 2, "ED7D31", "Да", "Основной"),
    ("1-ПЭ", "Линия 1 ПЭ", "ПЭ", 30, 2, 2, "70AD47", "Да", "Основной"),
    ("2-ПЭ", "Линия 2 ПЭ", "ПЭ", 30, 2, 2, "FFC000", "Да", "Основной"),
    ("8-БИТУМ", "Битумная линия", "Битум", 15, 1, 2, "7030A0", "Да", "Основной"),
    ("10-НАРЕЗКА", "Нарезка", "Нарезка", 40, 1, 1, "00B0F0", "Да", "Основной"),
    ("ЛУЭ 2", "ЛУЭ 2", "ЛУЭ", 20, 2, 2, "FF6384", "Да", "Основной"),
    ("120", "Линия 120", "Адгезив", 18, 2, 2, "92D050", "Да", "Основной"),
    ("DPM 90", "DPM 90", "Адгезив", 22, 2, 2, "0070C0", "Да", "Основной"),
]
for i, row in enumerate(lines):
    r = 4 + i
    for c, v in enumerate(row, start=1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.border = BOX
        if c == 1:
            cell.font = Font(bold=True)
    ws.cell(row=r, column=7).fill = PatternFill("solid", fgColor=row[6])
table_borders(ws, 4, 3 + len(lines), 9)
widths(ws, {"A": 14, "B": 22, "C": 12, "D": 15, "E": 8, "F": 8, "G": 9, "H": 9, "I": 12})
ws.freeze_panes = "A4"
ws.sheet_properties.tabColor = "4472C4"

dv_kind = DataValidation(type="list", formula1='"ПЭ,Адгезив,ЛУЭ,Битум,Нарезка"',
                         allow_blank=True, showErrorMessage=False)
ws.add_data_validation(dv_kind)
dv_kind.add("C4:C200")
dv_shop_l = DataValidation(type="list", formula1='"Основной,Праймер"', allow_blank=True,
                           showErrorMessage=False)
ws.add_data_validation(dv_shop_l)
dv_shop_l.add("I4:I200")

# ---------------------------------------------------------------- Продукты
ws = wb["Продукты"]
title(ws, "Продукты",
      "Карточка продукта: тип линии, вид продукции, размеры для сырья и технология по умолчанию. "
      "Добавлять и менять — кнопками сверху.")
headers(ws, ["Код", "Название", "Краткое название", "Тип линии", "Вид продукции",
             "Ед. изм.", "Ширина", "Толщина", "Нач. толщина", "Расч. толщина",
             "Кромки", "Ширина кромки, мм", "Ручьи", "Расч. ширина", "Плотность",
             "Скорость", "Люди", "Наладка, мин", "Активен"])
LASTP = 200
for r in range(4, LASTP + 1):
    ws.cell(row=r, column=9).number_format = "0.00"
    ws.cell(row=r, column=10).number_format = "0.00"
    ws.cell(row=r, column=7).number_format = "0.0#"
    ws.cell(row=r, column=8).number_format = "0.00"
    ws.cell(row=r, column=14).number_format = "0.0#"
    ws.cell(row=r, column=12).number_format = "0.0#"
    ws.cell(row=r, column=15).number_format = "0.00"
table_borders(ws, 4, 6, 19)
widths(ws, {"A": 16, "B": 24, "C": 22, "D": 11, "E": 12, "F": 7, "G": 9, "H": 9, "I": 10,
            "J": 11, "K": 9, "L": 12, "M": 7, "N": 11, "O": 10, "P": 9, "Q": 7, "R": 11, "S": 9})
ws.freeze_panes = "A4"
ws.row_dimensions[3].height = 44
ws.sheet_properties.tabColor = "70AD47"

dv_kind_p = DataValidation(type="list", formula1='"ПЭ,Адгезив,ЛУЭ,Битум,Нарезка"',
                           allow_blank=True, showErrorMessage=False)
ws.add_data_validation(dv_kind_p)
dv_kind_p.add(f"D4:D{LASTP}")
dv_view = DataValidation(type="list", formula1='"ПФ,ПЭ,ГП"', allow_blank=True,
                         showErrorMessage=False)
ws.add_data_validation(dv_view)
dv_view.add(f"E4:E{LASTP}")
dv_edges = DataValidation(type="list", formula1='"Да,Нет"', allow_blank=True,
                          showErrorMessage=False)
ws.add_data_validation(dv_edges)
dv_edges.add(f"K4:K{LASTP}")
dv_act_p = DataValidation(type="list", formula1='"Да,Нет"', allow_blank=True,
                          showErrorMessage=False)
ws.add_data_validation(dv_act_p)
dv_act_p.add(f"S4:S{LASTP}")
dv_dens = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True, showErrorMessage=False)
dv_speed = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True, showErrorMessage=False)
dv_people = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True, showErrorMessage=False)
ws.add_data_validation(dv_dens)
ws.add_data_validation(dv_speed)
ws.add_data_validation(dv_people)
dv_dens.add(f"O4:O{LASTP}")
dv_speed.add(f"P4:P{LASTP}")
dv_people.add(f"Q4:Q{LASTP}")

# ---------------------------------------------------------------- Сырьё
ws = wb["Сырьё"]
title(ws, "Сырьё и материалы",
      "Пока справочник. Проверка остатков и расхода появится во второй версии.")
headers(ws, ["Код", "Название", "Ед. изм.", "Остаток", "Мин. остаток", "Примечание"])
mats = [
    ("M-PE", "Полиэтилен", "кг", 12000, 1000, "Основное сырьё"),
    ("M-BITUM", "Битум", "кг", 8000, 800, ""),
    ("M-GLUE", "Клей", "кг", 500, 50, ""),
]
for i, row in enumerate(mats):
    for c, v in enumerate(row, start=1):
        ws.cell(row=4 + i, column=c, value=v)
table_borders(ws, 4, 3 + len(mats), 6)
widths(ws, {"A": 14, "B": 24, "C": 9, "D": 12, "E": 12, "F": 30})
ws.freeze_panes = "A4"
ws.sheet_properties.tabColor = "A5A5A5"

# ---------------------------------------------------------------- Рецептуры
ws = wb["Рецептуры"]
title(ws, "Рецептуры",
      "Расход сырья на единицу продукции или за час работы. Справочник для второй версии.")
headers(ws, ["Код продукта", "Код сырья", "Расход", "Ед. изм.", "Потери, %", "Способ"])
table_borders(ws, 4, 4, 6)
widths(ws, {"A": 14, "B": 14, "C": 10, "D": 9, "E": 10, "F": 14})
ws.freeze_panes = "A4"
ws.sheet_properties.tabColor = "A5A5A5"

# ---------------------------------------------------------------- Сотрудники
ws = wb["Сотрудники"]
title(ws, "Сотрудники",
      "Список людей. ID используется на листе «График». Добавлять и менять — кнопками сверху.")
headers(ws, ["ID", "ФИО", "Разряд", "№ смены", "Цех", "Активен", "Примечание"])
LASTE = 200
for r in range(4, LASTE + 1):
    table_borders(ws, r, r, 7)
widths(ws, {"A": 8, "B": 26, "C": 10, "D": 14, "E": 12, "F": 9, "G": 30})
ws.freeze_panes = "A4"
ws.sheet_properties.tabColor = "ED7D31"

dv_team_e = DataValidation(type="list", formula1="'Настройки'!$F$3:$F$20",
                           allow_blank=True, showErrorMessage=False)
ws.add_data_validation(dv_team_e)
dv_team_e.add(f"D4:D{LASTE}")
dv_shop_e = DataValidation(type="list", formula1='"Основной,Праймер"', allow_blank=True,
                           showErrorMessage=False)
ws.add_data_validation(dv_shop_e)
dv_shop_e.add(f"E4:E{LASTE}")
dv_act_e = DataValidation(type="list", formula1='"Да,Нет"', allow_blank=True,
                          showErrorMessage=False)
ws.add_data_validation(dv_act_e)
dv_act_e.add(f"F4:F{LASTE}")

# ---------------------------------------------------------------- Смены
ws = wb["Смены"]
title(ws, "Смены (время работы)",
      "Начало, конец, перерыв и цвет заливки. Цвет используется как фон шкалы в Ганте. "
      "Бригады (Смена 1/2/3, Праймер) задаются на листе «Настройки».")
headers(ws, ["Код", "Название", "Начало", "Конец", "Перерыв, мин", "Цвет", "Коэф.", "Активен"])
shifts = [
    ("Д", "День", 8 / 24, 20 / 24, 0, "FFF2CC", 1, "Да"),
    ("Н", "Ночь", 20 / 24, 8 / 24, 0, "DDEBF7", 1, "Да"),
]
for i, row in enumerate(shifts):
    r = 4 + i
    for c, v in enumerate(row, start=1):
        cell = ws.cell(row=r, column=c, value=v)
        if c in (3, 4):
            cell.number_format = "hh:mm"
    ws.cell(row=r, column=6).fill = PatternFill("solid", fgColor=row[5])
    ws.cell(row=r, column=6).value = None
table_borders(ws, 4, 3 + len(shifts), 8)
widths(ws, {"A": 8, "B": 16, "C": 10, "D": 10, "E": 12, "F": 9, "G": 8, "H": 9})
ws.freeze_panes = "A4"
ws.sheet_properties.tabColor = "FFC000"

# ---------------------------------------------------------------- Праздники
ws = wb["Праздники"]
title(ws, "Праздники",
      "Официальные нерабочие дни. Используются для окраски в «Графике» и на шкале «Ганта». "
      "Список можно править и дополнять.")
headers(ws, ["Дата", "Название"])
for i, (d, nm) in enumerate(HOLIDAYS):
    r = 4 + i
    c = ws.cell(row=r, column=1, value=d)
    c.number_format = "dd.mm.yyyy"
    c.alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2, value=nm)
table_borders(ws, 4, 3 + len(HOLIDAYS), 2)
widths(ws, {"A": 14, "B": 40})
ws.freeze_panes = "A4"
ws.sheet_properties.tabColor = "F4B183"

# ---------------------------------------------------------------- График
ws = wb["График"]
title(ws, "График смен на месяц",
      "Коды: Д — день, Н — ночь, В — выходной, Б — больничный, О — отпуск, С — свой счёт. "
      "Пусто = выходной. Учитываются только коды, совпадающие с листом «Смены».")
DAYS = 31
start = date(2026, 12, 1)
day_dates = [start + timedelta(days=d) for d in range(DAYS)]
hdr = ["ID", "ФИО", "№ смены", "Цех"] + day_dates
headers(ws, hdr)
ws.cell(row=2, column=4, value="день недели").font = SUB_FONT
for d, dd in enumerate(day_dates):
    c = ws.cell(row=2, column=5 + d, value=dd.isoweekday())
    c.font = Font(size=8, color="7F7F7F")
    c.alignment = Alignment(horizontal="center")
    if is_day_off(dd):
        c.fill = OFF_FILL
for d, dd in enumerate(day_dates):
    c = ws.cell(row=3, column=5 + d)
    c.number_format = "dd.mm"
    if is_day_off(dd):
        c.fill = OFF_FILL
        c.font = Font(bold=True, size=8, color="833C0B")
    else:
        c.font = Font(bold=True, size=8)
table_borders(ws, 2, 40, 4 + DAYS)
widths(ws, {"A": 7, "B": 24, "C": 13, "D": 11})
for d in range(DAYS):
    ws.column_dimensions[get_column_letter(5 + d)].width = 5
ws.freeze_panes = "E4"
ws.row_dimensions[1].height = 24
ws.sheet_properties.tabColor = "00B0F0"

dv_team_r = DataValidation(type="list", formula1="'Настройки'!$F$3:$F$20",
                           allow_blank=True, showErrorMessage=False)
ws.add_data_validation(dv_team_r)
dv_team_r.add("C4:C200")
dv_shop_r = DataValidation(type="list", formula1='"Основной,Праймер"', allow_blank=True,
                           showErrorMessage=False)
ws.add_data_validation(dv_shop_r)
dv_shop_r.add("D4:D200")

# ---------------------------------------------------------------- Процессы
ws = wb["Процессы"]
title(ws, "Процессы",
      "Заполните строки и нажмите «Пересчитать и нарисовать». Пустые «Люди», «Скорость», "
      "«Ручьи» берутся из карточки продукта, затем из линии. "
      "Двойной щелчок по колонке «Начало» открывает окно выбора даты и времени.")
headers(ws, ["ID", "Заказ", "Клиент", "Линия", "Продукт", "Кол-во", "Ед.", "Начало",
             "Люди", "Скорость", "Ручьи", "Цвет", "Примечание", "Длит., ч", "Конец",
             "Статус", "Сообщение"])
LAST = 200
for r in range(4, LAST + 1):
    ws.cell(row=r, column=17).alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(row=r, column=16).alignment = Alignment(wrap_text=True, vertical="center")
    ws.cell(row=r, column=8).number_format = "dd.mm.yyyy hh:mm"
    ws.cell(row=r, column=15).number_format = "dd.mm.yyyy hh:mm"
    ws.cell(row=r, column=14).number_format = "0.00"
    ws.cell(row=r, column=6).number_format = "0"
    ws.cell(row=r, column=9).number_format = "0.0#"
    ws.cell(row=r, column=10).number_format = "0.0#"
    ws.cell(row=r, column=11).number_format = "0.0#"
table_borders(ws, 4, LAST, 17)
widths(ws, {"A": 7, "B": 9, "C": 18, "D": 13, "E": 16, "F": 10, "G": 6, "H": 17,
            "I": 7, "J": 9, "K": 7, "L": 7, "M": 20, "N": 9, "O": 17, "P": 15, "Q": 46})
ws.freeze_panes = "A4"
ws.sheet_properties.tabColor = "C00000"

dv_line = DataValidation(type="list", formula1="'Линии'!$A$4:$A$40", allow_blank=True,
                         showErrorMessage=False)
dv_prod = DataValidation(type="list", formula1="'Продукты'!$A$4:$A$200", allow_blank=True,
                         showErrorMessage=False)
ws.add_data_validation(dv_line)
ws.add_data_validation(dv_prod)
dv_line.add(f"D4:D{LAST}")
dv_prod.add(f"E4:E{LAST}")

dv_color = DataValidation(type="list", formula1='"1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20"',
                          allow_blank=True, showErrorMessage=False)
ws.add_data_validation(dv_color)
dv_color.add(f"L4:L{LAST}")

# ---------------------------------------------------------------- Гант
ws = wb["Гант"]
ws["D1"] = "Диаграмма Ганта"
ws["D1"].font = TITLE_FONT
ws["D2"] = "Лист заполняется автоматически кнопкой «Пересчитать и нарисовать» на листе «Процессы»."
ws["D2"].font = SUB_FONT
ws["D4"] = "Пока пусто. Нажмите «Пересчитать и нарисовать» на листе «Процессы»."
ws["D4"].font = Font(italic=True, color="808080")
ws.sheet_properties.tabColor = "7030A0"

# ---------------------------------------------------------------- Сводка
ws = wb["Сводка"]
title(ws, "Сводка", "Заполняется автоматически при пересчёте.")
ws["A4"] = "Пока пусто. Нажмите «Пересчитать и нарисовать» на листе «Процессы»."
ws["A4"].font = Font(italic=True, color="808080")
ws.sheet_properties.tabColor = "7030A0"

# ---------------------------------------------------------------- Справка
ws = wb["Справка"]
title(ws, "Как пользоваться", "")
help_lines = [
    ("1. Заполните «Линии»: код, тип линии (ПЭ / Адгезив / ЛУЭ), скорость, ручьи, люди, цех.", False),
    ("2. «Продукты»: тип линии (кнопками «Новый продукт», «Изменить»), вид продукции ПФ/ПЭ/ГП, размеры.", False),
    ("3. Проверьте «Смены» (время работы) и смены-бригады на «Настройках» (названия и цвета).", False),
    ("4. Проверьте «Праздники»: официальные нерабочие дни.", False),
    ("5. Заполните «График»: коды Д/Н/В/Б/О/С по дням. Кнопки сверху красят выделенный диапазон.", False),
    ("6. Внесите процессы: линия, продукт, количество, начало (двойной щелчок по «Начало» открывает окно даты и времени).", False),
    ("7. Нажмите «Пересчитать и нарисовать».", False),
    ("", False),
    ("Как связаны линия и продукт:", True),
    ("— у линии есть «Тип линии» (ПЭ / Адгезив / ЛУЭ);", False),
    ("— в продукте назначается тип линии, а не конкретная линия;", False),
    ("— в процессе выбирается конкретная линия того же типа (форма процесса показывает только подходящие линии).", False),
    ("", False),
    ("Цеха:", True),
    ("— у сотрудника и у линии есть «Цех»: «Основной» или «Праймер»;", False),
    ("— процессы разных цехов не мешают друг другу, а люди одного цеха не закрывают смены другого;", False),
    ("— пустой цех считается «Основной».", False),
    ("", False),
    ("Что проверяет расчёт:", True),
    ("— тип линии против типа линии в продукте;", False),
    ("— пересечение процессов на одной линии;", False),
    ("— время вне смен;", False),
    ("— нехватку людей по сменам внутри одного цеха (сравнение с графиком);", False),
    ("— выход за пределы горизонта;", False),
    ("— попадание на выходной или праздник (статус «Выходные» и подсказка, сколько успеете до выходных).", False),
    ("", False),
    ("Длительность = количество / (скорость × ручьи), округление вверх до шага.", False),
    ("На полосе Ганта: номер заказа, краткое название продукта и количество.", False),
    ("Фон шкалы: день — бледно-жёлтый, ночь — светло-синий (цвета с листа «Смены»).", False),
    ("Новый сотрудник из «Сотрудников» сам появляется в «Графике» при пересчёте.", False),
    ("Сотрудник с «Активен = Нет» остаётся в списке, но не учитывается в расчёте.", False),
    ("ID процесса присваивается сам: 1, 2, 3, 4, 5 …", False),
    ("Кнопка «Сортировка» на «Процессах» выстраивает процессы по дате и времени начала.", False),
    ("", False),
    ("Сырьё, импорт из Excel/CSV и SQL — вторая версия.", False),
]
for i, (text, bold) in enumerate(help_lines):
    cell = ws.cell(row=3 + i, column=1, value=text if text else None)
    cell.font = Font(bold=bold, size=11 if bold else 10)
widths(ws, {"A": 118})
ws.sheet_properties.tabColor = "A5A5A5"

wb.active = wb.sheetnames.index("Процессы")
wb.save(OUT)
print("OK", OUT, os.path.getsize(OUT))
