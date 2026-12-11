# -*- coding: utf-8 -*-
"""Переносит данные пользователя из старого файла в base.xlsx
(сотрудники, их график, продукты, процессы, смены, праздники).
Запускать после build_xlsx.py, перед inject.ps1."""
import os
import re
import sys
import warnings
from datetime import datetime, timedelta

import openpyxl
from copy import copy

warnings.filterwarnings("ignore")

HERE = os.path.dirname(os.path.abspath(__file__))
WORK_DIR = r"D:\Проекты (VBA -программы)\Проект Планирование"
NEW = os.path.join(HERE, "base.xlsx")

# Источник данных пользователя. Рабочий файл после обновления уже в новом
# формате, поэтому перенос берём из резервной копии старого формата.
SOURCE_CANDIDATES = [
    os.environ.get("PLANNER_SOURCE", ""),
    os.path.join(WORK_DIR, "Планировщик v1 (резерв перед обновлением 08.12.2026).xlsm"),
    os.path.join(WORK_DIR, "Планировщик v1.xlsm"),
]
OLD = next((p for p in SOURCE_CANDIDATES if p and os.path.exists(p)), "")

SHOP_BY_TEAM = {"ПРАЙМЕР": "Праймер"}
TEAM_BY_ID = {}
TEAM_COLOR = {
    "СМЕНА 1": "FFF2CC",
    "СМЕНА 2": "DDEBF7",
    "СМЕНА 3": "E2EFDA",
    "ПРАЙМЕР": "FCE4D6",
}


def norm(v):
    if v is None:
        return ""
    return str(v).strip()


def team_shop(team):
    t = norm(team).upper()
    return SHOP_BY_TEAM.get(t, "Основной")


def product_line_kind(kind):
    value = norm(kind).casefold()
    if value in ("пэ основа", "пэ", "пэ-основа"):
        return "ПЭ"
    if value in ("адгезив", "луэ", "битум", "нарезка"):
        return value[:1].upper() + value[1:]
    return norm(kind)


def main():
    if not os.path.exists(OLD):
        print("Нет старого файла:", OLD)
        return 1
    old = openpyxl.load_workbook(OLD, keep_vba=True, data_only=True)
    new = openpyxl.load_workbook(NEW, keep_vba=False)
    log = []
    print("источник:", OLD)

    # ---------- Сотрудники: ID, ФИО, Разряд, Активен, Примечание(смена)
    we = old["Сотрудники"]
    ne = new["Сотрудники"]
    # Новый формат: ID, ФИО, Разряд, № смены, Цех, Активен, Примечание.
    # Старый формат: ID, ФИО, Разряд, Активен, Примечание(смена).
    new_layout = "смен" in norm(we.cell(row=3, column=4).value).casefold()
    print("формат сотрудников:", "новый" if new_layout else "старый")
    old_roster = old["График"]
    legacy_roster_ids = {
        norm(old_roster.cell(row=rr, column=1).value)
        for rr in range(4, old_roster.max_row + 1)
        if norm(old_roster.cell(row=rr, column=1).value)
    }
    n_emp = 0
    employee_info = {}
    employee_active = {}
    for r in range(4, we.max_row + 1):
        eid = norm(we.cell(row=r, column=1).value)
        fio = norm(we.cell(row=r, column=2).value)
        if not eid or not fio:
            continue
        rng = norm(we.cell(row=r, column=3).value)
        if new_layout:
            team = norm(we.cell(row=r, column=4).value)
            shop = norm(we.cell(row=r, column=5).value) or team_shop(team)
            act = norm(we.cell(row=r, column=6).value) or "Да"
        else:
            act = norm(we.cell(row=r, column=4).value) or "Да"
            team = norm(we.cell(row=r, column=5).value)
            shop = team_shop(team)
        if team and team.upper() != "ПРАЙМЕР" and team.casefold() not in [f"смена {i}" for i in range(1, 4)]:
            raise ValueError("У сотрудника %r неизвестная смена %r" % (fio, team))
        # Старые демо-ID из графика (E1, E2...) не переносим, если
        # пользователь убрал их из списка сотрудников.
        if eid in legacy_roster_ids and re.fullmatch(r"[Ee]\d+", eid):
            continue
        employee_info[eid] = (team, shop)
        employee_active[eid] = act
        n_emp += 1
        row = 3 + n_emp
        ne.cell(row=row, column=1, value=int(eid) if eid.isdigit() else eid)
        ne.cell(row=row, column=2, value=fio)
        ne.cell(row=row, column=3, value=rng)
        ne.cell(row=row, column=4, value=team)
        ne.cell(row=row, column=5, value=shop)
        ne.cell(row=row, column=6, value=act)
        ne.cell(row=row, column=7, value="")
    log.append("сотрудники: %d" % n_emp)

    # ---------- График: ID, ФИО, № смены, Цех и дни
    wr = old["График"]
    nr = new["График"]
    # в новом файле дни начинаются с колонки 5 (было 3)
    days_old = [c for c in range(3, wr.max_column + 1)
                if isinstance(wr.cell(row=3, column=c).value, datetime)]
    n_rows = 0
    imported_ids = set(employee_info)
    roster_rows = {}
    for r in range(4, wr.max_row + 1):
        rid = norm(wr.cell(row=r, column=1).value)
        fio = norm(wr.cell(row=r, column=2).value)
        # Удаляем старые демо-строки: в новый график попадают только люди,
        # которые сейчас есть в справочнике сотрудников.
        if not rid or not fio or rid not in imported_ids or employee_active.get(rid, "Да").upper() == "НЕТ":
            continue
        n_rows += 1
        dst = 3 + n_rows
        roster_rows[rid] = dst
        nr.cell(row=dst, column=1, value=int(rid) if rid.isdigit() else rid)
        nr.cell(row=dst, column=2, value=fio)
        # бригада и цех — из «Сотрудников»
        team, shop = employee_info.get(rid, ("", "Основной"))
        nr.cell(row=dst, column=3, value=team)
        nr.cell(row=dst, column=4, value=shop)
        for i, c in enumerate(days_old):
            v = wr.cell(row=r, column=c).value
            if v is not None and norm(v):
                nr.cell(row=dst, column=5 + i, value=norm(v))
    # Если у реального сотрудника в старой книге ещё не было строки графика,
    # добавляем его из справочника без фиктивных назначений смен.
    for r in range(4, we.max_row + 1):
        eid = norm(we.cell(row=r, column=1).value)
        fio = norm(we.cell(row=r, column=2).value)
        if not eid or not fio or eid in roster_rows:
            continue
        if employee_active.get(eid, "Да").upper() == "НЕТ":
            continue
        n_rows += 1
        dst = 3 + n_rows
        team, shop = employee_info[eid]
        nr.cell(row=dst, column=1, value=int(eid) if eid.isdigit() else eid)
        nr.cell(row=dst, column=2, value=fio)
        nr.cell(row=dst, column=3, value=team)
        nr.cell(row=dst, column=4, value=shop)
    log.append("график: %d строк" % n_rows)

    # Цвета бригад по листу «Настройки» (ячейки G3:G6).
    for rr in range(3, 21):
        team = norm(new["Настройки"].cell(row=rr, column=6).value).upper()
        if team in TEAM_COLOR:
            new["Настройки"].cell(row=rr, column=7).fill = openpyxl.styles.PatternFill(
                "solid", fgColor=TEAM_COLOR[team]
            )

    # Цвет смены в колонке «№ смены» в графике.
    for rr in range(4, 4 + n_rows):
        team = norm(nr.cell(row=rr, column=3).value).upper()
        if team in TEAM_COLOR:
            nr.cell(row=rr, column=3).fill = openpyxl.styles.PatternFill(
                "solid", fgColor=TEAM_COLOR[team]
            )

    # ---------- Продукты: старые колонки -> новые
    wp = old["Продукты"]
    np_ = new["Продукты"]
    n_pr = 0
    new_product_rows = {}
    normalized_line_kind = {}
    for r in range(4, wp.max_row + 1):
        code = norm(wp.cell(row=r, column=1).value)
        if not code:
            continue
        name = norm(wp.cell(row=r, column=2).value)
        legacy_line = norm(wp.cell(row=r, column=10).value).casefold()
        short = norm(wp.cell(row=r, column=16).value) or norm(wp.cell(row=r, column=2).value)
        kind = product_line_kind(wp.cell(row=r, column=3).value)
        unit = norm(wp.cell(row=r, column=4).value) or "м"
        width = wp.cell(row=r, column=5).value
        thick = wp.cell(row=r, column=6).value
        calcw = wp.cell(row=r, column=8).value
        calct = wp.cell(row=r, column=9).value
        dens = wp.cell(row=r, column=7).value
        speed = wp.cell(row=r, column=11).value
        streams = wp.cell(row=r, column=12).value
        people = wp.cell(row=r, column=13).value
        setup = wp.cell(row=r, column=14).value
        act = norm(wp.cell(row=r, column=15).value) or "Да"
        legacy_view = norm(wp.cell(row=r, column=3).value).casefold()
        if legacy_view == "пэ основа":
            view = "ПЭ"
        elif legacy_view in ("адгезив", "битум", "нарезка", "луэ"):
            view = "ГП"
        try:
            if not isinstance(streams, (int, float)) or float(streams) <= 0:
                raise ValueError
        except (TypeError, ValueError):
            raise ValueError("У продукта %r некорректное число ручьёв: %r" % (code, streams))
        if not isinstance(thick, (int, float)) or thick <= 0:
            raise ValueError("У продукта %r некорректная толщина: %r" % (code, thick))
        if not isinstance(width, (int, float)) or width <= 0:
            raise ValueError("У продукта %r некорректная ширина: %r" % (code, width))
        legacy_code = legacy_line
        if legacy_code in ("луэ 2",):
            expected_kind = "ЛУЭ"
        elif legacy_code in ("1-пэ", "2-пэ"):
            expected_kind = "ПЭ"
        elif legacy_code in ("6-адг", "7-адг", "120", "dpm 90"):
            expected_kind = "Адгезив"
        elif legacy_code in ("8-битум",):
            expected_kind = "Битум"
        elif legacy_code in ("10-нарезка",):
            expected_kind = "Нарезка"
        else:
            expected_kind = kind
        normalized_line_kind[legacy_code] = expected_kind

        n_pr += 1
        dst = 3 + n_pr
        new_product_rows[r] = dst
        # вид продукции по коду: ГП/ПФ/ПЭ
        view = "ГП"
        cu = code.upper()
        if cu.startswith("ПЭ"):
            view = "ПЭ"
        elif cu.startswith("ПФ"):
            view = "ПФ"

        np_.cell(row=dst, column=1, value=code)
        np_.cell(row=dst, column=2, value=name)
        np_.cell(row=dst, column=3, value=short)
        product_kind = expected_kind
        np_.cell(row=dst, column=4, value=product_kind)
        np_.cell(row=dst, column=5, value=view)
        np_.cell(row=dst, column=6, value=unit)
        if width is None:
            width = 0
        np_.cell(row=dst, column=7, value=width)
        if thick is None:
            thick = 0
        np_.cell(row=dst, column=8, value=thick)
        # начальная толщина = толщина − расчётная (толщина адгезива)
        init = 0
        if legacy_line in ("6-адг", "7-адг", "луэ 2", "120", "dpm 90"):
            # Толщина основы по старой расчётной толщине — это наиболее
            # близкое восстановление поля «Начальная толщина».
            try:
                init = round(float(thick) - float(calct), 2)
            except (TypeError, ValueError):
                init = 0
        np_.cell(row=dst, column=9, value=init)
        calc_thick = max(0, round(float(thick) - init, 2))
        np_.cell(row=dst, column=10, value=calc_thick)
        has_edges = False
        try:
            has_edges = float(calcw) > float(width) + 0.005
        except (TypeError, ValueError):
            pass
        np_.cell(row=dst, column=11, value="Да" if has_edges else "Нет")
        # ширина кромки: из обратного расчёта (расч. ширина = ширина + кромка×2 при 1 ручье)
        edge = 25
        try:
            if has_edges and streams and float(streams) >= 1 and calcw and width:
                n = float(streams)
                edge = round((float(calcw) * n - float(width) * n) / 2)
                if edge <= 0 or edge > 200:
                    edge = 25
        except (TypeError, ValueError):
            edge = 25
        np_.cell(row=dst, column=12, value=edge if has_edges else 0)
        np_.cell(row=dst, column=13, value=streams)
        calc_width = 0
        try:
            if has_edges and streams and float(streams) >= 1:
                raw_width = (float(width) * float(streams) + edge * 2) / float(streams)
                calc_width = round(raw_width, 2)
            else:
                calc_width = float(width)
        except (TypeError, ValueError, ZeroDivisionError):
            calc_width = 0
        np_.cell(row=dst, column=14, value=calc_width)
        np_.cell(row=dst, column=15, value=dens)
        np_.cell(row=dst, column=16, value=speed)
        np_.cell(row=dst, column=17, value=people)
        np_.cell(row=dst, column=18, value=setup)
        np_.cell(row=dst, column=19, value=act)
    log.append("продукты: %d" % n_pr)

    # ---------- Линии: сохраняем справочник пользователя и переводим
    # старую колонку «Типы продукции» в новую «Тип линии».
    wl = old["Линии"]
    nl = new["Линии"]
    line_kind_by_code = {}
    n_lines = 0
    for r in range(4, wl.max_row + 1):
        code = norm(wl.cell(row=r, column=1).value)
        if not code:
            continue
        name = norm(wl.cell(row=r, column=2).value)
        allowed = norm(wl.cell(row=r, column=9).value).casefold()
        if "луэ" in name.casefold():
            line_kind = "ЛУЭ"
        elif "пэ основа" in allowed and "адгезив" not in allowed:
            line_kind = "ПЭ"
        elif "адгезив" in allowed and "пэ основа" not in allowed:
            line_kind = "Адгезив"
        elif code.casefold() in normalized_line_kind:
            line_kind = normalized_line_kind[code.casefold()]
        else:
            old_kind = norm(wl.cell(row=r, column=3).value).casefold()
            if old_kind in ("битум", "нарезка"):
                line_kind = old_kind.capitalize()
            elif "пэ" in code.casefold():
                line_kind = "ПЭ"
            else:
                # Смешанные старые линии не назначаем молча в неверный тип.
                line_kind = "ЛУЭ"

        n_lines += 1
        dst = 3 + n_lines
        line_kind_by_code[code.casefold()] = line_kind
        vals = [
            code, name, line_kind,
            wl.cell(row=r, column=4).value,
            wl.cell(row=r, column=5).value,
            wl.cell(row=r, column=6).value,
            None,
            norm(wl.cell(row=r, column=8).value) or "Да",
            "Праймер" if ("праймер" in name.casefold() or "праймер" in code.casefold()) else "Основной",
        ]
        for c, value in enumerate(vals, start=1):
            nl.cell(row=dst, column=c, value=value)
        # Цвета линий сохраняем как заливку; старый файл хранит их в ячейке.
        old_fill = wl.cell(row=r, column=7).fill
        if old_fill and old_fill.fill_type:
            nl.cell(row=dst, column=7).fill = copy(old_fill)
    log.append("линии: %d" % n_lines)

    # Линии с неоднозначным старым перечнем типов относим к категории
    # продукта, которому эта линия была назначена в прежнем справочнике.
    for r in range(4, nl.max_row + 1):
        code = norm(nl.cell(row=r, column=1).value).casefold()
        if code in normalized_line_kind:
            nl.cell(row=r, column=3, value=normalized_line_kind[code])

    # Старые карточки хранили конкретный код линии; преобразуем его в тип линии.
    for r, product_row in new_product_rows.items():
        legacy_code = norm(wp.cell(row=r, column=10).value).casefold()
        if legacy_code in line_kind_by_code:
            mapped = line_kind_by_code[legacy_code]
            if mapped in ("ПЭ", "Адгезив", "ЛУЭ"):
                np_.cell(row=product_row, column=4, value=mapped)
        product_row += 1

    # ---------- Процессы: колонки 1..13 + цвет (совпадают), результат пересчитаем
    wpr = old["Процессы"]
    npr_ = new["Процессы"]
    n_pc = 0
    for r in range(4, wpr.max_row + 1):
        if not norm(wpr.cell(row=r, column=4).value) and not norm(wpr.cell(row=r, column=5).value):
            continue
        n_pc += 1
        dst = 3 + n_pc
        for c in range(1, 14):
            v = wpr.cell(row=r, column=c).value
            if v is not None and norm(v):
                npr_.cell(row=dst, column=c, value=v)
    # В таблице продуктов теперь хранится тип линии, а в процессе — конкретный
    # код линии. Приводим продукты к типу линии согласно новому справочнику.
    line_kinds = {norm(nl.cell(row=rr, column=1).value).casefold(): norm(nl.cell(row=rr, column=3).value)
                  for rr in range(4, nl.max_row + 1)}
    product_kinds = {norm(np_.cell(row=rr, column=1).value).casefold(): norm(np_.cell(row=rr, column=4).value)
                     for rr in range(4, np_.max_row + 1)}
    for rr in range(4, 4 + n_pc):
        line_code = norm(npr_.cell(row=rr, column=4).value).casefold()
        prod_code = norm(npr_.cell(row=rr, column=5).value).casefold()
        if line_code and prod_code and line_code in line_kinds and prod_code in product_kinds:
            if line_kinds[line_code] != product_kinds[prod_code]:
                raise ValueError(
                    "Процесс в строке %d: линия %r имеет тип %r, продукт %r ожидает тип %r" %
                    (rr, line_code, line_kinds[line_code], prod_code, product_kinds[prod_code])
                )
    log.append("процессы: %d" % n_pc)

    # ---------- Смены (время) — переносим как есть, если пользователь менял
    ws_old = old["Смены"]
    ws_new = new["Смены"]
    shift_idx = 0
    for r in range(4, ws_old.max_row + 1):
        if not norm(ws_old.cell(row=r, column=1).value):
            continue
        dst = 4 + shift_idx
        shift_idx += 1
        for c in range(1, 9):
            v = ws_old.cell(row=r, column=c).value
            if c == 6:
                continue
            if v is not None and norm(v):
                ws_new.cell(row=dst, column=c, value=v)
    for r in range(4, 4 + shift_idx):
        code = norm(ws_new.cell(row=r, column=1).value)
        if code:
            ws_new.cell(row=r, column=6).fill = openpyxl.styles.PatternFill(
                "solid", fgColor="FFF2CC" if code.upper() == "Д" else "DDEBF7"
            )
    # Добавленные в версии пользователя коды смен сохраняем и не теряем.
    existing_codes = {norm(ws_new.cell(row=r, column=1).value).upper() for r in range(4, 4 + shift_idx)}
    dst = 4 + shift_idx
    for r in range(4, ws_old.max_row + 1):
        code = norm(ws_old.cell(row=r, column=1).value)
        if not code or code.upper() in existing_codes:
            continue
        for c in range(1, 9):
            v = ws_old.cell(row=r, column=c).value
            if c != 6 and v is not None and norm(v):
                ws_new.cell(row=dst, column=c, value=v)
        ws_new.cell(row=dst, column=6).fill = copy(ws_old.cell(row=r, column=6).fill)
        existing_codes.add(code.upper())
        dst += 1

    # ---------- Праздники — объединяем: старые + новые, без дублей
    wh_old = old["Праздники"]
    wh_new = new["Праздники"]
    have = set()
    for r in range(4, wh_new.max_row + 1):
        v = wh_new.cell(row=r, column=1).value
        if isinstance(v, datetime):
            have.add(v.date())
    add = []
    for r in range(4, wh_old.max_row + 1):
        v = wh_old.cell(row=r, column=1).value
        nm = norm(wh_old.cell(row=r, column=2).value)
        if isinstance(v, datetime) and v.date() not in have:
            add.append((v, nm))
            have.add(v.date())
        elif isinstance(v, (int, float)) and v > 1000:
            d = datetime(1899, 12, 30) + timedelta(days=float(v))
            if d.date() not in have:
                add.append((d, nm))
                have.add(d.date())
    row = wh_new.max_row + 1
    for v, nm in sorted(add):
        wh_new.cell(row=row, column=1, value=v)
        wh_new.cell(row=row, column=2, value=nm)
        row += 1
    log.append("праздники добавлено: %d" % len(add))

    new.save(NEW)
    print("ГОТОВО")
    for line in log:
        print(" -", line)
    return 0


if __name__ == "__main__":
    sys.exit(main())
