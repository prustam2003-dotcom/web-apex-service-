#!/usr/bin/env python3
"""Простое сравнение побед в тендерах по страхованию: до сентября 2026 и с сентября 2026.

Сколько тендеров и на какую сумму выиграли наши компании (Apex Insurance, Kafolat,
Asia Insurance) и все остальные страховщики в каждом периоде.

Данные: output/raw_deals.json (скачать: python3 uzex_insurance.py 2026-01-01).
Запуск:  python build_comparison.py   (нужен openpyxl)
"""
import json
import re
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

import uzex_insurance as u
from build_excel import FONT, MONEY, PCT, REJECT_FILL, TOTAL_FILL, body_cell, style_header

# Курируемые компании: ИНН (если известен) или шаблон названия.
OUR_COMPANIES = [
    ("Apex Insurance", "305684696", None),
    ("Kafolat", "202288236", None),
    ("Asia Insurance", "205613819", re.compile(r"(?<![a-z])asia[\s-]*insurance", re.IGNORECASE)),
]
NOT_OURS = "—"
BEFORE_START = datetime(2026, 1, 1)
SPLIT = datetime(2026, 9, 1)
BEFORE, AFTER = "До сентября", "С сентября"
OUT_FILE = u.OUT_DIR / "Сравнение_Апекс_до_и_после_сентября_2026.xlsx"

OUR_FILL = PatternFill("solid", fgColor="FFF2CC")
SHEET = "Все сделки"

COLUMNS = [
    ("№", 5), ("Дата сделки", 12), ("Период", 13), ("Страховщик-победитель", 34),
    ("ИНН страховщика", 13), ("Наша компания", 15), ("Предмет закупки", 55), ("Вид страхования", 24),
    ("Заказчик", 32), ("Стартовая цена", 17), ("Цена сделки", 17), ("Снижение цены", 11),
    ("Участников", 11), ("Валюта", 9), ("Сорвана", 9), ("Статус сделки", 28),
    ("Ссылка на лот", 12),
]
COL = {name: get_column_letter(i + 1) for i, (name, _) in enumerate(COLUMNS)}


def our_company(inn, name):
    for label, our_inn, pattern in OUR_COMPANIES:
        if (our_inn and inn == our_inn) or (pattern and pattern.search(name or "")):
            return label
    return NOT_OURS


def clean_name(name):
    text = re.sub(r"[\"“”«»`'‘’]+", "", name or "")
    return re.sub(r"\s+", " ", text).strip()


def load_deals():
    raw = u.unique_by(json.loads((u.OUT_DIR / "raw_deals.json").read_text(encoding="utf-8")), "deal_id")
    rows = []
    for r in raw:
        dt = u.row_date(r, u.DEAL_DATE_KEYS)
        if dt and dt >= BEFORE_START and u.is_insurance_deal(r):
            rows.append((dt, u.normalize_deal(r)))
    rows.sort(key=lambda x: x[0])
    names = defaultdict(Counter)
    for _, d in rows:
        names[d["ИНН победителя"] or d["победитель"]][clean_name(d["победитель"])] += 1
    display = {inn: c.most_common(1)[0][0] for inn, c in names.items()}
    return rows, display


def rng(col, last):
    return "'{}'!${}$2:${}${}".format(SHEET, COL[col], COL[col], last)


def write_data_sheet(ws, rows, display):
    ws.title = SHEET
    for i, (name, width) in enumerate(COLUMNS, start=1):
        ws.cell(row=1, column=i, value=name)
        ws.column_dimensions[get_column_letter(i)].width = width
    style_header(ws, 1, len(COLUMNS))
    n, o = COL["Стартовая цена"], COL["Цена сделки"]
    for idx, (dt, d) in enumerate(rows, start=1):
        r = idx + 1
        inn = str(d["ИНН победителя"])
        ours = our_company(inn, d["победитель"])
        values = {
            "№": idx, "Дата сделки": dt.date(), "Период": BEFORE if dt < SPLIT else AFTER,
            "Страховщик-победитель": display.get(d["ИНН победителя"] or d["победитель"], d["победитель"]),
            "ИНН страховщика": inn, "Наша компания": ours,
            "Предмет закупки": d["предмет"], "Вид страхования": d["вид страхования"],
            "Заказчик": d["заказчик"], "Стартовая цена": d["стартовая цена"], "Цена сделки": d["цена сделки"],
            "Снижение цены": '=IF({n}{r}>0,({n}{r}-{o}{r})/{n}{r},"")'.format(n=n, o=o, r=r),
            "Участников": d["участников"], "Валюта": d["валюта"],
            "Сорвана": "да" if d["сорвана"] else "нет",
            "Статус сделки": d["статус"],
            "Ссылка на лот": "открыть" if d["ссылка"] else "",
        }
        fmts = {"Дата сделки": "DD.MM.YYYY", "Стартовая цена": MONEY, "Цена сделки": MONEY,
                "Снижение цены": PCT, "Участников": "0"}
        wrap = ("Страховщик-победитель", "Предмет закупки", "Заказчик", "Статус сделки")
        for c, (name, _) in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=r, column=c, value=values[name])
            body_cell(cell, fmts.get(name), wrap=name in wrap)
            if ours != NOT_OURS:
                cell.fill = OUR_FILL
            elif d["сорвана"]:
                cell.fill = REJECT_FILL
        if d["ссылка"]:
            link = ws.cell(row=r, column=len(COLUMNS))
            link.hyperlink = d["ссылка"]
            link.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = "A1:{}{}".format(get_column_letter(len(COLUMNS)), len(rows) + 1)
    return len(rows) + 1


def wins(last, period_ref, extra=""):
    """COUNTIFS по состоявшимся сделкам периода (+ доп. условие)."""
    return 'COUNTIFS({},{},{},"нет"{})'.format(rng("Период", last), period_ref, rng("Сорвана", last), extra)


def amount(last, period_ref, extra=""):
    return 'SUMIFS({},{},{},{},"нет",{},"Сум"{})'.format(
        rng("Цена сделки", last), rng("Период", last), period_ref, rng("Сорвана", last),
        rng("Валюта", last), extra)


PERIOD_HEADERS = ["{}: побед".format(BEFORE), "{}: сумма, сум".format(BEFORE),
                  "{}: побед".format(AFTER), "{}: сумма, сум".format(AFTER)]
PERIOD_FORMATS = ["0", MONEY, "0", MONEY]


def period_cells(last, crit):
    """Побед и сумма до и после — четыре формулы."""
    before, after = '"{}"'.format(BEFORE), '"{}"'.format(AFTER)
    return ["=" + wins(last, before, crit), "=" + amount(last, before, crit),
            "=" + wins(last, after, crit), "=" + amount(last, after, crit)]


def write_row(ws, r, values, formats, fill=None, bold=False):
    for c, (v, f) in enumerate(zip(values, formats), start=1):
        cell = ws.cell(row=r, column=c, value=v)
        body_cell(cell, f, wrap=c == 1)
        if fill:
            cell.fill = fill
        if bold:
            cell.font = Font(name=FONT, size=10, bold=True)


def write_summary(ws, last):
    ws.title = "Итоги"
    ws.column_dimensions["A"].width = 34
    for col in "BCDE":
        ws.column_dimensions[col].width = 20
    ws["A1"] = "Тендеры по страхованию: до сентября и с сентября 2026"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ws["A2"] = "До сентября — 01.01–31.08.2026 (8 мес.), с сентября — 01.09–{} ({} мес.)".format(
        datetime.now().strftime("%d.%m.%Y"), round((datetime.now() - SPLIT).days / 30.44, 1))
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")

    for c, h in enumerate(["Компания"] + PERIOD_HEADERS, start=1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, 5)
    ws.row_dimensions[4].height = 32
    labels = [label for label, _, _ in OUR_COMPANIES]
    who = rng("Наша компания", last)
    r = 4
    for label in labels:
        r += 1
        write_row(ws, r, [label] + period_cells(last, ",{},$A{}".format(who, r)),
                  [None] + PERIOD_FORMATS, OUR_FILL)
    r += 1
    write_row(ws, r, ["Наши три компании вместе"] + ["=SUM({0}5:{0}{1})".format(c, r - 1) for c in "BCDE"],
              [None] + PERIOD_FORMATS, OUR_FILL, bold=True)
    ours_row = r
    r += 1
    write_row(ws, r, ["Все другие страховщики"] + period_cells(last, ',{},"{}"'.format(who, NOT_OURS)),
              [None] + PERIOD_FORMATS)
    r += 1
    write_row(ws, r, ["Всего на рынке"] + ["={0}{1}+{0}{2}".format(c, ours_row, r - 1) for c in "BCDE"],
              [None] + PERIOD_FORMATS, TOTAL_FILL, bold=True)

    notes = [
        "Считаются только состоявшиеся тендеры (без отказов), суммы — в сумах.",
        "В июне Apex выиграл Uzbekistan Airways на 269 млрд сум — одна такая сделка даёт большую часть суммы до сентября.",
        "Площадка показывает только победителя: где участвовали и проиграли — не видно.",
        "Рейтинг всех страховщиков — лист «Все страховщики», каждая сделка — лист «Все сделки».",
    ]
    for i, text in enumerate(notes, start=r + 2):
        ws.cell(row=i, column=1, value=text).font = Font(name=FONT, italic=True, size=10, color="595959")


def write_ranking(ws, last, insurers):
    ws.title = "Все страховщики"
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 42
    for col in "CDEF":
        ws.column_dimensions[col].width = 20
    for c, h in enumerate(["Место", "Страховщик"] + PERIOD_HEADERS, start=1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, 6)
    ws.row_dimensions[1].height = 32
    inn_rng = rng("ИНН страховщика", last)
    r = 1
    for place, (inn, name) in enumerate(insurers, start=1):
        r += 1
        values = [place, name] + period_cells(last, ',{},"{}"'.format(inn_rng, inn))
        ours = our_company(inn, name) != NOT_OURS
        write_row(ws, r, values, ["0", None] + PERIOD_FORMATS, OUR_FILL if ours else None, bold=ours)
    write_row(ws, r + 1, ["", "Итого"] + ["=SUM({0}2:{0}{1})".format(c, r) for c in "CDEF"],
              [None, None] + PERIOD_FORMATS, TOTAL_FILL, bold=True)
    ws.freeze_panes = "C2"


def main():
    rows, display = load_deals()
    if not rows or rows[0][0] >= SPLIT:
        raise SystemExit("Нет данных до сентября. Сначала скачайте: python3 uzex_insurance.py 2026-01-01")

    totals = defaultdict(float)
    for _, d in rows:
        if not d["сорвана"] and d["валюта"] in u.UZS_NAMES:
            totals[d["ИНН победителя"] or d["победитель"]] += d["цена сделки"] or 0
    # Только реально выигравшие (есть состоявшаяся сделка), по сумме за весь год.
    won = {d["ИНН победителя"] or d["победитель"] for _, d in rows if not d["сорвана"]}
    insurers = sorted(((k, v) for k, v in display.items() if k in won),
                      key=lambda kv: totals.get(kv[0], 0), reverse=True)

    wb = Workbook()
    summary = wb.active
    data_ws = wb.create_sheet(SHEET)
    last = write_data_sheet(data_ws, rows, display)
    write_summary(summary, last)
    write_ranking(wb.create_sheet("Все страховщики", 1), last, insurers)
    wb.save(OUT_FILE)
    print("Сделок: {} (с {}), страховщиков: {}. Файл: {}".format(
        len(rows), rows[0][0].date(), len(insurers), OUT_FILE))


if __name__ == "__main__":
    main()
