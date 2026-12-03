#!/usr/bin/env python3
"""Тендеры по страхованию в 2026: до сентября и с сентября — сколько было и сколько выиграли наши.

Данные: output/raw_deals.json.  Запуск:  python build_september.py  (нужен openpyxl)
"""
import json
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import uzex_insurance as u
from build_comparison import NOT_OURS, OUR_COMPANIES, OUR_FILL, clean_name, our_company, write_row
from build_excel import FONT, MONEY, REJECT_FILL, TOTAL_FILL, body_cell, style_header

YEAR_START = datetime(2026, 1, 1)
SPLIT = datetime(2026, 9, 1)
BEFORE, AFTER = "До сентября", "С сентября"
MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август",
          "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
OUT_FILE = u.OUT_DIR / "Тендеры_страхование_2026_до_и_с_сентября.xlsx"
LIST_SHEET = "Все тендеры 2026"
COLUMNS = [("№", 5), ("Дата", 12), ("Месяц", 11), ("Период", 13), ("Победитель", 34),
           ("Наша компания", 15), ("Заказчик", 32), ("Что страховали", 55), ("Сумма", 17),
           ("Валюта", 8), ("Состоялся", 11), ("Ссылка", 10)]
COL = {name: get_column_letter(i + 1) for i, (name, _) in enumerate(COLUMNS)}
GREY = Font(name=FONT, italic=True, size=10, color="595959")


def load():
    raw = u.unique_by(json.loads((u.OUT_DIR / "raw_deals.json").read_text(encoding="utf-8")), "deal_id")
    rows = []
    for r in raw:
        dt = u.row_date(r, u.DEAL_DATE_KEYS)
        if dt and dt >= YEAR_START and u.is_insurance_deal(r):
            d = u.normalize_deal(r)
            rows.append((dt, d, our_company(str(d["ИНН победителя"]), d["победитель"])))
    return sorted(rows, key=lambda x: x[0])


def rng(col, last):
    return "'{}'!${}$2:${}${}".format(LIST_SHEET, COL[col], COL[col], last)


def write_list(ws, rows, only_ours=False):
    for i, (name, width) in enumerate(COLUMNS, start=1):
        ws.cell(row=1, column=i, value=name)
        ws.column_dimensions[get_column_letter(i)].width = width
    style_header(ws, 1, len(COLUMNS))
    r = 1
    for dt, d, ours in rows:
        if only_ours and ours == NOT_OURS:
            continue
        r += 1
        values = [r - 1, dt.date(), MONTHS[dt.month - 1], BEFORE if dt < SPLIT else AFTER,
                  clean_name(d["победитель"]), ours, d["заказчик"], d["предмет"], d["цена сделки"],
                  d["валюта"], "нет (отказ)" if d["сорвана"] else "да", "открыть"]
        fill = OUR_FILL if ours != NOT_OURS else (REJECT_FILL if d["сорвана"] else None)
        fmts = [None, "DD.MM.YYYY", None, None, None, None, None, None, MONEY, None, None, None]
        for c, (v, f) in enumerate(zip(values, fmts), start=1):
            cell = ws.cell(row=r, column=c, value=v)
            body_cell(cell, f, wrap=c in (5, 7, 8))
            if fill:
                cell.fill = fill
        link = ws.cell(row=r, column=len(COLUMNS))
        link.hyperlink = d["ссылка"]
        link.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = "A1:{}{}".format(get_column_letter(len(COLUMNS)), r)
    return r


def write_months(ws, last, held):
    ws["A3"] = "По месяцам"
    ws["A3"].font = Font(name=FONT, bold=True, size=12)
    for c, h in enumerate(["Месяц", "Тендеров состоялось", "Выиграли наши", "Выиграли другие"], start=1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, 4)
    fmts = [None, "0", "0", "0"]
    r = 4
    blocks = []
    for title, months in ((BEFORE, MONTHS[:8]), (AFTER, MONTHS[8:])):
        first = r + 1
        for month in months:
            r += 1
            crit = '{},$A{}{}'.format(rng("Месяц", last), r, held)
            write_row(ws, r, [month, "=COUNTIFS({})".format(crit),
                              '=COUNTIFS({},{},"<>{}")'.format(crit, rng("Наша компания", last), NOT_OURS),
                              "=B{0}-C{0}".format(r)], fmts)
        r += 1
        write_row(ws, r, ["Итого {}".format(title.lower())] +
                  ["=SUM({0}{1}:{0}{2})".format(c, first, r - 1) for c in "BCD"], fmts, TOTAL_FILL, bold=True)
        blocks.append(r)
    r += 1
    write_row(ws, r, ["Всего за год"] + ["={0}{1}+{0}{2}".format(c, *blocks) for c in "BCD"],
              fmts, TOTAL_FILL, bold=True)
    return r


def write_companies(ws, top, last, held):
    ws.cell(row=top - 1, column=1, value="По компаниям").font = Font(name=FONT, bold=True, size=12)
    headers = ["Компания", "{}: побед".format(BEFORE), "{}: сумма, сум".format(BEFORE),
               "{}: побед".format(AFTER), "{}: сумма, сум".format(AFTER)]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=top, column=c, value=h)
    style_header(ws, top, 5)
    ws.row_dimensions[top].height = 32
    fmts = [None, "0", MONEY, "0", MONEY]

    def cells(who):
        out = []
        for period in (BEFORE, AFTER):
            crit = '{},{},{},"{}"{}'.format(rng("Наша компания", last), who, rng("Период", last), period, held)
            out += ["=COUNTIFS({})".format(crit),
                    '=SUMIFS({},{},{},"Сум")'.format(rng("Сумма", last), crit, rng("Валюта", last))]
        return out

    r = top
    for label, _, _ in OUR_COMPANIES:
        r += 1
        write_row(ws, r, [label] + cells("$A{}".format(r)), fmts, OUR_FILL)
    r += 1
    write_row(ws, r, ["Наши вместе"] + ["=SUM({0}{1}:{0}{2})".format(c, top + 1, r - 1) for c in "BCDE"],
              fmts, OUR_FILL, bold=True)
    r += 1
    write_row(ws, r, ["Другие страховщики"] + cells('"{}"'.format(NOT_OURS)), fmts)
    r += 1
    write_row(ws, r, ["Всего тендеров"] + ["={0}{1}+{0}{2}".format(c, r - 2, r - 1) for c in "BCDE"],
              fmts, TOTAL_FILL, bold=True)
    return r


def write_summary(ws, last, rows):
    ws.title = "Итоги"
    ws.column_dimensions["A"].width = 26
    for col in "BCDE":
        ws.column_dimensions[col].width = 22
    ws["A1"] = "Тендеры по страхованию 2026: до сентября (янв–авг) и с сентября (по {})".format(
        datetime.now().strftime("%d.%m.%Y"))
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    held = ',{},"да"'.format(rng("Состоялся", last))
    end = write_months(ws, last, held)
    end = write_companies(ws, end + 4, last, held)
    foreign = sum(1 for _, d, _ in rows if not d["сорвана"] and d["валюта"] not in u.UZS_NAMES)
    notes = [
        "Считаются состоявшиеся тендеры; сорванные (кто-то отказался) — в списке, выделены оранжевым.",
        "Суммы — в сумах; тендеров в валюте за год: {} (в числе побед учтены, в суммах — нет).".format(foreign),
        "В июне Apex выиграл Uzbekistan Airways на 269 млрд сум — это большая часть суммы до сентября.",
        "Наши победы — лист «Наши победы», все тендеры с победителями — лист «{}».".format(LIST_SHEET),
    ]
    for i, text in enumerate(notes, start=end + 2):
        ws.cell(row=i, column=1, value=text).font = GREY


def main():
    rows = load()
    wb = Workbook()
    summary = wb.active
    last = write_list(wb.create_sheet(LIST_SHEET), rows)
    write_list(wb.create_sheet("Наши победы", 1), rows, only_ours=True)
    write_summary(summary, last, rows)
    wb.save(OUT_FILE)
    print("Тендеров за год: {}. Файл: {}".format(len(rows), OUT_FILE))


if __name__ == "__main__":
    main()
