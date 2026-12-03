#!/usr/bin/env python3
"""Тендеры по страхованию с 1 сентября 2026: сколько было и сколько выиграли наши компании.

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

START = datetime(2026, 9, 1)
MONTHS = [(9, "Сентябрь"), (10, "Октябрь"), (11, "Ноябрь"), (12, "Декабрь")]
OUT_FILE = u.OUT_DIR / "Тендеры_страхование_сентябрь-декабрь_2026.xlsx"
LIST_SHEET = "Все тендеры с сентября"
COLUMNS = [("№", 5), ("Дата", 12), ("Месяц", 11), ("Победитель", 34), ("Наша компания", 15),
           ("Заказчик", 32), ("Что страховали", 55), ("Сумма", 17), ("Валюта", 8),
           ("Состоялся", 11), ("Ссылка", 10)]
COL = {name: get_column_letter(i + 1) for i, (name, _) in enumerate(COLUMNS)}


def load():
    raw = u.unique_by(json.loads((u.OUT_DIR / "raw_deals.json").read_text(encoding="utf-8")), "deal_id")
    rows = []
    for r in raw:
        dt = u.row_date(r, u.DEAL_DATE_KEYS)
        if dt and dt >= START and u.is_insurance_deal(r):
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
        values = [r - 1, dt.date(), dict(MONTHS)[dt.month], clean_name(d["победитель"]), ours,
                  d["заказчик"], d["предмет"], d["цена сделки"], d["валюта"],
                  "нет (отказ)" if d["сорвана"] else "да", "открыть"]
        fill = OUR_FILL if ours != NOT_OURS else (REJECT_FILL if d["сорвана"] else None)
        fmts = [None, "DD.MM.YYYY", None, None, None, None, None, MONEY, None, None, None]
        for c, (v, f) in enumerate(zip(values, fmts), start=1):
            cell = ws.cell(row=r, column=c, value=v)
            body_cell(cell, f, wrap=c in (4, 6, 7))
            if fill:
                cell.fill = fill
        link = ws.cell(row=r, column=len(COLUMNS))
        link.hyperlink = d["ссылка"]
        link.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = "A1:{}{}".format(get_column_letter(len(COLUMNS)), r)
    return r


def write_summary(ws, last):
    ws.title = "Итоги"
    ws.column_dimensions["A"].width = 26
    for col in "BCDE":
        ws.column_dimensions[col].width = 22
    ws["A1"] = "Тендеры по страхованию с 1 сентября по {}".format(datetime.now().strftime("%d.%m.%Y"))
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    held = ',{},"да"'.format(rng("Состоялся", last))

    # По месяцам
    ws["A3"] = "По месяцам"
    ws["A3"].font = Font(name=FONT, bold=True, size=12)
    for c, h in enumerate(["Месяц", "Тендеров состоялось", "Выиграли наши", "Выиграли другие"], start=1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, 4)
    r = 4
    for _, month in MONTHS:
        r += 1
        crit = '{},$A{}{}'.format(rng("Месяц", last), r, held)
        write_row(ws, r, [month, "=COUNTIFS({})".format(crit),
                          '=COUNTIFS({},{},"<>{}")'.format(crit, rng("Наша компания", last), NOT_OURS),
                          "=B{0}-C{0}".format(r)], [None, "0", "0", "0"])
    write_row(ws, r + 1, ["Итого"] + ["=SUM({0}5:{0}{1})".format(c, r) for c in "BCD"],
              [None, "0", "0", "0"], TOTAL_FILL, bold=True)
    month_total = r + 1

    # По компаниям
    top = month_total + 3
    ws.cell(row=top - 1, column=1, value="По компаниям").font = Font(name=FONT, bold=True, size=12)
    for c, h in enumerate(["Компания", "Выиграно тендеров", "Сумма, сум", "Сумма, евро/доллары"], start=1):
        ws.cell(row=top, column=c, value=h)
    style_header(ws, top, 4)
    r = top
    for label, _, _ in OUR_COMPANIES:
        r += 1
        crit = '{},$A{}{}'.format(rng("Наша компания", last), r, held)
        write_row(ws, r, [label, "=COUNTIFS({})".format(crit),
                          '=SUMIFS({},{},{},"Сум")'.format(rng("Сумма", last), crit, rng("Валюта", last)),
                          '=SUMIFS({},{},{},"<>Сум")'.format(rng("Сумма", last), crit, rng("Валюта", last))],
                  [None, "0", MONEY, MONEY], OUR_FILL)
    write_row(ws, r + 1, ["Наши вместе"] + ["=SUM({0}{1}:{0}{2})".format(c, top + 1, r) for c in "BCD"],
              [None, "0", MONEY, MONEY], OUR_FILL, bold=True)
    others = '{},"{}"{}'.format(rng("Наша компания", last), NOT_OURS, held)
    write_row(ws, r + 2, ["Другие страховщики", "=COUNTIFS({})".format(others),
                          '=SUMIFS({},{},{},"Сум")'.format(rng("Сумма", last), others, rng("Валюта", last)),
                          '=SUMIFS({},{},{},"<>Сум")'.format(rng("Сумма", last), others, rng("Валюта", last))],
              [None, "0", MONEY, MONEY])
    write_row(ws, r + 3, ["Всего тендеров"] + ["={0}{1}+{0}{2}".format(c, r + 1, r + 2) for c in "BCD"],
              [None, "0", MONEY, MONEY], TOTAL_FILL, bold=True)

    notes = [
        "Считаются состоявшиеся тендеры; сорванные (победитель или заказчик отказался) — в списке, выделены оранжевым.",
        "Наши победы — лист «Наши победы», все тендеры с победителями — лист «Все тендеры с сентября».",
    ]
    for i, text in enumerate(notes, start=r + 5):
        ws.cell(row=i, column=1, value=text).font = Font(name=FONT, italic=True, size=10, color="595959")


def main():
    rows = load()
    wb = Workbook()
    summary = wb.active
    last = write_list(wb.create_sheet(LIST_SHEET), rows)
    write_list(wb.create_sheet("Наши победы", 1), rows, only_ours=True)
    write_summary(summary, last)
    wb.save(OUT_FILE)
    ours = sum(1 for _, d, o in rows if o != NOT_OURS and not d["сорвана"])
    print("Тендеров: {}, наших побед: {}. Файл: {}".format(len(rows), ours, OUT_FILE))


if __name__ == "__main__":
    main()
