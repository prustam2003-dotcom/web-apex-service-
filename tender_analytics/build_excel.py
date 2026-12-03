#!/usr/bin/env python3
"""Собирает Excel-отчёт по тендерам страхования из данных, скачанных uzex_insurance.py.

Запуск:  python build_excel.py   (нужен openpyxl; данные — output/raw_*.json)
"""
import json
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import uzex_insurance as u

OUT_FILE = u.OUT_DIR / "Страхование_тендеры_UzEx_авг-дек_2026.xlsx"
END_DATE = datetime(2026, 12, 31, 23, 59, 59)
MONTHS_RU = {8: "Август", 9: "Сентябрь", 10: "Октябрь", 11: "Ноябрь", 12: "Декабрь"}

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
REJECT_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = "#,##0;-#,##0;-"
PCT = "0.0%;-0.0%;-"

DEALS_SHEET = "Все тендеры"
DEAL_COLUMNS = [
    ("№", 5), ("Дата сделки", 12), ("Предмет закупки", 55), ("Победитель (страховщик)", 32),
    ("ИНН победителя", 13), ("Цена сделки", 17), ("Стартовая цена", 17), ("Снижение цены", 11),
    ("Экономия", 17), ("Участников", 11), ("Заказчик", 32), ("ИНН заказчика", 13),
    ("Вид страхования", 24), ("Месяц", 14), ("№ лота", 17), ("Тип заказчика", 20), ("Валюта", 9),
    ("Статус сделки", 30), ("Сорвана", 9), ("Ссылка на лот", 12),
]
COL = {name: get_column_letter(i + 1) for i, (name, _) in enumerate(DEAL_COLUMNS)}


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = BORDER


def body_cell(cell, fmt=None, wrap=False):
    cell.font = Font(name=FONT, size=10)
    cell.border = BORDER
    cell.alignment = Alignment(wrap_text=wrap, vertical="top")
    if fmt:
        cell.number_format = fmt


def load_deals():
    raw = u.unique_by(json.loads((u.OUT_DIR / "raw_deals.json").read_text(encoding="utf-8")), "deal_id")
    rows = []
    for r in raw:
        dt = u.row_date(r, u.DEAL_DATE_KEYS)
        if dt and u.START_DATE <= dt <= END_DATE and u.is_insurance_deal(r):
            rows.append((dt, u.normalize_deal(r)))
    return sorted(rows, key=lambda x: x[0])


def load_lots():
    raw = json.loads((u.OUT_DIR / "raw_open_lots.json").read_text(encoding="utf-8"))
    return sorted((u.normalize_lot(r) for r in raw if u.is_insurance(r)), key=lambda d: d["приём до"])


def write_deals_sheet(ws, deals):
    ws.title = DEALS_SHEET
    for i, (name, width) in enumerate(DEAL_COLUMNS, start=1):
        ws.cell(row=1, column=i, value=name)
        ws.column_dimensions[get_column_letter(i)].width = width
    style_header(ws, 1, len(DEAL_COLUMNS))
    ws.row_dimensions[1].height = 32

    for idx, (dt, d) in enumerate(deals, start=1):
        r = idx + 1
        n, o = COL["Стартовая цена"], COL["Цена сделки"]
        values = {
            "№": idx, "Дата сделки": dt.date(), "Предмет закупки": d["предмет"],
            "Победитель (страховщик)": d["победитель"], "ИНН победителя": str(d["ИНН победителя"]),
            "Цена сделки": d["цена сделки"], "Стартовая цена": d["стартовая цена"],
            "Снижение цены": '=IF({n}{r}>0,({n}{r}-{o}{r})/{n}{r},"")'.format(n=n, o=o, r=r),
            "Экономия": "={n}{r}-{o}{r}".format(n=n, o=o, r=r),
            "Участников": d["участников"], "Заказчик": d["заказчик"],
            "ИНН заказчика": str(d["ИНН заказчика"]), "Вид страхования": d["вид страхования"],
            "Месяц": "{} {}".format(MONTHS_RU[dt.month], dt.year), "№ лота": str(d["лот"]),
            "Тип заказчика": d["тип заказчика"], "Валюта": d["валюта"], "Статус сделки": d["статус"],
            "Сорвана": "да" if d["сорвана"] else "нет",
            "Ссылка на лот": "открыть" if d["ссылка"] else "",
        }
        formats = {"Дата сделки": "DD.MM.YYYY", "Участников": "0", "Стартовая цена": MONEY,
                   "Цена сделки": MONEY, "Снижение цены": PCT, "Экономия": MONEY}
        wrap = ("Предмет закупки", "Победитель (страховщик)", "Заказчик", "Статус сделки")
        for c, (name, _) in enumerate(DEAL_COLUMNS, start=1):
            cell = ws.cell(row=r, column=c, value=values[name])
            body_cell(cell, formats.get(name), wrap=name in wrap)
            if d["сорвана"]:
                cell.fill = REJECT_FILL
            if name == "Победитель (страховщик)":
                cell.font = Font(name=FONT, size=10, bold=True)
        if d["ссылка"]:
            link = ws.cell(row=r, column=len(DEAL_COLUMNS))
            link.hyperlink = d["ссылка"]
            link.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = "A1:{}{}".format(get_column_letter(len(DEAL_COLUMNS)), len(deals) + 1)
    return len(deals) + 1


def rng(col, last):
    return "'{0}'!${1}$2:${1}${2}".format(DEALS_SHEET, COL[col], last)


def write_group_table(ws, start_row, title, key_col, keys, last, total_cell):
    """Таблица «ключ → число сделок, сумма, доля, ср. снижение» на формулах."""
    ws.cell(row=start_row, column=1, value=title).font = Font(name=FONT, bold=True, size=12)
    headers = [key_col, "Сделок", "Сорвано", "Сумма сделок, сум", "Доля по сумме",
               "Ср. снижение цены", "Ср. участников"]
    hr = start_row + 1
    for c, h in enumerate(headers, start=1):
        ws.cell(row=hr, column=c, value=h)
    style_header(ws, hr, len(headers))
    key_rng, ok = rng(key_col, last), '{},"нет",{},"Сум"'.format(rng("Сорвана", last), rng("Валюта", last))
    row = hr
    for key in keys:
        row += 1
        a = "$A{}".format(row)
        cells = [
            key,
            "=COUNTIF({},{})".format(key_rng, a),
            '=COUNTIFS({},{},{},"да")'.format(key_rng, a, rng("Сорвана", last)),
            "=SUMIFS({},{},{},{})".format(rng("Цена сделки", last), key_rng, a, ok),
            "=IF({t}>0,D{r}/{t},0)".format(t=total_cell, r=row),
            '=IFERROR(AVERAGEIFS({},{},{},{}),"")'.format(rng("Снижение цены", last), key_rng, a, ok),
            '=IFERROR(AVERAGEIFS({},{},{}),"")'.format(rng("Участников", last), key_rng, a),
        ]
        fmts = [None, "0", "0", MONEY, PCT, PCT, "0.0"]
        for c, (v, f) in enumerate(zip(cells, fmts), start=1):
            body_cell(ws.cell(row=row, column=c, value=v), f, wrap=c == 1)
    row += 1
    totals = ["Итого", "=SUM(B{0}:B{1})", "=SUM(C{0}:C{1})", "=SUM(D{0}:D{1})", "=SUM(E{0}:E{1})", "", ""]
    fmts = [None, "0", "0", MONEY, PCT, None, None]
    for c, (v, f) in enumerate(zip(totals, fmts), start=1):
        cell = ws.cell(row=row, column=c, value=v.format(hr + 1, row - 1) if v.startswith("=") else v)
        body_cell(cell, f)
        cell.font = Font(name=FONT, bold=True, size=10)
        cell.fill = TOTAL_FILL
    return row + 2


def write_summary_sheet(ws, deals, last):
    ws.column_dimensions["A"].width = 52
    for col, w in zip("BCDEFG", (14, 11, 20, 13, 15, 13)):
        ws.column_dimensions[col].width = w
    ws["A1"] = "Тендеры по страхованию на etender.uzex.uz"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ws["A2"] = "Период: 01.08.2026 — 31.12.2026 (данные по {}). Денежные итоги — только состоявшиеся сделки в сумах.".format(
        datetime.now().strftime("%d.%m.%Y"))
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")

    not_rej = '{},"нет"'.format(rng("Сорвана", last))
    ok = '{},{},"Сум"'.format(not_rej, rng("Валюта", last))
    metrics = [
        ("Сделок по страхованию (всего)", "=COUNTA({})".format(rng("№ лота", last)), "0"),
        ("  из них сорвано (отказ заказчика или поставщика)", '=COUNTIF({},"да")'.format(rng("Сорвана", last)), "0"),
        ("  в иностранной валюте (не входят в суммы)", '=COUNTIF({},"<>Сум")'.format(rng("Валюта", last)), "0"),
        ("Сумма стартовых цен, сум", "=SUMIFS({},{})".format(rng("Стартовая цена", last), ok), MONEY),
        ("Сумма сделок, сум", "=SUMIFS({},{})".format(rng("Цена сделки", last), ok), MONEY),
        ("Экономия заказчиков, сум", "=B7-B8", MONEY),
        ("Экономия к стартовой цене", "=IF(B7>0,B9/B7,0)", PCT),
        ("Среднее снижение цены по сделке", "=AVERAGEIFS({},{})".format(rng("Снижение цены", last), ok), PCT),
        ("Среднее число участников", "=AVERAGE({})".format(rng("Участников", last)), "0.0"),
        ("Сделок с одним участником", "=COUNTIF({},1)".format(rng("Участников", last)), "0"),
    ]
    for i, (label, formula, fmt) in enumerate(metrics, start=4):
        body_cell(ws.cell(row=i, column=1, value=label))
        body_cell(ws.cell(row=i, column=2, value=formula), fmt)
        ws.cell(row=i, column=2).font = Font(name=FONT, bold=True, size=10)
    total_cell = "$B$8"

    def keys_by_value(field):
        totals = {}
        for _, d in deals:
            amount = d["цена сделки"] if not d["сорвана"] and d["валюта"] in u.UZS_NAMES else 0
            totals[d[field]] = totals.get(d[field], 0) + (amount or 0)
        return sorted(totals, key=lambda k: totals[k], reverse=True)

    months = ["{} 2026".format(MONTHS_RU[m]) for m in (8, 9, 10, 11, 12)]
    row = 16
    row = write_group_table(ws, row, "По месяцам", "Месяц", months, last, total_cell)
    row = write_group_table(ws, row, "По видам страхования", "Вид страхования",
                            keys_by_value("вид страхования"), last, total_cell)
    row = write_group_table(ws, row, "Страховщики-победители", "Победитель (страховщик)",
                            keys_by_value("победитель"), last, total_cell)
    write_group_table(ws, row, "Заказчики", "Заказчик", keys_by_value("заказчик"), last, total_cell)


def write_lots_sheet(ws, lots):
    cols = [("Объявлен", 12), ("Приём заявок до", 17), ("№ лота", 17), ("Предмет закупки", 70),
            ("Заказчик", 36), ("ИНН заказчика", 13), ("Регион", 18), ("Стартовая цена", 17),
            ("Валюта", 8), ("Способ", 24), ("Ссылка", 10)]
    for i, (name, width) in enumerate(cols, start=1):
        ws.cell(row=1, column=i, value=name)
        ws.column_dimensions[get_column_letter(i)].width = width
    style_header(ws, 1, len(cols))
    for r, d in enumerate(lots, start=2):
        start = datetime.strptime(d["объявлен"], "%Y-%m-%d") if d["объявлен"] else None
        end = datetime.strptime(d["приём до"], "%Y-%m-%d %H:%M") if d["приём до"] else None
        vals = [start, end, str(d["лот"]), d["предмет"], d["заказчик"], str(d["ИНН заказчика"]),
                d["регион"], d["стартовая цена"], d["валюта"], d["тип"], "открыть"]
        fmts = {1: "DD.MM.YYYY", 2: "DD.MM.YYYY HH:MM", 8: MONEY}
        for c, v in enumerate(vals, start=1):
            body_cell(ws.cell(row=r, column=c, value=v), fmts.get(c), wrap=c in (4, 5))
        link = ws.cell(row=r, column=len(vals))
        link.hyperlink = d["ссылка"]
        link.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    last = len(lots) + 1
    ws.cell(row=last + 1, column=7, value="Итого").font = Font(name=FONT, bold=True)
    total = ws.cell(row=last + 1, column=8, value="=SUM(H2:H{})".format(last))
    body_cell(total, MONEY)
    total.font = Font(name=FONT, bold=True, size=10)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:K{}".format(last)


def write_notes_sheet(ws):
    ws.column_dimensions["A"].width = 120
    notes = [
        "Источник и методика",
        "Источник: открытый API площадки etender.uzex.uz (DealsList — сделки, TradeList — открытые лоты), без авторизации.",
        "Данные выгружены {}. Период: сделки с датой сделки (deal_date) с 01.08.2026 по 31.12.2026.".format(
            datetime.now().strftime("%d.%m.%Y")),
        "«Дата сделки» — дата подведения итогов отбора/тендера на площадке (не дата подписания договора).",
        "Отбор: в названии закупки есть «страхование» (рус./узб. кириллица и латиница/англ., ОСАГО, ОСГО, КАСКО),",
        "   либо победитель — страховая компания (API обрезает длинные названия), кроме услуг оценки.",
        "Исключены закупки, где страховая компания сама что-то покупает (серверы, подарки, аудит, полиграфия).",
        "Сорванные сделки (отказ заказчика или поставщика) выделены цветом и не входят в денежные итоги.",
        "Сделки в иностранной валюте показаны в списке, но не суммируются с суммами в сумах.",
        "«Вид страхования» определён по ключевым словам в названии — возможны отдельные неточности.",
        "Лист «Все тендеры» — все сделки с победителями; «Итоги» — сводные таблицы.",
        "Лист «Открытые лоты» — тендеры, по которым приём заявок ещё идёт на дату выгрузки.",
    ]
    for i, text in enumerate(notes, start=1):
        cell = ws.cell(row=i, column=1, value=text)
        cell.font = Font(name=FONT, bold=i == 1, size=12 if i == 1 else 10)


def main():
    deals = load_deals()
    lots = load_lots()
    wb = Workbook()
    last = write_deals_sheet(wb.active, deals)
    write_summary_sheet(wb.create_sheet("Итоги"), deals, last)
    write_lots_sheet(wb.create_sheet("Открытые лоты"), lots)
    write_notes_sheet(wb.create_sheet("Пояснения"))
    wb.save(OUT_FILE)
    print("Сделок: {}, открытых лотов: {}. Файл: {}".format(len(deals), len(lots), OUT_FILE))


if __name__ == "__main__":
    main()
