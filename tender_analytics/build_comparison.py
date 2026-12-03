#!/usr/bin/env python3
"""Сравнение побед в тендерах по страхованию: до августа 2026 и с августа 2026.

Показывает рейтинг страховщиков в обоих периодах, доли курируемых компаний
(Apex Insurance, Kafolat, Asia Insurance) и сколько тендеров с августа ушло другим.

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
from build_excel import FONT, MONEY, PCT, REJECT_FILL, body_cell, style_header

# Курируемые компании: ИНН (если известен) или шаблон названия.
OUR_COMPANIES = [
    ("Apex Insurance", "305684696", None),
    ("Kafolat", "202288236", None),
    ("Asia Insurance", "205613819", re.compile(r"(?<![a-z])asia[\s-]*insurance", re.IGNORECASE)),
]
NOT_OURS = "—"
# Разовые сделки больше этой суммы искажают сравнение долей (Uzbekistan Airways — 269 млрд).
MEGA_DEAL_UZS = 100_000_000_000
BEFORE_START = datetime(2026, 1, 1)
SPLIT = datetime(2026, 8, 1)
BEFORE, AFTER = "До августа", "С августа"
OUT_FILE = u.OUT_DIR / "Сравнение_Апекс_до_и_после_августа_2026.xlsx"

OUR_FILL = PatternFill("solid", fgColor="FFF2CC")
INPUT_FONT = Font(name=FONT, size=10, color="0000FF", bold=True)
SHEET = "Все сделки"

COLUMNS = [
    ("№", 5), ("Дата сделки", 12), ("Период", 13), ("Страховщик-победитель", 34),
    ("ИНН страховщика", 13), ("Наша компания", 15), ("Предмет закупки", 55), ("Вид страхования", 24),
    ("Заказчик", 32), ("Стартовая цена", 17), ("Цена сделки", 17), ("Снижение цены", 11),
    ("Участников", 11), ("Валюта", 9), ("Сорвана", 9), ("Сверхкрупная", 12), ("Статус сделки", 28),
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
            "Сверхкрупная": "да" if (d["цена сделки"] or 0) >= MEGA_DEAL_UZS else "нет",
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


def write_company_table(ws, hr, title, last, mega_filter, market_rows):
    """Таблица по нашим компаниям. market_rows = (строка числа тендеров, строка суммы)."""
    count_row, sum_row = market_rows
    ws.cell(row=hr - 1, column=1, value=title).font = Font(name=FONT, bold=True, size=12)
    headers = ["Компания",
               "До авг.: побед", "До авг.: доля по числу", "До авг.: сумма, сум", "До авг.: доля по сумме",
               "До авг.: побед в мес.",
               "С авг.: побед", "С авг.: доля по числу", "С авг.: сумма, сум", "С авг.: доля по сумме",
               "С авг.: побед в мес.",
               "Изменение доли по сумме", "Выиграли бы с авг. при прежней доле, сум", "Недополучено с авг., сум"]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=hr, column=c, value=h)
    style_header(ws, hr, len(headers))
    ws.row_dimensions[hr].height = 58
    labels = [label for label, _, _ in OUR_COMPANIES]
    for r, label in enumerate(labels + ["Итого три компании"], start=hr + 1):
        who = '"<>{}"'.format(NOT_OURS) if label not in labels else "$A{}".format(r)
        crit = ',{},{}{}'.format(rng("Наша компания", last), who, mega_filter)
        values = [
            label,
            "=" + wins(last, "$B$4", crit), "=IF($B${0}>0,B{1}/$B${0},0)".format(count_row, r),
            "=" + amount(last, "$B$4", crit), "=IF($B${0}>0,D{1}/$B${0},0)".format(sum_row, r),
            "=IF($B$5>0,B{0}/$B$5,0)".format(r),
            "=" + wins(last, "$C$4", crit), "=IF($C${0}>0,G{1}/$C${0},0)".format(count_row, r),
            "=" + amount(last, "$C$4", crit), "=IF($C${0}>0,I{1}/$C${0},0)".format(sum_row, r),
            "=IF($C$5>0,G{0}/$C$5,0)".format(r),
            "=J{0}-E{0}".format(r), "=E{0}*$C${1}".format(r, sum_row), "=M{0}-I{0}".format(r),
        ]
        fmts = [None, "0", PCT, MONEY, PCT, "0.0", "0", PCT, MONEY, PCT, "0.0",
                '+0.0%;-0.0%;0.0%', MONEY, MONEY]
        for c, (v, f) in enumerate(zip(values, fmts), start=1):
            cell = ws.cell(row=r, column=c, value=v)
            body_cell(cell, f)
            cell.fill = OUR_FILL
            if label not in labels:
                cell.font = Font(name=FONT, bold=True, size=10)
    return hr + len(labels) + 1


def write_summary(ws, last, months_before, months_after):
    ws.title = "Сравнение"
    ws.column_dimensions["A"].width = 40
    for c in range(2, 15):
        ws.column_dimensions[get_column_letter(c)].width = 15
    ws["A1"] = "Тендеры по страхованию на etender.uzex.uz: наши компании до и после августа 2026"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ws["A2"] = ("До августа — {} по 31.07.2026; с августа — 01.08.2026 по {}. "
                "Считаются состоявшиеся сделки, суммы — только в сумах.").format(
        BEFORE_START.strftime("%d.%m.%Y"), datetime.now().strftime("%d.%m.%Y"))
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")

    for c, h in enumerate(["Рынок страхования", BEFORE, AFTER], start=1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, 3)
    no_mega = ',{},"нет"'.format(rng("Сверхкрупная", last))
    market = [
        ("Месяцев в периоде", months_before, months_after, "0.0"),
        ("Тендеров состоялось", "=" + wins(last, "B$4"), "=" + wins(last, "C$4"), "0"),
        ("Сумма тендеров, сум", "=" + amount(last, "B$4"), "=" + amount(last, "C$4"), MONEY),
        ("Тендеров в месяц", "=IF(B5>0,B6/B5,0)", "=IF(C5>0,C6/C5,0)", "0.0"),
        ("Тендеров без сверхкрупных", "=" + wins(last, "B$4", no_mega), "=" + wins(last, "C$4", no_mega), "0"),
        ("Сумма без сверхкрупных, сум", "=" + amount(last, "B$4", no_mega), "=" + amount(last, "C$4", no_mega), MONEY),
    ]
    for i, (label, b, c, fmt) in enumerate(market, start=5):
        body_cell(ws.cell(row=i, column=1, value=label))
        for col, v in ((2, b), (3, c)):
            body_cell(ws.cell(row=i, column=col, value=v), fmt)
            if i == 5:
                ws.cell(row=i, column=col).font = INPUT_FONT
    ws.cell(row=5, column=4, value="← можно поправить").font = Font(name=FONT, size=9, italic=True, color="595959")
    ws.cell(row=10, column=4, value="сверхкрупная = сделка от {:,.0f} млрд сум".format(MEGA_DEAL_UZS / 1e9)).font = \
        Font(name=FONT, size=9, italic=True, color="595959")

    end = write_company_table(ws, 14, "Наши компании — все сделки", last, "", (6, 7))
    end = write_company_table(ws, end + 3,
                              "Наши компании — без сверхкрупных разовых сделок (честнее для сравнения долей)",
                              last, no_mega, (9, 10))

    nr = end + 2
    ws.cell(row=nr, column=1, value="Что ушло другим с августа").font = Font(name=FONT, bold=True, size=12)
    others = ',{},"{}"'.format(rng("Наша компания", last), NOT_OURS)
    lost = [
        ("Тендеров с августа выиграли другие страховщики", "=" + wins(last, "$C$4", others), "0"),
        ("На сумму, сум", "=" + amount(last, "$C$4", others), MONEY),
        ("Доля рынка с августа у других (по сумме)", "=IF($C$7>0,B{}/$C$7,0)".format(nr + 2), PCT),
    ]
    for i, (label, formula, fmt) in enumerate(lost, start=nr + 1):
        body_cell(ws.cell(row=i, column=1, value=label), wrap=True)
        cell = ws.cell(row=i, column=2, value=formula)
        body_cell(cell, fmt)
        cell.font = Font(name=FONT, bold=True, size=10)
    notes = [
        "«Выиграли бы при прежней доле» — упрощённая оценка: доля компании до августа × сумма рынка с августа.",
        "Площадка показывает только победителя: тендеры, где компания участвовала и проиграла, не видны.",
        "Список всех сделок — лист «Все сделки» (наши выделены жёлтым), места — «Рейтинг страховщиков».",
    ]
    for i, text in enumerate(notes, start=nr + 5):
        ws.cell(row=i, column=1, value=text).font = Font(name=FONT, italic=True, size=9, color="595959")


def write_ranking(ws, last, insurers):
    ws.title = "Рейтинг страховщиков"
    headers = ["Страховщик", "ИНН",
               "До августа: побед", "До августа: сумма, сум", "До августа: доля по сумме",
               "С августа: побед", "С августа: сумма, сум", "С августа: доля по сумме",
               "Изменение доли", "Место до августа", "Место с августа"]
    widths = [38, 12, 12, 18, 13, 12, 18, 13, 12, 10, 10]
    for c, (h, w) in enumerate(zip(headers, widths), start=1):
        ws.cell(row=1, column=c, value=h)
        ws.column_dimensions[get_column_letter(c)].width = w
    style_header(ws, 1, len(headers))
    ws.row_dimensions[1].height = 45
    first, last_row = 2, len(insurers) + 1
    for r, (inn, name) in enumerate(insurers, start=2):
        crit = ',{},$B{}'.format(rng("ИНН страховщика", last), r)
        values = [
            name, inn,
            '={}'.format(wins(last, '"{}"'.format(BEFORE), crit)),
            '={}'.format(amount(last, '"{}"'.format(BEFORE), crit)),
            "=IF(SUM($D${0}:$D${1})>0,D{2}/SUM($D${0}:$D${1}),0)".format(first, last_row, r),
            '={}'.format(wins(last, '"{}"'.format(AFTER), crit)),
            '={}'.format(amount(last, '"{}"'.format(AFTER), crit)),
            "=IF(SUM($G${0}:$G${1})>0,G{2}/SUM($G${0}:$G${1}),0)".format(first, last_row, r),
            "=H{0}-E{0}".format(r),
            '=IF(D{0}>0,RANK(D{0},$D${1}:$D${2}),"—")'.format(r, first, last_row),
            '=IF(G{0}>0,RANK(G{0},$G${1}:$G${2}),"—")'.format(r, first, last_row),
        ]
        fmts = [None, None, "0", MONEY, PCT, "0", MONEY, PCT, '+0.0%;-0.0%;0.0%', "0", "0"]
        for c, (v, f) in enumerate(zip(values, fmts), start=1):
            cell = ws.cell(row=r, column=c, value=v)
            body_cell(cell, f, wrap=c == 1)
            if our_company(inn, name) != NOT_OURS:
                cell.fill = OUR_FILL
                cell.font = Font(name=FONT, size=10, bold=True)
    total = last_row + 1
    for c, v in enumerate(["Итого", "", "=SUM(C{0}:C{1})", "=SUM(D{0}:D{1})", "=SUM(E{0}:E{1})",
                           "=SUM(F{0}:F{1})", "=SUM(G{0}:G{1})", "=SUM(H{0}:H{1})", "", "", ""], start=1):
        cell = ws.cell(row=total, column=c, value=v.format(first, last_row) if v.startswith("=") else v)
        body_cell(cell, {3: "0", 4: MONEY, 5: PCT, 6: "0", 7: MONEY, 8: PCT}.get(c))
        cell.font = Font(name=FONT, bold=True, size=10)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = "A1:K{}".format(last_row)


def main():
    rows, display = load_deals()
    if not rows or rows[0][0] >= SPLIT:
        raise SystemExit("Нет данных до августа. Сначала скачайте: python3 uzex_insurance.py 2026-01-01")

    totals = defaultdict(float)
    for _, d in rows:
        if not d["сорвана"] and d["валюта"] in u.UZS_NAMES:
            totals[d["ИНН победителя"] or d["победитель"]] += d["цена сделки"] or 0
    insurers = sorted(display.items(), key=lambda kv: totals.get(kv[0], 0), reverse=True)

    first_date, now = rows[0][0], datetime.now()
    months_before = round((SPLIT - BEFORE_START).days / 30.44, 1)
    months_after = round((now - SPLIT).days / 30.44, 1)

    wb = Workbook()
    summary = wb.active
    data_ws = wb.create_sheet(SHEET)
    last = write_data_sheet(data_ws, rows, display)
    write_summary(summary, last, months_before, months_after)
    write_ranking(wb.create_sheet("Рейтинг страховщиков", 1), last, insurers)
    wb.save(OUT_FILE)

    found = Counter(our_company(str(d["ИНН победителя"]), d["победитель"]) for _, d in rows)
    print("Сделок: {} (с {}), страховщиков: {}. Файл: {}".format(
        len(rows), first_date.date(), len(insurers), OUT_FILE))
    for label, _, _ in OUR_COMPANIES:
        names = {clean_name(d["победитель"]) + " / ИНН " + str(d["ИНН победителя"])
                 for _, d in rows if our_company(str(d["ИНН победителя"]), d["победитель"]) == label}
        print("  {}: {} сделок {}".format(label, found[label], sorted(names)))


if __name__ == "__main__":
    main()
