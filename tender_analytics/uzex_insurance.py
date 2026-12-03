#!/usr/bin/env python3
"""Аналитика тендеров по страхованию на etender.uzex.uz.

Берёт данные из открытого API площадки (без логина):
  - DealsList  — завершённые сделки (кто выиграл, по какой цене, сколько участников)
  - TradeList  — лоты, которые сейчас открыты

Фильтрует всё, что связано со страхованием, начиная с даты START_DATE,
и сохраняет CSV-таблицы и HTML-отчёт в папку output/.

Запуск:  python3 uzex_insurance.py            (с 1 августа 2026 по сегодня)
         python3 uzex_insurance.py --offline  (пересчёт по уже скачанным данным)
         python3 uzex_insurance.py 2026-09-01 (с другой даты)
Только стандартная библиотека Python 3.9+.
"""
import csv
import html
import json
import re
import statistics
import sys
import time
import urllib.error
import urllib.request
from collections import defaultdict
from datetime import datetime
from pathlib import Path

API = "https://apietender.uzex.uz/api/common"
LOT_URL = "https://etender.uzex.uz/lot/{}"
START_DATE = datetime(2026, 8, 1)
DEALS_PAGE = 1000
LOTS_PAGE = 50  # TradeList отдаёт ошибку на больших страницах
MAX_DEAL_PAGES = 60
PAUSE_SEC = 1.5
RETRIES = 4
OUT_DIR = Path(__file__).resolve().parent / "output"

HEADERS = {
    "Content-Type": "application/json",
    "Origin": "https://etender.uzex.uz",
    "Referer": "https://etender.uzex.uz/",
    "User-Agent": "Mozilla/5.0 (insurance-tender-analytics)",
}

# Страхование на русском, узбекском (кириллица и латиница) и английском.
INSURANCE_RE = re.compile(
    r"страх|суғурт|сугурт|sug[ʻ‘’'`ʼ]?urt|insur|осаго|осго|каско|kasko",
    re.IGNORECASE,
)
# Поля с названием компаний/мест не проверяем: иначе попадут закупки,
# где страховая компания сама что-то покупает.
NON_SUBJECT_KEYS = ("customer", "seller", "provider", "buyer", "winner",
                    "region", "district", "status", "currency", "type", "valuation", "file")
# Названия страховщиков и обороты, где «страхование» не предмет закупки
# (например, «оборудование для механизмов госмедстрахования»).
NAME_NOISE_RE = re.compile(
    r"[\w-]*\s*insurance"
    r"|(eksport-import\s+)?sug[ʻ‘’'`ʼ]?urta\s+kompaniya\w*|суғурта\s+компания\w*"
    r"|xalq\s+sug[ʻ‘’'`ʼ]?urta"
    r"|тиббий\s+суғурт\w*\s+механизм\w*|tibbiy\s+sug\S*\s+mexanizm\w*"
    r"|социальн\w*\s+страх\w*|ijtimoiy\s+sug\S*"  # строка сметы подряда
    r"|\(?\s*(yuk|груз\w*)\s+sug\S*\s+bilan\)?|[cс]о\s+страхов\w*\s+груз\w*",  # перевозка «со страховкой»
    re.IGNORECASE,
)
VALUATION_RE = re.compile(r"baholash|баҳолаш|бахолаш|оценк", re.IGNORECASE)
# Сделки с такими статусами сорвались — в денежные итоги их не включаем.
REJECTED_RE = re.compile(r"рад етилган|рад этилган|отклон", re.IGNORECASE)

# Вид страхования: первое совпадение сверху вниз.
INSURANCE_TYPES = [
    ("Перестрахование", r"қайта суғурт|qayta sug|перестрах"),
    ("Кредиты (невозврат)", r"кредит|kredit|qarz|қарз|факторинг|faktoring|финансов\w* потер|moliyaviy"),
    ("Ответственность руководства (D&O)", r"kengash|кенгаш|набсовет|наблюдательн|d&o|ijroiya|ижроия"),
    ("Опасные производственные объекты", r"[xх]avfli|хавфли|опасн|сув омбор|suv ombor"),
    ("Таможня (склады, платежи)", r"bojxona|божхона|тамож"),
    ("Медицинское (ДМС)", r"tibbiy|тиббий|медицин"),
    ("Автотранспорт (КАСКО/ОСАГО)", r"kasko|каско|осаго|avtotransp|автотрансп|техник|texnik"),
    ("Грузы", r"yuk|юк|груз"),
    ("Ответственность (прочая)", r"javobgarlig|жавобгарлиг|ответствен"),
    ("Имущество", r"mol-mulk|мол-мулк|имуществ|bino|бино|здани|кўчмас|ko.?chmas"),
    ("Банковские риски", r"bank faoliyat|банк фаолият"),
]
INSURANCE_TYPES = [(name, re.compile(pattern, re.IGNORECASE)) for name, pattern in INSURANCE_TYPES]


def insurance_type(subject):
    for name, pattern in INSURANCE_TYPES:
        if pattern.search(subject):
            return name
    return "Прочее"


# ---------- сеть ----------

def post(endpoint, body):
    url = "{}/{}".format(API, endpoint)
    data = json.dumps(body).encode("utf-8")
    last_err = None
    for attempt in range(RETRIES):
        req = urllib.request.Request(url, data=data, headers=HEADERS, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as err:
            last_err = err
            wait = PAUSE_SEC * (2 ** attempt)
            print("  ошибка запроса ({}), повтор через {:.0f} c".format(err, wait))
            time.sleep(wait)
    raise SystemExit(
        "Не удалось получить данные с {}: {}\n"
        "Проверьте, открывается ли https://etender.uzex.uz в браузере "
        "(возможно, нужен/мешает VPN).".format(url, last_err)
    )


def as_rows(payload):
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        for key in ("data", "items", "result", "rows"):
            if isinstance(payload.get(key), list):
                return payload[key]
    raise SystemExit("Неожиданный формат ответа API: {}".format(str(payload)[:300]))


# ---------- разбор полей ----------

def parse_date(value):
    if not value or not isinstance(value, str):
        return None
    text = value.strip()[:19]
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d",
                "%d.%m.%Y %H:%M:%S", "%d.%m.%Y %H:%M", "%d.%m.%Y"):
        try:
            return datetime.strptime(text[:len(datetime.now().strftime(fmt))], fmt)
        except ValueError:
            continue
    return None


def pick(row, candidates, must_contain=()):
    """Первое существующее поле из списка; иначе — первое, чьё имя содержит все слова."""
    for key in candidates:
        if row.get(key) not in (None, ""):
            return row[key]
    if must_contain:
        for key, val in row.items():
            if val not in (None, "") and all(w in key.lower() for w in must_contain):
                return val
    return None


def to_number(value):
    if value in (None, ""):
        return None
    try:
        return float(str(value).replace(" ", "").replace(",", "."))
    except ValueError:
        return None


def row_date(row, preferred):
    for key in preferred:
        dt = parse_date(row.get(key))
        if dt:
            return dt
    for key, val in row.items():
        if "date" in key.lower():
            dt = parse_date(val)
            if dt:
                return dt
    return None


def subject_text(row):
    parts = []
    for key, val in row.items():
        k = key.lower()
        if not isinstance(val, str) or "name" not in k and k not in ("subject", "description"):
            continue
        if any(bad in k for bad in NON_SUBJECT_KEYS):
            continue
        parts.append(val)
    return " | ".join(parts)


def is_insurer(name):
    return bool(name and INSURANCE_RE.search(name))


def is_insurance(row):
    if not INSURANCE_RE.search(NAME_NOISE_RE.sub(" ", subject_text(row))):
        return False
    # Страховщик-заказчик купил что-то у нестраховщика (серверы, аудит, подарки):
    # слово «страхование» есть только в названии компании, это не страховая закупка.
    customer = row.get("customer_name") or row.get("seller_name")
    provider = row.get("provider_name")
    if is_insurer(customer) and provider and not is_insurer(provider):
        return False
    return True


def is_insurance_deal(row):
    """Сделка по страхованию. API обрезает длинные названия, поэтому
    сделка, выигранная страховщиком, тоже считается (кроме услуг оценки)."""
    if is_insurance(row):
        return True
    subject = row.get("category_name") or row.get("name") or ""
    return is_insurer(row.get("provider_name")) and not VALUATION_RE.search(subject)


DEAL_DATE_KEYS = ("deal_date", "contract_date", "deal_time", "end_date", "start_date")
LOT_DATE_KEYS = ("start_date", "end_date")


def normalize_deal(row):
    start = to_number(pick(row, ("start_cost", "cost"), ("start", "cost")))
    final = to_number(pick(row, ("deal_cost", "contract_cost"), ("deal", "cost")))
    lot_id = pick(row, ("trade_id", "lot_id", "id"))
    dt = row_date(row, DEAL_DATE_KEYS)
    # В DealsList предмет закупки лежит в category_name.
    subject = (pick(row, ("name", "trade_name", "lot_name", "category_name"), ("name",)) or "").strip()
    status = row.get("deal_status_name") or ""
    return {
        "дата": dt.strftime("%Y-%m-%d") if dt else "",
        "месяц": dt.strftime("%Y-%m") if dt else "",
        "лот": pick(row, ("display_no", "lot_display_no"), ("display",)) or lot_id or "",
        "предмет": subject,
        "вид страхования": insurance_type(subject),
        "статус": status,
        "сорвана": "да" if REJECTED_RE.search(status) else "",
        "заказчик": (pick(row, ("customer_name", "seller_name"), ("customer", "name")) or "").strip(),
        "ИНН заказчика": pick(row, ("customer_inn", "customer_tin", "seller_tin")) or "",
        "тип заказчика": row.get("customer_type_name") or "",
        "победитель": (pick(row, ("provider_name", "winner_name"), ("provider", "name")) or "").strip(),
        "ИНН победителя": pick(row, ("provider_inn", "provider_tin", "winner_tin")) or "",
        "валюта": row.get("currency_name") or row.get("currency_codeabc") or "",
        "стартовая цена": start,
        "цена сделки": final,
        "снижение %": round((start - final) / start * 100, 2) if start and final else None,
        "участников": to_number(pick(row, ("participants_count",), ("participant",))),
        "ссылка": LOT_URL.format(lot_id) if lot_id else "",
    }


def normalize_lot(row):
    lot_id = row.get("id")
    start = parse_date(row.get("start_date"))
    end = parse_date(row.get("end_date"))
    return {
        "объявлен": start.strftime("%Y-%m-%d") if start else "",
        "приём до": end.strftime("%Y-%m-%d %H:%M") if end else "",
        "лот": row.get("display_no") or lot_id or "",
        "предмет": row.get("name") or "",
        "заказчик": row.get("seller_name") or "",
        "ИНН заказчика": row.get("seller_tin") or "",
        "регион": row.get("region_name") or "",
        "стартовая цена": to_number(row.get("cost")),
        "валюта": row.get("currency_codeabc") or "",
        "тип": {1: "Отбор лучших предложений", 2: "Тендер"}.get(row.get("type_id"), row.get("type_id")),
        "ссылка": LOT_URL.format(lot_id) if lot_id else "",
    }


# ---------- загрузка ----------

def fetch_deals(start_date):
    print("Загружаю завершённые сделки (DealsList)…")
    all_rows = []
    for page in range(MAX_DEAL_PAGES):
        lo = page * DEALS_PAGE + 1
        rows = as_rows(post("DealsList", {"From": lo, "To": lo + DEALS_PAGE - 1, "System_Id": 0}))
        if page == 0 and rows:
            print("  поля сделки:", ", ".join(sorted(rows[0].keys())))
        if not rows:
            break
        all_rows.extend(rows)
        dates = [d for d in (row_date(r, DEAL_DATE_KEYS) for r in rows) if d]
        oldest = min(dates) if dates else None
        print("  стр. {}: {} строк, самая ранняя дата {}".format(
            page + 1, len(rows), oldest.date() if oldest else "?"))
        if oldest and oldest < start_date:
            break
        time.sleep(PAUSE_SEC)
    else:
        print("  ВНИМАНИЕ: достигнут лимит страниц, часть старых сделок могла не попасть.")
    return all_rows


def fetch_open_lots():
    print("Загружаю открытые лоты (TradeList)…")
    all_rows = []
    lo = 1
    while True:
        rows = as_rows(post("TradeList", {"From": lo, "To": lo + LOTS_PAGE - 1, "System_Id": 0}))
        if not rows:
            break
        all_rows.extend(rows)
        total = rows[0].get("total_count") or 0
        if len(rows) < LOTS_PAGE or (total and len(all_rows) >= total):
            break
        lo += LOTS_PAGE
        time.sleep(PAUSE_SEC)
    print("  открытых лотов всего:", len(all_rows))
    return all_rows


# ---------- аналитика ----------

def fmt_money(value):
    return "{:,.0f}".format(value).replace(",", " ") if value else "—"


UZS_NAMES = ("Сум", "UZS", "")


def counted(deals):
    """Сделки для денежных итогов: состоявшиеся и в сумах."""
    return [d for d in deals if not d["сорвана"] and d["валюта"] in UZS_NAMES]


def group_stats(deals, key):
    groups = defaultdict(list)
    for d in deals:
        groups[d[key] or "(не указано)"].append(d)
    total_value = sum(d["цена сделки"] or 0 for d in counted(deals)) or 1
    result = []
    for name, items in groups.items():
        ok = counted(items)
        value = sum(d["цена сделки"] or 0 for d in ok)
        parts = [d["участников"] for d in items if d["участников"]]
        drops = [d["снижение %"] for d in ok if d["снижение %"] is not None]
        result.append({
            key: name,
            "сделок": len(items),
            "из них сорвано": len([d for d in items if d["сорвана"]]),
            "сумма сделок": value,
            "доля по сумме %": round(value / total_value * 100, 1),
            "ср. снижение %": round(statistics.mean(drops), 1) if drops else None,
            "ср. участников": round(statistics.mean(parts), 1) if parts else None,
        })
    return sorted(result, key=lambda r: (r["сумма сделок"], r["сделок"]), reverse=True)


def summary(deals):
    ok = counted(deals)
    foreign = [d for d in deals if d["валюта"] not in UZS_NAMES]
    parts = [d["участников"] for d in deals if d["участников"]]
    drops = [d["снижение %"] for d in ok if d["снижение %"] is not None]
    start = sum(d["стартовая цена"] or 0 for d in ok)
    final = sum(d["цена сделки"] or 0 for d in ok)
    return [
        ("Сделок по страхованию (всего)", len(deals)),
        ("  из них сорвано (отказ заказчика/поставщика)", len([d for d in deals if d["сорвана"]])),
        ("  в иностранной валюте (не входят в суммы)", len(foreign)),
        ("Сумма стартовых цен, сум", fmt_money(start)),
        ("Сумма сделок, сум", fmt_money(final)),
        ("Экономия заказчиков, сум", fmt_money(start - final)),
        ("Среднее снижение цены, %", round(statistics.mean(drops), 1) if drops else "—"),
        ("Медиана снижения цены, %", round(statistics.median(drops), 1) if drops else "—"),
        ("Среднее число участников", round(statistics.mean(parts), 1) if parts else "—"),
        ("Сделок с 1 участником", sum(1 for p in parts if p == 1)),
        ("Уникальных заказчиков", len({d["ИНН заказчика"] or d["заказчик"] for d in deals})),
        ("Уникальных победителей (страховщиков)", len({d["ИНН победителя"] or d["победитель"] for d in deals})),
    ]


# ---------- вывод ----------

def write_csv(path, rows):
    if not rows:
        path.write_text("нет данных\n", encoding="utf-8-sig")
        return
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(rows[0].keys()), delimiter=";")
        writer.writeheader()
        writer.writerows(rows)


def html_table(rows, money_cols=("сумма сделок", "стартовая цена", "цена сделки")):
    if not rows:
        return "<p>Нет данных.</p>"
    cols = list(rows[0].keys())
    head = "".join("<th>{}</th>".format(html.escape(c)) for c in cols)
    body = []
    for r in rows:
        cells = []
        for c in cols:
            v = r[c]
            if c == "ссылка" and v:
                cells.append('<td><a href="{0}" target="_blank">открыть</a></td>'.format(html.escape(v)))
                continue
            text = fmt_money(v) if c in money_cols else ("—" if v is None else v)
            cells.append("<td>{}</td>".format(html.escape(str(text))))
        body.append("<tr>{}</tr>".format("".join(cells)))
    return "<table><thead><tr>{}</tr></thead><tbody>{}</tbody></table>".format(head, "".join(body))


def write_html(path, start_date, deals, lots):
    css = """body{font-family:-apple-system,Segoe UI,Arial,sans-serif;margin:24px;color:#1d1d1f;background:#fff}
h1{font-size:24px}h2{font-size:18px;margin-top:32px}
table{border-collapse:collapse;font-size:13px;width:100%;margin-top:8px}
th,td{border:1px solid #ddd;padding:6px 8px;text-align:left;vertical-align:top}
th{background:#f3f4f6}tr:nth-child(even) td{background:#fafafa}.note{color:#666;font-size:13px}"""
    sections = [
        "<h1>Тендеры по страхованию — etender.uzex.uz</h1>",
        '<p class="note">Период: {} — {}. Источник: открытый API площадки. Сформировано {}.</p>'.format(
            start_date.strftime("%d.%m.%Y"), datetime.now().strftime("%d.%m.%Y"),
            datetime.now().strftime("%d.%m.%Y %H:%M")),
        "<h2>Итоги по сделкам</h2>",
        '<p class="note">Денежные показатели — только по состоявшимся сделкам в сумах.</p>',
        html_table([{"показатель": k, "значение": v} for k, v in summary(deals)]),
        "<h2>По видам страхования</h2>", html_table(group_stats(deals, "вид страхования")),
        "<h2>По месяцам</h2>", html_table(sorted(group_stats(deals, "месяц"), key=lambda r: r["месяц"])),
        "<h2>Победители (страховые компании)</h2>", html_table(group_stats(deals, "победитель")),
        "<h2>Заказчики</h2>", html_table(group_stats(deals, "заказчик")[:30]),
        "<h2>Открытые сейчас лоты по страхованию ({})</h2>".format(len(lots)), html_table(lots),
        "<h2>Все сделки по страхованию ({})</h2>".format(len(deals)),
        html_table(sorted(deals, key=lambda d: d["дата"], reverse=True)),
    ]
    path.write_text("<!doctype html><html lang='ru'><head><meta charset='utf-8'>"
                    "<title>Страхование — тендеры UzEx</title><style>{}</style></head><body>{}</body></html>"
                    .format(css, "".join(sections)), encoding="utf-8")


def load_or_fetch(offline, start_date):
    deals_path = OUT_DIR / "raw_deals.json"
    lots_path = OUT_DIR / "raw_open_lots.json"
    if offline:
        print("Режим --offline: беру ранее скачанные данные из", OUT_DIR)
        return (json.loads(deals_path.read_text(encoding="utf-8")),
                json.loads(lots_path.read_text(encoding="utf-8")))
    raw_deals = fetch_deals(start_date)
    raw_lots = fetch_open_lots()
    deals_path.write_text(json.dumps(raw_deals, ensure_ascii=False), encoding="utf-8")
    lots_path.write_text(json.dumps(raw_lots, ensure_ascii=False), encoding="utf-8")
    return raw_deals, raw_lots


def unique_by(rows, key):
    seen = {}
    for r in rows:
        seen.setdefault(r.get(key) or id(r), r)
    return list(seen.values())


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    offline = "--offline" in sys.argv
    start_date = datetime.strptime(args[0], "%Y-%m-%d") if args else START_DATE
    OUT_DIR.mkdir(exist_ok=True)

    raw_deals, raw_lots = load_or_fetch(offline, start_date)
    raw_deals = unique_by(raw_deals, "deal_id")

    deals = [normalize_deal(r) for r in raw_deals
             if is_insurance_deal(r) and (row_date(r, DEAL_DATE_KEYS) or start_date) >= start_date]
    lots = [normalize_lot(r) for r in raw_lots if is_insurance(r)]

    write_csv(OUT_DIR / "insurance_deals.csv", deals)
    write_csv(OUT_DIR / "insurance_open_lots.csv", lots)
    write_csv(OUT_DIR / "by_type.csv", group_stats(deals, "вид страхования"))
    write_csv(OUT_DIR / "by_winner.csv", group_stats(deals, "победитель"))
    write_csv(OUT_DIR / "by_customer.csv", group_stats(deals, "заказчик"))
    write_csv(OUT_DIR / "by_month.csv", sorted(group_stats(deals, "месяц"), key=lambda r: r["месяц"]))
    write_html(OUT_DIR / "report.html", start_date, deals, lots)

    print("\nГотово. Сделок по страхованию: {}, открытых лотов: {}".format(len(deals), len(lots)))
    for k, v in summary(deals):
        print("  {}: {}".format(k, v))
    print("Отчёт: {}".format(OUT_DIR / "report.html"))


if __name__ == "__main__":
    main()
