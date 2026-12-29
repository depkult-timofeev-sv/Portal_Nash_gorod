# build_data.py  |  pip install openpyxl
import json, re, glob
from collections import Counter
from datetime import datetime, date
from openpyxl import load_workbook

OUT = "data.json"
DONE = {"Проблема устранена", "Приняты меры", "Опровержение проблемы"}
MONTHS = [f"2026-{m:02d}" for m in range(1, 13)]
MONTH_NAMES = ["Январь","Февраль","Март","Апрель","Май","Июнь",
               "Июль","Август","Сентябрь","Октябрь","Ноябрь","Декабрь"]

def norm(s): return re.sub(r"\s+", " ", str(s or "")).strip()
def grp(s):  return "done" if norm(s) in DONE else "work"

def parse_date(v):
    if isinstance(v, datetime): return v
    if isinstance(v, date): return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        from openpyxl.utils.datetime import from_excel
        try: return from_excel(v)
        except Exception: return None
    s = norm(v)
    if not s: return None
    for fmt in ("%Y-%m-%d %H:%M:%S","%Y-%m-%d %H:%M","%Y-%m-%d",
                "%d.%m.%Y %H:%M:%S","%d.%m.%Y %H:%M","%d.%m.%Y"):
        try: return datetime.strptime(s[:19], fmt)
        except ValueError: continue
    return None

def find_col(idx, *variants):
    for v in variants:
        for h, i in idx.items():
            if norm(h).lower() == norm(v).lower(): return i
    for v in variants:
        for h, i in idx.items():
            if norm(v).lower() in norm(h).lower(): return i
    return None

files = sorted(glob.glob("*.xlsx"))
if not files: raise SystemExit("В папке нет .xlsx файлов")

records = []
skipped = 0

for src in files:
    wb = load_workbook(src, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows: continue
    header = [norm(c) for c in rows[0]]
    idx = {h: i for i, h in enumerate(header)}

    c_num  = find_col(idx, "Номер заявки")
    c_date = find_col(idx, "Дата публикации сообщения", "Дата публикации")
    c_terr = find_col(idx, "Название объекта", "Объект")
    c_user = find_col(idx, "Пользователь")
    c_stat = find_col(idx, "Статус решения проблемы по заявке", "Статус")
    c_topic= find_col(idx, "Проблемная тема", "Тема")

    for r in rows[1:]:
        if not r: continue
        if c_num is not None and (c_num >= len(r) or not r[c_num]): continue
        dt = parse_date(r[c_date]) if c_date is not None and c_date < len(r) else None
        if not dt:
            skipped += 1
            continue
        m = dt.strftime("%Y-%m")
        if not m.startswith("2026-"): continue
        topic = norm(r[c_topic]) if c_topic is not None and c_topic < len(r) else "Не указано"
        if not topic: topic = "Не указано"
        records.append({
            "id": str(r[c_num]) if c_num is not None and c_num < len(r) else "",
            "date": dt.strftime("%Y-%m-%d"), "month": m,
            "territory": norm(r[c_terr]) if c_terr is not None and c_terr < len(r) else "Не указано",
            "user": norm(r[c_user]) if c_user is not None and c_user < len(r) else "Аноним",
            "topic": topic,
            "status": grp(r[c_stat]) if c_stat is not None and c_stat < len(r) else "work",
        })
    print(f"Прочитан: {src}")

last_date = max(x["date"] for x in records) if records else None
territories = sorted({x["territory"] for x in records if x["territory"]})
topics = sorted({x["topic"] for x in records if x["topic"]})

def agg(items):
    t = len(items); d = sum(1 for x in items if x["status"] == "done")
    return {"total": t, "done": d, "work": t - d}

out = {
    "generated_from": ", ".join(files),
    "last_date": last_date,
    "total": agg(records),
    "territories": {t: agg([x for x in records if x["territory"] == t]) for t in territories},
    "topics": {tp: agg([x for x in records if x["topic"] == tp]) for tp in topics},
    "topics_by_territory": {
        t: {tp: agg([x for x in records if x["territory"] == t and x["topic"] == tp])
            for tp in topics}
        for t in territories
    },
    "months": {},
    "users": {"year": {}, "by_month": {}},
}

for m, name in zip(MONTHS, MONTH_NAMES):
    items = [x for x in records if x["month"] == m]
    out["months"][m] = {
        "name": name,
        "total": agg(items),
        "territories": {t: agg([x for x in items if x["territory"] == t]) for t in territories},
        "topics": {tp: agg([x for x in items if x["topic"] == tp]) for tp in topics},
        "topics_by_territory": {
            t: {tp: agg([x for x in items if x["territory"] == t and x["topic"] == tp])
                for tp in topics}
            for t in territories
        },
    }

for t in territories:
    items = [x for x in records if x["territory"] == t]
    out["users"]["year"][t] = Counter(x["user"] for x in items).most_common(10)
    out["users"]["by_month"][t] = {
        m: Counter(x["user"] for x in items if x["month"] == m).most_common(10)
        for m in MONTHS
    }

with open(OUT, "w", encoding="utf-8") as f:
    json.dump(out, f, ensure_ascii=False, indent=2)

print("OK ->", OUT)
print("файлов:", len(files), "| записей:", len(records),
      "| пропущено без даты:", skipped, "| последняя дата:", last_date)
for m, name in zip(MONTHS, MONTH_NAMES):
    a = out["months"][m]["total"]
    print(f"  {name:10s} всего={a['total']:4d}  устранено={a['done']:4d}  в работе={a['work']:4d}")
print("Тем:", len(topics))
