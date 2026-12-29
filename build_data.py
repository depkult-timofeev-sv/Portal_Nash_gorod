# build_data.py  |  pip install openpyxl
import json, re
from collections import Counter
from openpyxl import load_workbook

SRC = "ОИВ Сообщения 2026-12-28 ID-15116210.xlsx"
OUT = "data.json"

DONE = {"Проблема устранена", "Приняты меры", "Опровержение проблемы"}
MONTHS = ["2026-01","2026-02","2026-03","2026-04","2026-05","2026-06",
          "2026-07","2026-08","2026-09","2026-10","2026-11","2026-12"]
MONTH_NAMES = ["Январь","Февраль","Март","Апрель","Май","Июнь",
               "Июль","Август","Сентябрь","Октябрь","Ноябрь","Декабрь"]

def norm(s): return re.sub(r"\s+", " ", str(s or "")).strip()
def grp(s):  return "done" if norm(s) in DONE else "work"

wb = load_workbook(SRC, data_only=True)
ws = wb.active
rows = list(ws.iter_rows(values_only=True))
header = [norm(c) for c in rows[0]]
idx = {h: i for i, h in enumerate(header)}

def col(r, name):
    i = idx.get(name)
    return r[i] if i is not None and i < len(r) else None

records = []
for r in rows[1:]:
    if not r or not col(r, "Номер заявки"): continue
    date = col(r, "Дата публикации сообщения")
    if not date: continue
    d = date.strftime("%Y-%m-%d") if hasattr(date, "strftime") else str(date)[:10]
    m = d[:7]
    if not m.startswith("2026-"): continue
    records.append({
        "id": str(col(r, "Номер заявки")),
        "date": d, "month": m,
        "territory": norm(col(r, "Название объекта")) or "Не указано",
        "user": norm(col(r, "Пользователь")) or "Аноним",
        "status_raw": norm(col(r, "Статус решения проблемы по заявке")),
        "status": grp(col(r, "Статус решения проблемы по заявке")),
    })

last_date = max(x["date"] for x in records) if records else None
territories = sorted({x["territory"] for x in records})

def agg(items):
    t = len(items); d = sum(1 for x in items if x["status"] == "done")
    return {"total": t, "done": d, "work": t - d}

out = {
    "generated_from": SRC,
    "last_date": last_date,
    "total": agg(records),
    "territories": {t: agg([x for x in records if x["territory"] == t]) for t in territories},
    "months": {},
    "users": {"year": {}, "by_month": {}},
}

for m, name in zip(MONTHS, MONTH_NAMES):
    items = [x for x in records if x["month"] == m]
    out["months"][m] = {
        "name": name, "total": agg(items),
        "territories": {t: agg([x for x in items if x["territory"] == t]) for t in territories},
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

print("OK ->", OUT, "| записей:", len(records), "| последняя дата:", last_date)
