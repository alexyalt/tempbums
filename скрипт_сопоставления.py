# -*- coding: utf-8 -*-
# Запуск: python3 скрипт_сопоставления.py (нужны rapidfuzz, openpyxl)
# Пути MS_PATH / BU_PATH / OUT задаются в начале файла.
"""Сопоставление справочника БУ с выгрузкой МойСклад (UUID + Код + Наименование)."""
import csv, io, re, os
from collections import Counter, defaultdict
from rapidfuzz import fuzz, process

MS_PATH = "/home/user/uploads/69af5732/eac8e2a04dfd6d27a898c1707ff737e2_МС(2).txt"
BU_PATH = "/home/user/work/BU.txt"
OUT = "/home/user/out"
os.makedirs(OUT, exist_ok=True)
AUTO, MAYBE = 88, 62


def parse_tsv(path, enc):
    text = open(path, encoding=enc, newline='').read().lstrip('\ufeff')
    return list(csv.reader(io.StringIO(text), delimiter='\t', quotechar='"'))


# ---------------- МС ----------------
MS, MS_ISSUES = [], []
for i, r in enumerate(parse_tsv(MS_PATH, "utf-16")[1:], start=2):
    if not r or not r[0].strip():
        continue
    uuid, code, raw = r[0].strip(), r[1].strip(), r[2].strip()
    shk = ""
    m = re.search(r'\{\{\s*ШК:\s*([^}]*)\}\}', raw)
    if m:
        shk = m.group(1).strip()
        raw = re.sub(r'\{\{\s*ШК:[^}]*\}\}', ' ', raw)
    name = re.sub(r'\s+', ' ', re.sub(r'^\s*///\s*', '', raw)).strip()
    main = name.split('///')[0].strip() if '///' in name else name
    MS.append({"uuid": uuid, "code": code, "name": name, "main": main or name,
               "raw": r[2].strip(), "shk": shk, "row": i})
    if not code:
        MS_ISSUES.append(f"стр. {i}: пустой «Код» — UUID {uuid} / «{name[:40]}»")
    elif not code.isdigit():
        MS_ISSUES.append(f"стр. {i}: нецифровой «Код» {code} — UUID {uuid}")
    if shk:
        MS_ISSUES.append(f"стр. {i}: ШК вынесен из наименования ({shk}) — код {code}")

# ---------------- БУ ----------------
BU = []
for r in parse_tsv(BU_PATH, "utf-8-sig")[1:]:
    if not r or not r[0].strip():
        continue
    name = re.sub(r'^\s*=+\s*', '', (r[1] if len(r) > 1 else "").strip()).strip()
    BU.append({"buh_code": r[0].strip(), "name": name})


def norm(s):
    s = s.lower().replace('ё', 'е')
    s = re.sub(r'[«»"\'\u2018\u2019\u201c\u201d]', '', s)
    s = re.sub(r'[^0-9a-zа-я\s]', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()


for p in MS:
    p["n"] = norm(p["name"])
    p["nm"] = norm(p["main"])
for b in BU:
    b["n"] = norm(b["name"])

by_norm = defaultdict(list)
by_main = defaultdict(list)
for p in MS:
    by_norm[p["n"]].append(p)
    by_main[p["nm"]].append(p)
choices = [p["n"] for p in MS]
cmap = defaultdict(list)
for p in MS:
    cmap[p["n"]].append(p)


def nums(s):
    return set(re.findall(r'\d+(?:[.,]\d+)?', s))


def score_pair(a, b):
    """Комбинированный скор: token_set держит порядок слов, ratio гасит завышение
    на коротких названиях, бонус/штраф по совпадению числовых параметров (размер, объём)."""
    base = 0.55 * fuzz.token_set_ratio(a, b) + 0.45 * fuzz.ratio(a, b)
    na, nb = nums(a), nums(b)
    if na and nb:
        j = len(na & nb) / len(na | nb)
        base += 4 if j == 1 else -18 * (1 - j)
    return max(0.0, min(100.0, base))


def best_candidates(q, k=3):
    pool = set()
    for sc in (fuzz.token_set_ratio, fuzz.ratio, fuzz.WRatio):
        for key, _, _ in process.extract(q, choices, scorer=sc, limit=8):
            pool.add(key)
    return sorted(((score_pair(q, key), key) for key in pool), reverse=True)[:k]


cmap_uuid = {p["uuid"]: p for p in MS}

rows = []
for b in BU:
    exact = by_norm.get(b["n"]) or by_main.get(b["n"])
    if exact and by_main.get(b["n"]) and not by_norm.get(b["n"]):
        exact = by_main[b["n"]]
    if exact:
        if len({p["uuid"] for p in exact}) == 1:
            main_only = exact[0]["n"] != b["n"]
            rows.append({**b, "status": "точное по основной части" if main_only else "точное",
                         "score": 100, "ms": exact[0], "alt": "",
                         "note": "в МС к наименованию добавлено примечание после ///" if main_only else ""})
        else:
            codes = ", ".join(p["code"] or "—" for p in exact)
            rows.append({**b, "status": "точное, но дубль в МС", "score": 100, "ms": exact[0],
                         "alt": "; ".join(f'{p["code"]} / {p["uuid"]}' for p in exact[1:]),
                         "note": f"{len(exact)} позиции с этим наименованием в МС (коды {codes}) — выбрать нужный UUID"})
        continue

    cand = best_candidates(b["n"])
    if not cand or cand[0][0] < MAYBE:
        hint = "; ".join(f'{cmap[k][0]["name"][:45]} ≈{s:.0f}' for s, k in cand[:2]) if cand else ""
        rows.append({**b, "status": "нет в МС", "score": round(cand[0][0]) if cand else 0,
                     "ms": None, "alt": "", "note": f"ближайшие: {hint}" if hint else ""})
        continue

    top_sc, top_key = cand[0]
    tie = len(cand) > 1 and (top_sc - cand[1][0]) < 2.5
    top = cmap[top_key][0]
    if top_sc >= AUTO and not tie:
        status = "нечёткое, вероятно верно"
    else:
        status = "нечёткое — проверить"
    note = "есть похожие позиции с почти равным скором — выбрать вручную" if tie else ""
    rows.append({**b, "status": status, "score": round(top_sc), "ms": top,
                 "alt": "; ".join(f'{cmap[k][0]["code"]} ≈{s:.0f}' for s, k in cand[1:] if s >= 60),
                 "note": note})

# ---------------- таблицы ----------------
HDR = ["Код БУ", "Наименование БУ", "Статус", "Совпадение, %", "Код МС", "UUID МС", "Наименование МС", "Альтернативы", "Комментарий"]


def line(r):
    return [r["buh_code"], r["name"], r["status"], r["score"],
            r["ms"]["code"] if r["ms"] else "", r["ms"]["uuid"] if r["ms"] else "",
            r["ms"]["name"] if r["ms"] else "", r["alt"], r["note"]]


def write_csv(path, header, data, delim=';', enc='utf-8-sig'):
    with open(path, 'w', encoding=enc, newline='') as f:
        w = csv.writer(f, delimiter=delim, quoting=csv.QUOTE_MINIMAL)
        w.writerow(header)
        w.writerows(data)


main_data = [line(r) for r in rows]
write_csv(f"{OUT}/сопоставление_БУ-МС.csv", HDR, main_data)
write_csv(f"{OUT}/сопоставление_БУ-МС.tsv", HDR, main_data, delim='\t', enc='utf-8')

need_create = [line(r) for r in rows if r["status"] == "нет в МС"]
write_csv(f"{OUT}/только_в_БУ_создать_в_МС.csv", HDR, need_create)

check = [line(r) for r in rows if r["status"] in ("нечёткое — проверить", "точное, но дубль в МС")]
write_csv(f"{OUT}/проверить_вручную.csv", HDR, check)

uuid_use = Counter(r["ms"]["uuid"] for r in rows if r["ms"])
STATUS_IMP = {"точное": "сопоставлено", "точное по основной части": "сопоставлено",
              "нечёткое, вероятно верно": "сопоставлено", "нет в МС": "новая позиция"}
imp = [[r["ms"]["uuid"], r["ms"]["code"], r["ms"]["name"], r["buh_code"],
        STATUS_IMP.get(r["status"], "проверить"), r["score"], uuid_use[r["ms"]["uuid"]]]
       for r in rows if r["ms"]]
write_csv(f"{OUT}/импорт_МойСклад_uuid.csv",
          ["UUID", "Код", "Наименование", "Код БУ", "Статус", "Совпадение, %", "UUID на N позиций БУ"], imp)

multi = [[u, cmap_uuid[u]["code"], cmap_uuid[u]["name"],
          "; ".join(f'{r["buh_code"]} — {r["name"][:50]}' for r in rows if r["ms"] and r["ms"]["uuid"] == u)]
         for u in uuid_use if uuid_use[u] > 1]
write_csv(f"{OUT}/один_UUID_на_несколько_БУ.csv",
          ["UUID", "Код МС", "Наименование МС", "Позиции БУ"], [[m[0], m[1], m[2], m[3]] for m in multi])

used = {r["ms"]["uuid"] for r in rows if r["ms"]}
rest = [[p["uuid"], p["code"], p["name"], p["shk"]] for p in MS if p["uuid"] not in used]
write_csv(f"{OUT}/только_в_МС.csv", ["UUID", "Код", "Наименование", "ШК"], rest)

dup_rows = []
for k, v in sorted(by_norm.items()):
    if len(v) > 1:
        for i, p in enumerate(v):
            dup_rows.append([k, p["uuid"], p["code"], p["name"], "первая" if i == 0 else "дубль"])
write_csv(f"{OUT}/дубли_имён_в_МС.csv", ["Ключ", "UUID", "Код", "Наименование", "Роль"], dup_rows)

issues_rows = [[s] for s in MS_ISSUES]
write_csv(f"{OUT}/замечания_к_выгрузке_МС.csv", ["Замечание"], issues_rows)

# ---------------- xlsx ----------------
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

wb = Workbook()
stat = Counter(r["status"] for r in rows)
matched = sum(1 for r in rows if r["ms"])

ws = wb.active
ws.title = "Сводка"
rows_sum = [
    ["Сопоставление справочника БУ с выгрузкой МойСклад", ""],
    ["", ""],
    ["Позиций в БУ", len(BU)],
    ["Позиций в выгрузке МС", len(MS)],
    ["Уникальных UUID в МС", len({p['uuid'] for p in MS})],
    ["Наименований, повторяющихся в МС", sum(1 for v in by_norm.values() if len(v) > 1)],
    ["Лишних строк из-за повторов имён", sum(len(v) - 1 for v in by_norm.values() if len(v) > 1)],
    ["", ""],
    ["Сопоставлено (есть UUID)", matched],
    ["  точное совпадение", stat.get("точное", 0)],
    ["  точное по основной части (в МС есть примечание)", stat.get("точное по основной части", 0)],
    ["  нечёткое, вероятно верно", stat.get("нечёткое, вероятно верно", 0)],
    ["  требует проверки вручную", stat.get("нечёткое — проверить", 0) + stat.get("точное, но дубль в МС", 0)],
    ["Не найдено в МС (создать)", stat.get("нет в МС", 0)],
    ["", ""],
    ["Позиций МС, не связанных с БУ", len(rest)],
    ["Замечаний к выгрузке МС", len(MS_ISSUES)],
]
for r in rows_sum:
    ws.append(r)
ws["A1"].font = Font(bold=True, size=14)
for rr in (9, 15):
    ws.cell(row=rr, column=1).font = Font(bold=True)
ws.column_dimensions["A"].width = 42
ws.column_dimensions["B"].width = 16

sheets = [
    ("Сопоставление", HDR, main_data),
    ("Только в БУ (создать)", HDR, need_create),
    ("Проверить вручную", HDR, check),
    ("Импорт по UUID", ["UUID", "Код", "Наименование", "Код БУ", "Статус", "Совпадение, %", "UUID на N позиций БУ"], imp),
    ("1 UUID на несколько БУ", ["UUID", "Код МС", "Наименование МС", "Позиции БУ"], multi),
    ("Только в МС", ["UUID", "Код", "Наименование", "ШК"], rest),
    ("Дубли имён в МС", ["Ключ", "UUID", "Код", "Наименование", "Роль"], dup_rows),
    ("Замечания к МС", ["Замечание"], issues_rows),
]
fill = PatternFill("solid", fgColor="DDEBF7")
widths = {"A": 24, "B": 55, "C": 26, "D": 14, "E": 12, "F": 38, "G": 50, "H": 28, "I": 45}
for title, hdr, data in sheets:
    s = wb.create_sheet(title)
    s.append(hdr)
    for c in s[1]:
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for row in data:
        s.append(row)
    s.freeze_panes = "A2"
    s.auto_filter.ref = s.dimensions
    for col, w in widths.items():
        s.column_dimensions[col].width = w
wb.save(f"{OUT}/сопоставление_БУ-МС.xlsx")

print("статусы:", dict(stat))
print("сопоставлено:", matched, "| не найдено:", stat.get("нет в МС", 0), "| проверить:", len(check))
print("повторно использованных UUID:", len(multi))
print("только в МС:", len(rest), "| дублей имён:", sum(1 for v in by_norm.values() if len(v) > 1), "| замечаний:", len(MS_ISSUES))
