# -*- coding: utf-8 -*-
"""Сопоставление БУ ↔ МойСклад: один UUID — один артикул БП.

Правила:
 1. Якоря из прежней таблицы сохраняются (они не пересматриваются).
 2. Если у артикула в МС несколько UUID с тем же наименованием — каждый UUID
    получает свою строку с тем же кодом БП (случай «5 газонокосилок = 5 UUID»).
 3. Артикулы без якоря получают лучшего кандидата из ещё не занятых UUID.
 4. Один UUID не может висеть на двух артикулах: спор решается по совпадению,
    проигравший артикул уходит в лист разбора.
"""
import re
import csv, io
from collections import defaultdict, Counter
from rapidfuzz import fuzz

from pathlib import Path

BASE = Path(__file__).resolve().parent.parent          # папка задачи
BU_TXT = BASE / "БУ.txt"                               # справочник БУ: код \t наименование
MS_TXT = BASE / "МС_UUID.tsv"                          # выгрузка МС: UUID \t Код \t Наименование
OLD_XLSX = BASE / "прежняя_таблица.xlsx"               # прежняя книга, из неё берутся якоря

EXPAND_MIN_ANCHOR = 90.0
AUTO_MIN = 60.0
EXACT = 99.5
GOOD = 92.0
PROB = 75.0


# ------------------------------------------------------------------ загрузка
def load_bu(path=BU_TXT):
    out = []
    for line in open(path, encoding="utf-8"):
        if "\t" not in line:
            continue
        code, name = line.rstrip("\n").split("\t", 1)
        code, name = code.strip(), name.strip()
        if not code.startswith(("БП-", "00-")):
            continue
        out.append({"code": code, "name": re.sub(r'^\s*={3,}\s*', '', name)})
    return out


def load_ms(path=MS_TXT):
    txt = open(path, encoding="utf-8").read().lstrip('\ufeff')
    rows = list(csv.reader(io.StringIO(txt), delimiter='\t', quotechar='"'))[1:]
    out = []
    for r in rows:
        if len(r) < 3 or not r[0].strip():
            continue
        nm = re.sub(r'\{\{[^}]*\}\}', ' ', r[2])
        nm = re.sub(r'\s+', ' ', re.sub(r'^\s*///\s*', '', nm)).strip()
        art = r[3].strip() if len(r) > 3 else ""
        out.append({"uuid": r[0].strip(), "code": r[1].strip(), "name": nm, "article": art})
    return out


BU = load_bu()
MS = load_ms()
MS_BY_UUID = {m["uuid"]: m for m in MS}
BP = {b["code"]: b for b in BU}


# ------------------------------------------------------------------ метрика
def primary(name):
    s = re.sub(r'\{\{[^}]*\}\}', ' ', str(name))
    s = s.split("///")[0]
    s = re.sub(r'^\s*\d+\s*шт\s*[-–]\s*', '', s)
    s = re.sub(r'[\s,.]*(ок|о\.к\.)\s*$', '', s, flags=re.I)
    return re.sub(r'\s+', ' ', s).strip()


def norm(s):
    s = primary(s).lower().replace("ё", "е")
    s = re.sub(r'[^0-9a-zа-я]+', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()


def nums(s):
    """Числа без артикульных кодов в скобках: (281579) — код, (р. 42) — размер."""
    t = re.sub(r'\([^)]*\d{4,}[^)]*\)', ' ', primary(s))
    return set(re.findall(r'\d+', t.lower().replace("ё", "е")))


def score(a, b):
    na, nb = norm(a), norm(b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 100.0
    base = 0.55 * fuzz.ratio(na, nb) + 0.45 * fuzz.token_sort_ratio(na, nb)
    sa, sb = nums(a), nums(b)
    if sa and sb and sa != sb:
        base = min(base * 0.6, 74.0)
    # МС часто хранит короткую форму: «Папка-уголок жёсткая» вместо полного БУ-наименования
    ta, tb = set(na.split()), set(nb.split())
    if (len(tb) >= 2 and len(nb) >= 12 and tb <= ta and na.startswith(nb)) or \
       (len(ta) >= 2 and len(na) >= 12 and ta <= tb and nb.startswith(na)):
        base = max(base, 87.0)
    return round(base, 1)


def status_of(sc, n):
    if sc >= EXACT:
        return "точное, дубль в МС" if n > 1 else "точное"
    if sc >= GOOD:
        return "точное по основной части"
    if sc >= PROB:
        return "нечёткое, вероятно верно"
    return "нечёткое — проверить"


def key_same(name):
    """Ключ «то же наименование»: код в скобках из 4+ цифр и хвост /// не различают товар."""
    s = re.sub(r'\([^)]*\d{4,}[^)]*\)', ' ', primary(name))
    s = s.lower().replace("ё", "е")
    s = re.sub(r'[^0-9a-zа-я]+', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()


BY_KEY = defaultdict(list)
for m in MS:
    BY_KEY[key_same(m["name"])].append(m)


# ------------------------------------------------------------------ якоря
def load_anchors():
    import openpyxl
    wb = openpyxl.load_workbook(OLD_XLSX, data_only=True)
    ws = wb["Сопоставление"]
    hdr = [c.value for c in ws[1]]
    ix = {h: i for i, h in enumerate(hdr)}
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        bu, uu = row[ix["Код БУ"]], row[ix["UUID МС"]]
        if bu and uu:
            out[str(bu).strip()] = str(uu).strip()
    return out


ANCH = load_anchors()
owner, score_of, conflicts = {}, {}, []


def claim(bp, uuid, sc):
    if uuid in owner:
        if owner[uuid] == bp:
            score_of[(bp, uuid)] = max(score_of.get((bp, uuid), 0), sc)
            return True
        conflicts.append((uuid, owner[uuid], bp, sc))
        return False
    owner[uuid] = bp
    score_of[(bp, uuid)] = sc
    return True


for bp, uuid in ANCH.items():                       # 1. якоря
    if bp in BP and uuid in MS_BY_UUID:
        claim(bp, uuid, score(BP[bp]["name"], MS_BY_UUID[uuid]["name"]))

for bp, uuid in ANCH.items():                       # 2. расширение по имени
    if bp not in BP or uuid not in MS_BY_UUID:
        continue
    if score_of.get((bp, uuid), 0) < EXPAND_MIN_ANCHOR:
        continue
    for g in BY_KEY[key_same(MS_BY_UUID[uuid]["name"])]:
        if g["uuid"] in owner:
            continue
        claim(bp, g["uuid"], score(BP[bp]["name"], g["name"]))

def by_bp_after_anchors():
    s = {bp for bp in owner.values()}
    return s


for b in [x for x in BU if x["code"] not in by_bp_after_anchors()]:  # 3. артикулы без UUID
    best, best_sc = None, 0.0
    for m in MS:
        if m["uuid"] in owner:
            continue
        sc = score(b["name"], m["name"])
        if sc > best_sc:
            best, best_sc = m, sc
    if best and best_sc >= AUTO_MIN:
        claim(b["code"], best["uuid"], best_sc)

# ------------------------------------------------------------------ строки
by_bp = defaultdict(list)
for uuid, bp in owner.items():
    by_bp[bp].append(uuid)

rows = []
for b in BU:
    bp = b["code"]
    uu = sorted(by_bp.get(bp, []), key=lambda u: (-score_of[(bp, u)], MS_BY_UUID[u]["name"]))
    if not uu:
        busy = owner.get(ANCH.get(bp, ""), "")
        rows.append({"bp": bp, "bu": b["name"], "uuid": "", "code": "", "ms": "", "sc": None,
                     "status": "UUID занят другим артикулом" if busy else "нет в МС",
                     "alt": "", "note": f"в прежней таблице был {busy}, ушёл другому артикулу" if busy else "",
                     "idx": "", "n": 0})
        continue
    for i, uuid in enumerate(uu, 1):
        m = MS_BY_UUID[uuid]
        sc = score_of[(bp, uuid)]
        note = ""
        if len(uu) > 1 and sc >= EXACT:
            note = f"один артикул на {len(uu)} UUID"
        if any(c[0] == uuid for c in conflicts):
            note = (note + "; " if note else "") + "спорная привязка"
        rows.append({"bp": bp, "bu": b["name"], "uuid": uuid, "code": m["code"], "ms": m["name"],
                     "sc": sc, "status": status_of(sc, len(uu)), "note": note,
                     "idx": f"{i} из {len(uu)}" if len(uu) > 1 else "", "n": len(uu)})

for r in rows:                                      # альтернативы
    if r["sc"] is None or r["sc"] >= GOOD:
        continue
    cands = sorted(((score(r["bu"], m["name"]), m["code"]) for m in MS
                    if m["uuid"] != r["uuid"] and score(r["bu"], m["name"]) >= max(55.0, r["sc"])),
                   reverse=True)
    r["alt"] = "; ".join(f"{c} ≈{round(s)}" for s, c in cands[:3])

if __name__ == "__main__":
    print(f"БУ {len(BU)} | МС {len(MS)} | якорей {len(ANCH)}")
    print(f"строк {len(rows)} | UUID {len(owner)} | артикулов {len(by_bp)}")
    for k, v in Counter(r["status"] for r in rows).most_common():
        print(f"  {v:4}  {k}")
    print("групп >1 UUID:", sum(1 for v in by_bp.values() if len(v) > 1),
          "| размеры:", dict(sorted(Counter(len(v) for v in by_bp.values()).items())))
    print("конфликтов:", len(conflicts))
