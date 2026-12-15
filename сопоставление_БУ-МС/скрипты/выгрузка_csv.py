# -*- coding: utf-8 -*-
"""Сопоставление БУ и МС в CSV с разделителем «&».

Рядом с «Код МС» стоит «Артикул (из МС)», а «Состояние в БУ» считается по
фактическому артикулу товара.

Состояния:
    соответствует в БУ      артикул есть в БУ и относится к тому же товару
    есть в МС, нет в БУ     такого артикула в БУ нет вовсе
    не соответствует БУ     артикул в БУ есть, но он про другой товар
    артикул не заполнен     поле пустое
    нет в МС                у артикула БУ нет карточки в МойСкладе
    не определить           наименование в МС не читается (#ERROR! и подобное)

Сравнение артикула с БУ идёт не по общей метрике из сопоставления, а мягче:
в МС к названию часто дописан серийник, код поставщика или размер через
пробел, из-за чего строгая метрика занижает процент. Здесь считается доля
слов БУ, найденных в наименовании МС, плюс сходство строк целиком.

Запуск: python3 выгрузка_csv.py
"""
import csv
import re
import sys
from collections import Counter
from pathlib import Path

from rapidfuzz import fuzz

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))
import сопоставление as F

OUT = BASE / "Сопоставление_БУ-МС.csv"
OUT_AUDIT = BASE / "Проверка_артикулов.csv"
DELIM = "&"

S_MATCH = "соответствует в БУ"
S_NO_BU = "есть в МС, нет в БУ"
S_MISMATCH = "не соответствует БУ"
S_EMPTY = "артикул не заполнен"
S_NO_MS = "нет в МС"
S_UNDEF = "не определить"

SAME_MIN = 85.0        # с этого считаем, что артикул про тот же товар
PROPOSE_MIN = 60.0     # ниже этого замену не предлагаем


def key(x):
    """Ключ артикула: без регистра, пробелов и разделителей."""
    return re.sub(r"[^0-9a-zа-я]", "", str(x).lower().replace("ё", "е"))


def flat(s):
    return re.sub(r"[^0-9a-zа-я]", "", F.norm(s))


def cover(bu_name, ms_name):
    """Доля слов наименования БУ, найденных в наименовании МС."""
    bt = F.norm(bu_name).split()
    ms = flat(ms_name)
    if not bt or not ms:
        return 0.0
    hit = 0
    for t in bt:
        tf = re.sub(r"[^0-9a-zа-я]", "", t)
        if not tf:
            continue
        if tf in ms or fuzz.partial_ratio(tf, ms) >= 88:
            hit += 1
    return hit / len(bt)


def same_product(bu_name, ms_name):
    """Сходство 0-100 с поправкой на мусор в наименовании МС."""
    a, b = flat(bu_name), flat(ms_name)
    if not a or not b:
        return 0.0
    return round(max(cover(bu_name, ms_name) * 100.0,
                     fuzz.ratio(a, b),
                     fuzz.partial_ratio(a, b) * 0.95), 1)


BUK = {}
for _b in F.BU:
    BUK.setdefault(key(_b["code"]), _b)


def unreadable(name):
    n = (name or "").strip()
    return not n or n.startswith("#") or n.upper() in ("N/A", "Н/Д")


def propose(name_ms, skip=None):
    """Лучший код БУ по наименованию товара МС."""
    best_sc, best = -1.0, None
    for b in F.BU:
        if skip and b["code"] == skip:
            continue
        sc = same_product(b["name"], name_ms)
        if sc > best_sc:
            best_sc, best = sc, b
    if best and best_sc >= PROPOSE_MIN:
        return best["code"], best["name"], best_sc
    return "", "", None


def check(art, name_ms):
    """Состояние артикула относительно справочника БУ."""
    if not art:
        return dict(state=S_EMPTY, bu_name="", pct=None,
                    prop="", prop_name="", prop_pct=None, note="")
    if unreadable(name_ms):
        return dict(state=S_UNDEF, bu_name="", pct=None,
                    prop="", prop_name="", prop_pct=None,
                    note="наименование в МС не читается, нужна ручная проверка")

    hit = BUK.get(key(art))
    if hit is None:
        code, nm, sc = propose(name_ms)
        note = "артикула нет в БУ, код подобран по наименованию" if code \
            else "артикула нет в БУ, подходящего кандидата не нашлось"
        return dict(state=S_NO_BU, bu_name="", pct=None,
                    prop=code, prop_name=nm, prop_pct=sc, note=note)

    pct = same_product(hit["name"], name_ms)
    if pct >= SAME_MIN:
        return dict(state=S_MATCH, bu_name=hit["name"], pct=pct,
                    prop="", prop_name="", prop_pct=None, note="")

    code, nm, sc = propose(name_ms, skip=hit["code"])
    return dict(state=S_MISMATCH, bu_name=hit["name"], pct=pct,
                prop=code, prop_name=nm, prop_pct=sc,
                note="артикул в БУ занят другим товаром")


def art_note(art, bp):
    out = []
    if art and re.search(r"\d\s+\d", art):
        out.append("в артикуле пробел внутри кода")
    hit = BUK.get(key(art)) if art else None
    if hit and hit["code"] != bp:
        out.append(f"артикул указывает на {hit['code']}")
    return "; ".join(out)


HDR = ["№", "Код БУ", "Наименование БУ", "Статус", "Состояние в БУ",
       "Совпадение, %", "Код МС", "Артикул (из МС)", "UUID МС",
       "Наименование МС", "UUID в группе", "Альтернативы в МС",
       "Код БУ по наименованию", "Совпадение с предложенным, %", "Комментарий"]

HDR_AUDIT = ["UUID", "Код МС", "Наименование МС", "Артикул (из МС)",
             "Состояние в БУ", "Наименование БУ по артикулу", "Совпадение, %",
             "Код БУ по наименованию", "Наименование БУ по наименованию",
             "Совпадение с предложенным, %", "Комментарий"]


def main():
    lines, counts = [], Counter()

    for i, r in enumerate(F.rows, 1):
        uuid = r["uuid"]
        m = F.MS_BY_UUID.get(uuid) if uuid else None
        art = m["article"] if m else ""
        name_ms = m["name"] if m else ""

        if not uuid:
            res = dict(state=S_NO_MS, bu_name="", pct=None, prop="",
                       prop_name="", prop_pct=None, note="")
            note = r.get("note", "")
        else:
            res = check(art, name_ms)
            note = "; ".join(x for x in (art_note(art, r["bp"]), r.get("note", "")) if x)

        counts[res["state"]] += 1
        group = f"{r['idx']} из {r['n']}" if r.get("n", 0) > 1 else ""
        lines.append([
            i, r["bp"], r["bu"], r["status"], res["state"],
            r["sc"] if r["sc"] is not None else "",
            r["code"], art, uuid, name_ms, group, r.get("alt", ""),
            res["prop"], res["prop_pct"] if res["prop_pct"] is not None else "",
            "; ".join(x for x in (res["note"], note) if x),
        ])

    with open(OUT, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=DELIM, quotechar='"', quoting=csv.QUOTE_MINIMAL)
        w.writerow(HDR)
        w.writerows(lines)

    audit, acounts = [], Counter()
    for m in F.MS:
        res = check(m["article"], m["name"])
        acounts[res["state"]] += 1
        audit.append([m["uuid"], m["code"], m["name"], m["article"], res["state"],
                      res["bu_name"], res["pct"] if res["pct"] is not None else "",
                      res["prop"], res["prop_name"],
                      res["prop_pct"] if res["prop_pct"] is not None else "",
                      res["note"]])

    with open(OUT_AUDIT, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=DELIM, quotechar='"', quoting=csv.QUOTE_MINIMAL)
        w.writerow(HDR_AUDIT)
        w.writerows(audit)

    print(f"{OUT.name}: строк {len(lines)}, колонок {len(HDR)}")
    for st in (S_MATCH, S_NO_BU, S_MISMATCH, S_EMPTY, S_NO_MS, S_UNDEF):
        if counts.get(st):
            print(f"   {counts[st]:5}  {st}")
    print(f"\n{OUT_AUDIT.name}: строк {len(audit)}")
    for st, v in acounts.most_common():
        print(f"   {v:5}  {st}")


if __name__ == "__main__":
    main()
