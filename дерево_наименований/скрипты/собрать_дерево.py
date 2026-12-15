# -*- coding: utf-8 -*-
"""Собрать дерево групп с диаметрами на пятом уровне.

Источник — лист «Раскладка» в Полив_и_фитинги_дерево.xlsx. Пишутся:
  Дерево_групп.txt            дерево в читаемом виде, диаметр вложен в группу
  groups_paths.csv            те же пути машинно, Уровень 1..5
  Полив_и_фитинги_дерево.xlsx лист «Дерево» пересобирается под пятый уровень

Пятый уровень ставится только там, где размер есть по существу: фитинги и всё,
что соединяется резьбой. У дождевателей, сопел и оросителей «размер» — это
радиус полива и расход, а не диаметр, поэтому там пятого уровня нет.

Запуск: python3 скрипты/собрать_дерево.py
"""
import collections
import csv
import sys
from pathlib import Path

import openpyxl

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE / "скрипты"))
import размеры as R

XLSX = BASE / "Полив_и_фитинги_дерево.xlsx"
TXT = BASE / "Дерево_групп.txt"
CSVP = BASE / "groups_paths.csv"

TITLE = "Раздел «Полив, фитинги и сопутствующее»"
NO_SIZE = "размер не указан"

# где вообще имеет смысл диаметр
FULL = {"ПП фитинг", "ПЭ фитинг", "Металл фитинг", "Шланги и коннекторы", "Трубы"}
# у «Автоматического полива» диаметр есть только в капельных линиях
PARTIAL = ("Автоматический полив", "Капельный полив")


def ikey(s):
    """Ключ сортировки подписей: сначала миллиметры, затем дюймы.

    Подпись может быть составной — «25 мм × 3/4″». Тогда первым идёт диаметр
    трубы, а резьба уточняет порядок внутри него.
    """
    if s in (NO_SIZE, ""):
        return ((2, 0.0), ())
    parts = [p.strip() for p in s.split(" × ")]
    head, tail = parts[0], parts[1:]

    def val(p):
        if p.endswith("мм"):
            return (0, float(p.split()[0]))
        best = 0.0
        for chunk in p.replace("″", "").split("/"):
            chunk = chunk.strip()
            try:
                if " " in chunk:
                    a, b = chunk.split(" ")
                    n, d = b.split("/")
                    best = max(best, int(a) + int(n) / int(d))
                elif "/" in chunk:
                    n, d = chunk.split("/")
                    best = max(best, int(n) / int(d))
                elif chunk.isdigit():
                    best = max(best, int(chunk))
            except ValueError:
                continue
        return (1, best)

    return (val(head), tuple(val(t) for t in tail))


def size_bucket(name):
    mm, inch = R.sizes(name)
    if not mm and not inch:
        return NO_SIZE
    parts = [f"{min(mm)} мм"] if mm else []
    parts.extend(sorted(inch, key=ikey))
    return " × ".join(parts)


def wants_sizes(path, n=None):
    if not path:
        return False
    if path[0] in FULL:
        return True
    return len(path) >= 2 and (path[0], path[1]) == PARTIAL


def load():
    wb = openpyxl.load_workbook(XLSX)
    ws = wb["Раскладка"]
    rows = list(ws.iter_rows(values_only=True))
    h = rows[0]
    items = []
    for r in rows[1:]:
        d = dict(zip(h, r))
        path = tuple(str(d[k]) for k in ("Ур.1", "Ур.2", "Ур.3", "Ур.4") if d[k])
        if not path:
            continue
        items.append((path, str(d["Наименование"])))
    return wb, items


class Node:
    def __init__(self, name=""):
        self.name = name
        self.kids = {}
        self.names = []

    def total(self):
        return len(self.names) + sum(k.total() for k in self.kids.values())


def build(items):
    root = Node()
    for path, name in items:
        n = root
        for p in path:
            n = n.kids.setdefault(p, Node(p))
        n.names.append(name)
    return root


def all_leaves(node):
    out = list(node.names)
    for k in node.kids.values():
        out.extend(all_leaves(k))
    return out


def render(node, path=(), prefix="", out=None):
    out = [] if out is None else out
    kids = sorted(node.kids.values(), key=lambda k: k.name)
    for i, kid in enumerate(kids):
        last = i == len(kids) - 1
        out.append(f"{prefix}{'└─ ' if last else '├─ '}{kid.name}  ({kid.total()})")
        sub = prefix + ("   " if last else "│  ")
        p = path + (kid.name,)
        if kid.kids:
            render(kid, p, sub, out)
            # товары, привязанные к самому узлу, а не к подгруппе
            if kid.names and wants_sizes(p, len(kid.names)):
                buckets = collections.Counter(size_bucket(n) for n in kid.names)
                labels = sorted(buckets, key=ikey)
                for j, lab in enumerate(labels):
                    plast = j == len(labels) - 1
                    out.append(f"{sub}{'└─ ' if plast else '├─ '}{lab}  ({buckets[lab]})")
        elif wants_sizes(p, len(kid.names)):
            buckets = collections.Counter(size_bucket(n) for n in kid.names)
            labels = sorted(buckets, key=ikey)
            for j, lab in enumerate(labels):
                plast = j == len(labels) - 1
                out.append(f"{sub}{'└─ ' if plast else '├─ '}{lab}  ({buckets[lab]})")
    return out


def flat_rows(root):
    """Строки для csv и листа «Дерево»: путь + диаметр + число товаров."""
    rows = []

    def walk(node, path):
        for kid in sorted(node.kids.values(), key=lambda k: k.name):
            p = path + (kid.name,)
            if kid.kids:
                walk(kid, p)
                if kid.names and wants_sizes(p, len(kid.names)):
                    buckets = collections.Counter(size_bucket(n) for n in kid.names)
                    first = {}
                    for n in kid.names:
                        first.setdefault(size_bucket(n), n)
                    for lab in sorted(buckets, key=ikey):
                        rows.append((p, lab, buckets[lab], first[lab]))
                elif kid.names:
                    # товары, привязанные к узлу с подгруппами, но без разбивки по размеру
                    rows.append((p, "", len(kid.names), kid.names[0]))
                continue
            if wants_sizes(p, len(kid.names)):
                buckets = collections.Counter(size_bucket(n) for n in kid.names)
                first = {}
                for n in kid.names:
                    first.setdefault(size_bucket(n), n)
                for lab in sorted(buckets, key=ikey):
                    rows.append((p, lab, buckets[lab], first[lab]))
            else:
                rows.append((p, "", len(kid.names), kid.names[0] if kid.names else ""))

    walk(root, ())
    return rows


def main():
    wb, items = load()
    root = build(items)

    # --- текст
    lines = [TITLE, ""]
    for top in sorted(root.kids.values(), key=lambda k: k.name):
        lines.append(f"■ {top.name}  ({top.total()})")
        render(top, (top.name,), "   ", lines)
    TXT.write_text("\n".join(lines) + "\n", encoding="utf-8")

    rows = flat_rows(root)

    # --- csv
    with open(CSVP, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";", lineterminator="\r\n")
        w.writerow(["Уровень 1", "Уровень 2", "Уровень 3", "Уровень 4",
                    "Уровень 5", "Путь группы", "Товаров"])
        for path, lab, cnt, _ in rows:
            cells = list(path) + [""] * (5 - len(path))
            if lab:
                cells = list(path) + [""] * (4 - len(path)) + [lab]
            cells = cells[:5] + [""] * (5 - len(cells))
            w.writerow(cells + [" / ".join(x for x in cells if x), cnt])

    # --- лист «Дерево»
    ws = wb["Дерево"]
    wb.remove(ws)
    ws = wb.create_sheet("Дерево", 0)
    ws.append(["Уровень 1", "Уровень 2", "Уровень 3", "Уровень 4",
               "Уровень 5", "Товаров", "Пример наименования"])
    for path, lab, cnt, ex in rows:
        cells = list(path) + [""] * (5 - len(path))
        if lab:
            cells = list(path) + [""] * (4 - len(path)) + [lab]
        cells = (cells + [""] * 5)[:5]
        ws.append(cells + [cnt, ex])
    ws.freeze_panes = "A2"
    for col, w_ in zip("ABCDEFG", (18, 25, 28, 22, 22, 10, 70)):
        ws.column_dimensions[col].width = w_
    wb.save(XLSX)

    withsize = sum(1 for r in rows if r[1])
    print(f"{TXT.name}: {len(lines)} строк")
    print(f"{CSVP.name}: {len(rows)} строк, где указан диаметр — {withsize}")
    print(f"лист «Дерево»: {len(rows)} строк")

    tot = collections.Counter()
    for path, lab, cnt, _ in rows:
        if lab:
            tot[lab] += cnt
    print(f"\nдиаметры по всему разделу (товаров):")
    for k in sorted(tot, key=ikey):
        print(f"   {tot[k]:4}  {k}")


if __name__ == "__main__":
    main()
