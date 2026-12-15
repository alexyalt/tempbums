# -*- coding: utf-8 -*-
"""Выгрузка листа «Сопоставление»: одна строка = один UUID с артикулом БП."""
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))
import сопоставление as F

from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

OUT = BASE / "Сопоставление_БУ-МС.xlsx"

COLORS = {
    "точное": "C6EFCE",
    "точное, дубль в МС": "A9D08E",
    "точное по основной части": "DDEBF7",
    "нечёткое, вероятно верно": "FFEB9C",
    "нечёткое — проверить": "FFC7CE",
    "нет в МС": "D9D9D9",
    "UUID занят другим артикулом": "F8CBAD",
}
COLOR_WORDS = ["белый", "черный", "синий", "зеленый", "красный", "желтый", "оранжевый",
               "серый", "голубой", "бирюзовый", "лиловый", "фиолетовый", "коричневый",
               "бежевый", "прозрачный", "хаки", "розовый", "салатовый"]


def color_hint(bu, ms):
    b = bu.lower().replace("ё", "е")
    m = ms.lower().replace("ё", "е")
    miss = [c for c in COLOR_WORDS if c in b and c not in m]
    return ("цвет/вариант не указан в МС: " + ", ".join(miss)) if miss else ""


rows = F.rows
for r in rows:
    extra = color_hint(r["bu"], r["ms"]) if r.get("ms") else ""
    if extra:
        r["note"] = (r["note"] + "; " if r["note"] else "") + extra

wb = Workbook()
HEAD = PatternFill("solid", fgColor="1F4E79")
HFONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(bottom=Side(style="thin", color="BFBFBF"))

# ---------------------------------------------------------------- лист 1
ws = wb.active
ws.title = "Сопоставление"
HDR = ["№", "Код БУ", "Наименование БУ", "Статус", "Совпадение, %", "Код МС", "UUID МС",
       "Наименование МС", "UUID в группе", "Альтернативы в МС", "Комментарий"]
ws.append(HDR)

order = {"нет в МС": 5, "UUID занят другим артикулом": 4, "нечёткое — проверить": 3,
         "нечёткое, вероятно верно": 2, "точное по основной части": 1}
seen = defaultdict(int)
for r in rows:
    seen[r["bp"]] += 1
band = {}
prev, flag = None, False
for r in rows:
    if r["bp"] != prev:
        flag = not flag
        prev = r["bp"]
    band[id(r)] = flag

for i, r in enumerate(rows, 1):
    ws.append([i, r["bp"], r["bu"], r["status"],
               r["sc"] if r["sc"] is not None else None,
               r["code"] or None, r["uuid"] or None, r["ms"] or None,
               r["idx"], r.get("alt",""), r["note"]])

widths = [6, 13, 62, 26, 12, 9, 38, 58, 12, 30, 40]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w
for c in ws[1]:
    c.fill, c.font = HEAD, HFONT
    c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center")
ws.row_dimensions[1].height = 32
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:K{ws.max_row}"

for i, r in enumerate(rows, 2):
    fill = "F2F2F2" if band[id(r)] else None
    for c in ws[i]:
        c.font = Font(size=10)
        c.alignment = Alignment(vertical="top", wrap_text=(c.column in (3, 8, 10, 11)))
        if fill:
            c.fill = PatternFill("solid", fgColor=fill)
    ws.cell(row=i, column=4).fill = PatternFill("solid", fgColor=COLORS.get(r["status"], "FFFFFF"))
    ws.cell(row=i, column=5).alignment = Alignment(horizontal="center", vertical="top")
    ws.cell(row=i, column=1).alignment = Alignment(horizontal="center", vertical="top")
    ws.cell(row=i, column=9).alignment = Alignment(horizontal="center", vertical="top")
    if r["sc"] is not None and r["sc"] >= 99.5:
        ws.cell(row=i, column=5).font = Font(size=10, bold=True)

ws.conditional_formatting.add(
    f"E2:E{ws.max_row}",
    CellIsRule(operator="lessThan", formula=["75"], font=Font(color="9C0006")))

# ---------------------------------------------------------------- лист 2
ws2 = wb.create_sheet("Артикулы с несколькими UUID")
ws2.append(["Код БУ", "Наименование БУ", "UUID в МС", "Коды МС", "Совпадение, %",
            "Наименование МС (первое)"])
by_bp = defaultdict(list)
for r in rows:
    if r["uuid"]:
        by_bp[r["bp"]].append(r)
multi = {k: v for k, v in by_bp.items() if len(v) > 1}
for bp, v in sorted(multi.items(), key=lambda kv: -len(kv[1])):
    ws2.append([bp, v[0]["bu"], len(v), ", ".join(x["code"] for x in v),
                ", ".join(str(x["sc"]) for x in v), v[0]["ms"]])
for i, w in enumerate([13, 58, 11, 42, 26, 56], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
for c in ws2[1]:
    c.fill, c.font = HEAD, HFONT
    c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center")
ws2.row_dimensions[1].height = 30
ws2.freeze_panes = "A2"
ws2.auto_filter.ref = f"A1:F{ws2.max_row}"
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.font = Font(size=10)
        c.alignment = Alignment(vertical="top", wrap_text=c.column in (2, 4, 6))

wb.save(OUT)
print("сохранено:", OUT)
print("строк:", ws.max_row - 1, "| артикулов с >1 UUID:", len(multi))
print("сумма UUID в мультигруппах:", sum(len(v) for v in multi.values()))
