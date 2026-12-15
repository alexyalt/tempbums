# -*- coding: utf-8 -*-
"""Добавляет в Сопоставление_БУ-МС.xlsx колонку состояний артикула.

Книга пересобирается целиком, но значения, порядок строк и оформление
переносятся из исходника как есть. Меняется только одно: после колонки
«Статус» встаёт новая колонка «Состояние в БУ».

Правило перевода:

    соответствует в БУ    статус точное, точное дубль в МС, точное по основной части
    не соответствует БУ   нечёткое совпадение или UUID занят другим артикулом
    нет в МС              у артикула БУ вообще нет карточки в МойСкладе

Запуск:  python3 добавить_состояние.py
"""
from copy import copy
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent.parent
SRC = BASE / "Сопоставление_БУ-МС.xlsx"

NEW_HDR = "Состояние в БУ"
INSERT_AT = 5  # новая колонка встаёт на место E, «Статус» остаётся в D

TITLE = "Сопоставление"
COL_STATUS = 4   # «Статус» в исходнике
COL_UUID = 7     # «UUID МС» в исходнике

S_OK = "соответствует в БУ"
S_NO_BU = "не соответствует БУ"
S_NO_MS = "нет в МС"

FILLS = {
    S_OK: PatternFill("solid", fgColor="C6EFCE"),
    S_NO_BU: PatternFill("solid", fgColor="FFC7CE"),
    S_NO_MS: PatternFill("solid", fgColor="D9D9D9"),
}

EXACT = {"точное", "точное, дубль в МС", "точное по основной части"}
CONFLICT = "UUID занят другим артикулом"


def state_of(status, uuid):
    status = (status or "").strip()
    if status == CONFLICT:
        return S_NO_BU
    if not (uuid or "").strip():
        return S_NO_MS
    if status in EXACT:
        return S_OK
    return S_NO_BU


def copy_cell(src, dst):
    dst.value = src.value
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)
    dst.number_format = src.number_format
    dst.protection = copy(src.protection)


def new_col_index(old):
    return old if old < INSERT_AT else old + 1


def port_sheet(src_ws, dst_ws, with_state):
    """Переносит лист, при необходимости вставляя новую колонку."""
    max_col = src_ws.max_column
    max_row = src_ws.max_row

    # ширины
    for letter, dim in src_ws.column_dimensions.items():
        idx = src_ws[letter + "1"].column
        if with_state:
            idx = new_col_index(idx)
        d = dst_ws.column_dimensions[get_column_letter(idx)]
        d.width = dim.width
        d.hidden = dim.hidden
    if with_state:
        dst_ws.column_dimensions[get_column_letter(INSERT_AT)].width = 24

    for row in src_ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
        for cell in row:
            target = dst_ws.cell(
                row=cell.row,
                column=new_col_index(cell.column) if with_state else cell.column,
            )
            copy_cell(cell, target)

    # новая колонка
    if with_state:
        head = dst_ws.cell(row=1, column=INSERT_AT, value=NEW_HDR)
        src_head = src_ws.cell(row=1, column=1)
        head.font = copy(src_head.font)
        head.fill = copy(src_head.fill)
        head.border = copy(src_head.border)
        head.alignment = copy(src_head.alignment)

        for r in range(2, max_row + 1):
            status = src_ws.cell(row=r, column=COL_STATUS).value
            uuid = src_ws.cell(row=r, column=COL_UUID).value
            val = state_of(status, uuid)
            c = dst_ws.cell(row=r, column=INSERT_AT, value=val)
            ref = src_ws.cell(row=r, column=COL_STATUS)
            c.font = copy(ref.font)
            c.border = copy(ref.border)
            c.alignment = Alignment(
                vertical=ref.alignment.vertical or "top",
                horizontal="left",
                wrap_text=True,
            )
            c.fill = FILLS[val]

    # высоты строк
    for r, dim in src_ws.row_dimensions.items():
        if dim.height:
            dst_ws.row_dimensions[r].height = dim.height

    dst_ws.freeze_panes = src_ws.freeze_panes
    last = get_column_letter(max_col + 1) if with_state else get_column_letter(max_col)
    dst_ws.auto_filter.ref = f"A1:{last}{max_row}"


def build():
    src = load_workbook(SRC)
    wb = Workbook()
    wb.remove(wb.active)

    for name in src.sheetnames:
        s = src[name]
        d = wb.create_sheet(name)
        port_sheet(s, d, with_state=(name == TITLE))

    wb.active = 0
    wb.save(SRC)
    return SRC


if __name__ == "__main__":
    p = build()
    wb = load_workbook(p, read_only=True)
    ws = wb[TITLE]
    from collections import Counter
    hdr = [c for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    idx = hdr.index(NEW_HDR)
    cnt = Counter(r[idx] for r in ws.iter_rows(min_row=2, values_only=True))
    print(f"колонок: {len(hdr)}, строк: {ws.max_row - 1}")
    print("новая колонка на месте:", hdr[INSERT_AT - 1], "|", idx + 1)
    for k, v in cnt.most_common():
        print(f"   {v:4}  {k}")
    wb.close()
