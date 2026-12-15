# -*- coding: utf-8 -*-
"""Проверка уже заполненных артикулов МойСклад против справочника БУ.

Для каждого товара МойСклад, у которого в поле «Артикул» что-то стоит,
сверяет этот артикул с файлом БУ и ставит одно из трёх состояний:

    соответствует в БУ      артикул есть в БУ, и наименование совпадает
    есть в МС, нет в БУ     такого артикула в БУ нет вовсе
    не соответствует БУ     артикул в БУ есть, но он про другой товар;
                            рядом предлагается правильный код из БУ

Отдельно показываются товары с пустым артикулом — они вне этих трёх
состояний, но их полезно видеть.

Запуск:
    python3 проверка_артикулов.py                 # МС_Артикулы.* из папки задачи
    python3 проверка_артикулов.py выгрузка.xlsx   # любой файл явно

Результат: Проверка_артикулов.xlsx и Проверка_артикулов.csv в папке задачи.
"""
import csv
import io
import re
import sys
from pathlib import Path

from rapidfuzz import fuzz
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent.parent
BU_TXT = BASE / "БУ.txt"
OUT_XLSX = BASE / "Проверка_артикулов.xlsx"
OUT_CSV = BASE / "Проверка_артикулов.csv"

GOOD = 92.0          # с этого процента наименование считаем тем же товаром
PROPOSE_MIN = 60.0   # ниже этого не предлагаем замену, только «смотреть руками»

S_MATCH = "соответствует в БУ"
S_NO_BU = "есть в МС, нет в БУ"
S_MISMATCH = "не соответствует БУ"
S_EMPTY = "артикул не заполнен"


# ------------------------------------------------------------------ загрузка
def load_bu(path=BU_TXT):
    """Справочник БУ: список {code, name}."""
    out = []
    for line in open(path, encoding="utf-8"):
        if "\t" not in line:
            continue
        code, name = line.rstrip("\n").split("\t", 1)
        code, name = code.strip(), name.strip()
        if not code.startswith(("БП-", "00-")):
            continue
        name = re.sub(r"^\s*={3,}\s*", "", name)
        name = re.sub(r"\s+(ок|о\.к\.)\s*$", "", name, flags=re.I)
        out.append({"code": code, "name": name})
    return out


def key(code):
    """Ключ для сравнения артикулов: без регистра, пробелов и разделителей."""
    return re.sub(r"[^0-9a-zа-я]", "", str(code).lower().replace("ё", "е"))


def read_table(path):
    """Читает csv/tsv/xlsx, возвращает (заголовки, строки)."""
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = [[("" if c is None else str(c)) for c in r]
                for r in ws.iter_rows(values_only=True)]
        wb.close()
        return rows[0], rows[1:]

    raw = path.read_text(encoding="utf-8-sig", errors="replace")
    head = raw[:4096]
    delim = "\t" if head.count("\t") >= head.count(";") else ";"
    rows = list(csv.reader(io.StringIO(raw), delimiter=delim, quotechar='"'))
    rows = [[c.strip() for c in r] for r in rows]
    return rows[0], rows[1:]


def pick(headers, wanted):
    """Индекс колонки по списку возможных названий."""
    low = [h.strip().lower() for h in headers]
    for w in wanted:
        if w in low:
            return low.index(w)
    for i, h in enumerate(low):
        for w in wanted:
            if h.startswith(w):
                return i
    return None


def find_ms_file():
    for pat in ("МС_Артикулы.tsv", "МС_Артикулы.csv", "МС_Артикулы.xlsx",
                "МС_UUID.tsv", "МС_UUID.csv"):
        p = BASE / pat
        if p.exists():
            return p
    return None


# ------------------------------------------------------------------ метрика
def primary(name):
    s = re.sub(r"\{\{[^}]*\}\}", " ", str(name))
    s = s.split("///")[0]
    s = re.sub(r"^\s*\d+\s*шт\s*[-–]\s*", "", s)
    s = re.sub(r"[\s,.]*(ок|о\.к\.)\s*$", "", s, flags=re.I)
    return re.sub(r"\s+", " ", s).strip()


def norm(s):
    s = primary(s).lower().replace("ё", "е")
    s = re.sub(r"[^0-9a-zа-я]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def nums(s):
    t = re.sub(r"\([^)]*\d{4,}[^)]*\)", " ", primary(s))
    return set(re.findall(r"\d+", t.lower().replace("ё", "е")))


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
    ta, tb = set(na.split()), set(nb.split())
    if (len(tb) >= 2 and len(nb) >= 12 and tb <= ta and na.startswith(nb)) or \
       (len(ta) >= 2 and len(na) >= 12 and ta <= tb and nb.startswith(na)):
        base = max(base, 87.0)
    return round(base, 1)


def best_matches(name, bu, limit=3, skip_code=None):
    """Лучшие кандидаты БУ по наименованию товара МС."""
    scored = []
    for b in bu:
        if skip_code and b["code"] == skip_code:
            continue
        scored.append((score(name, b["name"]), b))
    scored.sort(key=lambda t: -t[0])
    return scored[:limit]


# ------------------------------------------------------------------ логика
def build(ms_path):
    bu = load_bu()
    by_key = {}
    for b in bu:
        by_key.setdefault(key(b["code"]), b)

    headers, rows = read_table(ms_path)
    i_uuid = pick(headers, ["uuid", "ид", "id"])
    i_art = pick(headers, ["артикул", "article", "sku"])
    i_code = pick(headers, ["код M", "код", "code"])
    i_name = pick(headers, ["наименование", "название", "name"])

    if i_art is None:
        raise SystemExit(
            "В файле нет колонки «Артикул».\n"
            f"Найдены колонки: {headers}\n"
            "Выгрузите товары из МойСклад вместе с артикулом."
        )
    if i_name is None:
        raise SystemExit(f"Нет колонки с наименованием. Колонки: {headers}")

    out = []
    for r in rows:
        def cell(i):
            return r[i].strip() if i is not None and i < len(r) else ""
        uuid, art, code, name = cell(i_uuid), cell(i_art), cell(i_code), cell(i_name)
        if not (uuid or name):
            continue

        rec = {
            "uuid": uuid,
            "code_ms": code,
            "name_ms": name,
            "article": art,
            "state": "",
            "name_bu": "",
            "percent": None,
            "proposed_code": "",
            "proposed_name": "",
            "proposed_percent": None,
            "note": "",
        }

        if not art:
            rec["state"] = S_EMPTY
            out.append(rec)
            continue

        hit = by_key.get(key(art))
        if hit is None:
            rec["state"] = S_NO_BU
            cand = best_matches(name, bu, limit=1)
            if cand and cand[0][0] >= PROPOSE_MIN:
                rec["proposed_code"] = cand[0][1]["code"]
                rec["proposed_name"] = cand[0][1]["name"]
                rec["proposed_percent"] = cand[0][0]
                rec["note"] = "артикула нет в БУ, код подобран по наименованию"
            else:
                rec["note"] = "артикула нет в БУ и подходящего кандидата не нашлось"
            out.append(rec)
            continue

        pct = score(name, hit["name"])
        rec["name_bu"] = hit["name"]
        rec["percent"] = pct
        if pct >= GOOD:
            rec["state"] = S_MATCH
        else:
            rec["state"] = S_MISMATCH
            cand = best_matches(name, bu, limit=1, skip_code=hit["code"])
            if cand and cand[0][0] >= PROPOSE_MIN:
                rec["proposed_code"] = cand[0][1]["code"]
                rec["proposed_name"] = cand[0][1]["name"]
                rec["proposed_percent"] = cand[0][0]
                rec["note"] = "артикул в БУ занят другим товаром"
            else:
                rec["note"] = "артикул в БУ занят, замена не подобрана"
        out.append(rec)
    return out


# ------------------------------------------------------------------ выгрузка
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
HEAD_FONT = Font(bold=True, color="FFFFFF", size=10)
FILLS = {
    S_MATCH: PatternFill("solid", fgColor="D9EAD3"),
    S_NO_BU: PatternFill("solid", fgColor="FCE5CD"),
    S_MISMATCH: PatternFill("solid", fgColor="F4CCCC"),
    S_EMPTY: PatternFill("solid", fgColor="EDEDED"),
}

COLS = [
    ("UUID", 38), ("Код МС", 10), ("Наименование МС", 52),
    ("Артикул в МС", 15), ("Состояние", 22),
    ("Наименование БУ по артикулу", 52), ("Совпадение, %", 13),
    ("Предлагаемый код БУ", 18), ("Предлагаемое наименование БУ", 52),
    ("Совпадение с предложенным, %", 20), ("Комментарий", 42),
]


def sheet(wb, title, recs, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.append([c[0] for c in COLS])
    for i, (_, w) in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center")
        c.border = BORDER
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}1"

    for r in recs:
        ws.append([r["uuid"], r["code_ms"], r["name_ms"], r["article"], r["state"],
                   r["name_bu"], r["percent"], r["proposed_code"],
                   r["proposed_name"], r["proposed_percent"], r["note"]])
        row = ws.max_row
        for c in ws[row]:
            c.border = BORDER
            c.alignment = Alignment(vertical="top",
                                    wrap_text=c.column in (3, 6, 9, 11))
            if c.column == 5:
                c.fill = FILLS.get(r["state"], FILLS[S_EMPTY])
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{ws.max_row}"
    return ws


def write_xlsx(recs, path=OUT_XLSX):
    wb = Workbook()
    counts = {}
    for r in recs:
        counts[r["state"]] = counts.get(r["state"], 0) + 1

    ws = wb.active
    ws.title = "Итог"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 12
    ws.append(["Проверка артикулов МойСклад против БУ"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(["Состояние", "Позиций"])
    for c in ws[3]:
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.border = BORDER
    for st in (S_MATCH, S_NO_BU, S_MISMATCH, S_EMPTY):
        if counts.get(st):
            ws.append([st, counts[st]])
            ws[f"A{ws.max_row}"].fill = FILLS[st]
            for c in ws[ws.max_row]:
                c.border = BORDER
    ws.append([])
    ws.append(["Всего товаров в выгрузке", len(recs)])
    ws.append(["С заполненным артикулом", sum(1 for r in recs if r["article"])])
    for r in (ws.max_row - 1, ws.max_row):
        for cell in ws[r]:
            cell.border = BORDER

    with_art = [r for r in recs if r["article"]]
    sheet(wb, "Проверка артикулов", with_art)
    bad = [r for r in with_art if r["state"] != S_MATCH]
    if bad:
        sheet(wb, "Требуют правки", bad)
    empty = [r for r in recs if not r["article"]]
    if empty:
        sheet(wb, "Без артикула", empty)

    wb.save(path)
    return counts


def write_csv(recs, path=OUT_CSV):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([c[0] for c in COLS])
        for r in recs:
            w.writerow([r["uuid"], r["code_ms"], r["name_ms"], r["article"],
                        r["state"], r["name_bu"], r["percent"],
                        r["proposed_code"], r["proposed_name"],
                        r["proposed_percent"], r["note"]])


def main():
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else find_ms_file()
    if not src or not Path(src).exists():
        raise SystemExit(
            "Не нахожу выгрузку МойСклад с колонкой «Артикул».\n"
            "Положите её в папку задачи как МС_Артикулы.xlsx или укажите путь:\n"
            "    python3 проверка_артикулов.py путь/к/выгрузке.xlsx"
        )
    recs = build(src)
    counts = write_xlsx(recs)
    write_csv(recs)

    print(f"источник: {Path(src).name}")
    print(f"товаров: {len(recs)}, с артикулом: {sum(1 for r in recs if r['article'])}")
    for st in (S_MATCH, S_NO_BU, S_MISMATCH, S_EMPTY):
        if counts.get(st):
            print(f"  {st}: {counts[st]}")
    print(f"сохранено: {OUT_XLSX.name}, {OUT_CSV.name}")


if __name__ == "__main__":
    main()
