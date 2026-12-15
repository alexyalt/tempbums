# -*- coding: utf-8 -*-
"""Вытащить диаметры и резьбы из наименований товаров.

Размер в наименованиях пишут как придётся: «32мм», «ф25», «d 3/4», «МРВ 25 1/2»,
«32*1», «1*», «2 в.н.», «PP-R32», «Муфта 50 белая».

Отсекается то, что похоже на размер, но им не является:
  * градусы углов       — «Угольник PP-R 90 25», «Угол 45 град»
  * класс давления      — «PN10», «PN 16»
  * длина в метрах      — «Шланг 1/2" 50 м», «лента ФУМ 10м»
  * количество          — «10 шт», «5 штук»
  * упаковка и остатки  — «(300/10)», «(225/5)»
"""
import re

MM = {8, 10, 16, 20, 25, 32, 40, 50, 63, 75, 110, 125}
FRAC = {"1/8": '1/8″', "1/4": '1/4″', "3/8": '3/8″',
        "1/2": '1/2″', "3/4": '3/4″'}
BIG = {"1 1/4": '1 1/4″', "1 1/2": '1 1/2″'}


def prep(s):
    s = str(s).lower().replace("ё", "е")
    s = s.replace("″", '"').replace("“", '"').replace("”", '"').replace("»", '"')

    # двойные названия: «Тройник 25 /// муфта 25 1/2» — второе это псевдоним,
    # и размер из него к делу не относится
    s = re.split(r"///|\{\{", s)[0]

    s = re.sub(r"\([^)]*\)", " ", s)                       # упаковка, остатки, пояснения
    s = re.sub(r"\b\d+\s*(шт|штук)\b", " ", s)             # количество
    s = re.sub(r"\bpn\s*-?\s*\d+\b", " ", s)               # класс давления
    s = re.sub(r"\b\d+([.,]\d+)?\s*м\b(?!м)", " ", s)      # длина в метрах
    s = re.sub(r"\b\d+\s*(мл|см|мм2|м3|л|вт)\b", " ", s)
    # давление, расход, мощность: «10-12.5 атм», «310 м3/ч», «45 вт»
    s = re.sub(r"\b\d+([.,]\d+)?\s*[-–]\s*\d+([.,]\d+)?\s*атм\b", " ", s)
    s = re.sub(r"\b\d+([.,]\d+)?\s*(атм|бар|мпа|кпа)\b", " ", s)
    s = re.sub(r"\b\d+([.,]\d+)?\s*м3\s*/\s*ч\b", " ", s)
    s = re.sub(r"\b\d+([.,]\d+)?\s*к?вт\b", " ", s)

    # градусы углов: «угол 90», «угольник 90», «отвод 45»
    s = re.sub(r"\b(угол\w*|отвод\w*|угольник\w*)\s*(на\s*)?(90|45)\b", r"\1", s)
    s = re.sub(r"\b(90|45)\s*(град\w*|гр)\b", " ", s)
    s = s.replace("°", " ")

    s = re.sub(r"\b\d{1,2}/\d{2,3}\b(?!\s*\")", " ", s)    # остатки 225/5
    s = re.sub(r"(\d)\s*\*", r'\1"', s)   # «1*» это 1 дюйм
    s = s.replace("мм/", "мм ")
    s = s.replace("*", " ").replace("х", " ").replace("×", " ")
    s = re.sub(r"[^0-9a-zа-я/\"\- ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def sizes(name):
    s = prep(name)
    mm, inch = set(), set()

    # «1 1/4» и «1 1/2»: слева не должно быть дроби, иначе в «1/2 1/4»
    # второе «1/4» склеится с предыдущим «2» и оба размера пропадут
    big = r"(?<![\d/])\b([12])\s+([135])/([248])\b"
    for m in re.finditer(big, s):
        k = f"{m.group(1)} {m.group(2)}/{m.group(3)}"
        if k in BIG:
            inch.add(BIG[k])
    rest = re.sub(big, " ", s)

    for m in re.finditer(r"(?<![\d/])(\d)/(\d)(?![\d/])", rest):
        k = f"{m.group(1)}/{m.group(2)}"
        if k in FRAC:
            inch.add(FRAC[k])

    for m in re.finditer(r"(?<![\d/])(\d{2,3})\s*мм\b", s):
        if int(m.group(1)) in MM:
            mm.add(int(m.group(1)))

    for m in re.finditer(r"(?:pp-?r|ппр|пнд|str|hdpe|d|ф)\s*-?\s*(\d{2})\b(?![/\"])", s):
        if int(m.group(1)) in MM:
            mm.add(int(m.group(1)))

    for m in re.finditer(r"(?<![\d/.])([1-4])\s*\"", s):
        inch.add(f"{m.group(1)}″")
    for m in re.finditer(r"\b[dнф]\s*([1-4])\b(?![/\"\d])", s):
        inch.add(f"{m.group(1)}″")
    for m in re.finditer(r"(?<![\d/])\b([12])\s*(?:в\s*\.?\s*н|н\s*\.?\s*р|в\s*\.?\s*р)\b", s):
        inch.add(f"{m.group(1)}″")

    for m in re.finditer(r"(?<![0-9a-zа-я/.\-])(\d{2,3})(?![0-9/\"\-])", s):
        v = int(m.group(1))
        if v in MM:
            mm.add(v)
    return mm, inch


def label(mm, inch):
    mmp = f"{min(mm)} мм" if mm else ""
    ip = " / ".join(sorted(inch, key=lambda x: (-len(x), x)))
    if mmp and ip:
        return f"{mmp} / {ip}"
    return mmp or ip
