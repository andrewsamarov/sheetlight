#!/usr/bin/env python3
"""Бенчмарк: генерация синтетического xlsx и замеры на нём.

    python3 scripts/bench.py --rows 100000 --cols 12
    python3 scripts/bench.py --rows 1000000 --keep

Печатает таблицу: разбор, фильтр (холодный/тёплый), сортировка, сохранение, RSS.
"""
from __future__ import annotations

import argparse
import json
import random
import resource
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import xlsxwriter  # noqa: E402

from app import query  # noqa: E402
from app.store import Document  # noqa: E402

BRANDS = [f"Бренд {i}" for i in range(5)]
CATS = [f"Категория {i}" for i in range(12)]
HEAD = ["№", "Бренд", "Категория", "Цена", "Кол-во", "Дата", "Название", "Баркод", "Склад", "Статус"]


def make_workbook(path: Path, rows: int, cols: int, seed: int = 7) -> None:
    rnd = random.Random(seed)
    wb = xlsxwriter.Workbook(str(path), {"constant_memory": True})
    ws = wb.add_worksheet("Данные")
    header = (HEAD + [f"Колонка {i}" for i in range(len(HEAD), cols)])[:cols]
    ws.write_row(0, 0, header)
    for i in range(rows):
        row = [i + 1, rnd.choice(BRANDS), rnd.choice(CATS),
               round(rnd.uniform(0, 5000), 2), rnd.randint(0, 5),
               f"2026-11-{rnd.randint(1, 28):02d}",
               f"Товар номер {i}", 4600000000000 + i, rnd.choice(["Казань", "Москва", "Тула"]),
               rnd.choice(["Продажа", "Возврат"])]
        row += [rnd.randint(0, 100) for _ in range(len(HEAD), cols)]
        ws.write_row(i + 1, 0, row)
    wb.close()


def make_csv(path: Path, rows: int, cols: int, seed: int = 7) -> None:
    import csv

    rnd = random.Random(seed)
    header = (HEAD + [f"Колонка {i}" for i in range(len(HEAD), cols)])[:cols]
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(header)
        for i in range(rows):
            row = [i + 1, rnd.choice(BRANDS), rnd.choice(CATS),
                   round(rnd.uniform(0, 5000), 2), rnd.randint(0, 5),
                   f"2026-11-{rnd.randint(1, 28):02d}",
                   f"Товар номер {i}", 4600000000000 + i, rnd.choice(["Казань", "Москва", "Тула"]),
                   rnd.choice(["Продажа", "Возврат"])]
            row += [rnd.randint(0, 100) for _ in range(len(HEAD), cols)]
            w.writerow(row)


def rss_mb() -> float:
    return resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / (1024 * 1024)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", type=int, default=100_000)
    ap.add_argument("--cols", type=int, default=10)
    ap.add_argument("--workdir", default=None, help="каталог для файлов (по умолчанию временный)")
    ap.add_argument("--keep", action="store_true", help="не удалять файлы после прогона")
    ap.add_argument("--format", choices=["xlsx", "csv"], default="xlsx")
    a = ap.parse_args()

    work = Path(a.workdir) if a.workdir else Path(tempfile.mkdtemp(prefix="bench-"))
    work.mkdir(parents=True, exist_ok=True)
    src = work / f"synthetic_{a.rows}x{a.cols}.{a.format}"

    t0 = time.time()
    if not src.exists():
        if a.format == "csv":
            make_csv(src, a.rows, a.cols)
        else:
            make_workbook(src, a.rows, a.cols)
    gen = time.time() - t0

    result = {"rows": a.rows, "cols": a.cols, "format": a.format,
              "file_mb": round(src.stat().st_size / 1e6, 1),
              "generate_s": round(gen, 1)}

    t = time.time()
    doc = Document.open(src)
    result["ingest_s"] = round(time.time() - t, 2)

    sheet = doc.sheets[0]
    result["rows_loaded"] = sheet.nrows

    filt = {"Бренд": {"op": "in", "v": [BRANDS[1]]}}
    t = time.time()
    table = query.apply_filters(sheet, filt)
    result["filter_cold_ms"] = round((time.time() - t) * 1000, 1)
    result["filter_rows"] = table.num_rows

    warm = []
    for _ in range(5):
        t = time.time()
        query.apply_filters(sheet, filt)
        warm.append((time.time() - t) * 1000)
    result["filter_warm_ms"] = round(sorted(warm)[2], 1)

    t = time.time()
    query.sort_table(table, "Цена", "desc")
    result["sort_ms"] = round((time.time() - t) * 1000, 1)

    kinds = {name: sheet.kinds[i] for i, name in enumerate(sheet.column_names)}
    t = time.time()
    query.sums(table, kinds)
    result["sums_ms"] = round((time.time() - t) * 1000, 1)

    t = time.time()
    out = work / ("saved.csv" if a.format == "csv" else "saved.xlsx")
    doc.edit(sheet.name, 0, 3, "1 234,56")
    doc.save(out)
    result["save_s"] = round(time.time() - t, 1)
    result["saved_mb"] = round(out.stat().st_size / 1e6, 1)

    result["rss_mb"] = round(rss_mb(), 0)
    print(json.dumps(result, ensure_ascii=False, indent=2))

    if not a.keep:
        for f in (src, out, out.with_suffix(".xlsx.bak")):
            f.unlink(missing_ok=True)
        try:
            work.rmdir()
        except OSError:
            pass


if __name__ == "__main__":
    main()