#!/usr/bin/env python3
"""Сквозная проверка приложения по HTTP: то, что видит пользователь.

    python3 scripts/verify.py [--big путь.xlsx]

Поднимает настоящий сервер (ThreadingHTTPServer) на временном файле со стилями,
прогоняет все операции и проверяет результат чтением файла через openpyxl.
С `--big` дополнительно меряет холодное открытие реального отчёта.
Печатает PASS/FAIL по каждому пункту; код возврата 1, если хоть один FAIL.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import openpyxl  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402

from app import server  # noqa: E402

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> bool:
    RESULTS.append((name, bool(ok), detail))
    print(("PASS  " if ok else "FAIL  ") + name + (f"  — {detail}" if detail else ""))
    return bool(ok)


def make_book(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Данные"
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "Товар", "Цена", "Дата", "Итог"
    for r in range(2, 42):
        ws.cell(row=r, column=1, value=f"Товар {r - 1}")
        ws.cell(row=r, column=2, value=100 * (r - 1))
        c = ws.cell(row=r, column=3, value=dt.date(2026, 11, 1) + dt.timedelta(days=r))
        c.number_format = "yyyy-mm-dd"
    ws["D2"] = "=B2*2"
    ws["A2"].font = Font(bold=True, color="FF0000")
    ws["A2"].fill = PatternFill("solid", fgColor="FFFF00")
    ws.column_dimensions["A"].width = 30
    ws.merge_cells("E1:F1")
    ws["E1"] = "объединено"
    ws["E1"].alignment = Alignment(horizontal="center")
    wb.save(path)


def start_http() -> str:
    """HTTP поверх уже открытого документа (открытие меряем отдельно)."""
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return f"http://127.0.0.1:{srv.server_address[1]}"


def wait_ready(limit: float = 60.0) -> float:
    t0 = time.perf_counter()
    while server.STATE.get("loading") and time.perf_counter() - t0 < limit:
        time.sleep(0.02)
    return time.perf_counter() - t0


def get(base: str, path: str, **params) -> dict:
    url = base + path + ("?" + urllib.parse.urlencode(params) if params else "")
    try:
        with urllib.request.urlopen(url, timeout=60) as r:
            body = r.read().decode("utf-8-sig")
    except urllib.error.HTTPError as e:
        return {"error": e.read().decode("utf-8", "replace"), "status": e.code}
    try:
        return json.loads(body)
    except json.JSONDecodeError:
        return {"raw": body}


def post(base: str, path: str, payload: dict) -> dict:
    req = urllib.request.Request(base + path, data=json.dumps(payload).encode(),
                                 headers={"Content-Type": "application/json"}, method="POST")
    with urllib.request.urlopen(req, timeout=120) as r:
        return json.loads(r.read().decode())


def sheet_name(base: str) -> str:
    return get(base, "/api/meta")["sheets"][0]["name"]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--big", default="", help="реальный xlsx для замера холодного открытия")
    args = ap.parse_args()

    tmp = Path(tempfile.mkdtemp())
    book = tmp / "book.xlsx"
    make_book(book)

    # ---------- открытие и метаданные
    t0 = time.perf_counter()
    server.open_document(str(book))
    preview_ms = (time.perf_counter() - t0) * 1000
    meta = server.doc().meta()
    check("открытие даёт предпросмотр сразу", meta.get("preview") is True, f"{preview_ms:.0f} мс")
    load_s = wait_ready()
    base = start_http()
    meta = get(base, "/api/meta")
    check("полная загрузка завершается", meta["preview"] is False and meta["sheets"][0]["rows"] == 40,
          f"{load_s:.2f} с")
    name = sheet_name(base)

    # ---------- чтение, фильтр, сортировка
    page = get(base, "/api/rows", sheet=name, offset=0, limit=10)
    check("страница строк", len(page["rows"]) == 10 and page["total"] == 40)
    check("суммы по числовой колонке", abs(page["sums"].get("Цена", 0) - sum(100 * i for i in range(1, 41))) < 1e-6)

    filtered = get(base, "/api/rows", sheet=name, offset=0, limit=100,
                   f=json.dumps({"Товар": {"op": "in", "v": ["Товар 1", "Товар 2"]}}))
    check("фильтр по значениям", filtered["total"] == 2, f"осталось {filtered['total']}")

    multi = get(base, "/api/rows", sheet=name, offset=0, limit=100,
                sorts=json.dumps([{"col": "Дата", "dir": "desc"}, {"col": "Цена", "dir": "asc"}]))
    dates = [r[2] for r in multi["rows"]]
    check("мультисорт применяется", dates == sorted(dates, reverse=True))

    distinct = get(base, "/api/distinct", sheet=name, col="Товар")
    check("список уникальных", distinct.get("total") == 40)

    # ---------- правка, отмена, повтор
    edit = post(base, "/api/edit", {"sheet": name, "row": 0, "col": 1, "value": 777})
    check("правка ячейки", edit["value"] == 777 and edit["dirty"] is True)
    post(base, "/api/undo", {})
    check("отмена правки", get(base, "/api/rows", sheet=name, offset=0, limit=1)["rows"][0][1] == 100)
    post(base, "/api/redo", {})
    check("повтор правки", get(base, "/api/rows", sheet=name, offset=0, limit=1)["rows"][0][1] == 777)
    post(base, "/api/undo", {})

    # ---------- замена: текст, число, лимиты
    text_res = post(base, "/api/replace", {"sheet": name, "find": "Товар 40", "replace": "Изделие"})
    check("замена текста", text_res["changed"] == 1)
    num_res = post(base, "/api/replace", {"sheet": name, "find": "300", "replace": "350"})
    check("замена числа по значению", num_res["changed"] == 1)
    skipped = post(base, "/api/replace", {"sheet": name, "find": "400", "replace": "много"})
    check("число не портится текстовой заменой", skipped["changed"] == 0 and skipped["skipped"] == 1)
    dates_res = post(base, "/api/replace", {"sheet": name, "find": "2026", "replace": "2027"})
    check("даты не переписываются", dates_res["changed"] == 0)
    same = post(base, "/api/replace", {"sheet": name, "find": "777", "replace": "777"})
    check("искать=заменять распознаётся", same["same"] is True)
    post(base, "/api/undo", {})
    post(base, "/api/undo", {})
    post(base, "/api/undo", {})

    # ---------- форматы чисел в файл
    saved = tmp / "saved.xlsx"
    shutil.copy(book, saved)
    post(base, "/api/save", {"path": str(saved), "formats": {name: {"Цена": "money"}}})
    wb = openpyxl.load_workbook(saved)
    ws = wb["Данные"]
    check("формат числа записан в файл", "₽" in ws["B2"].number_format, ws["B2"].number_format)
    fill = ws["A2"].fill.fgColor.rgb or ""
    check("жирный и заливка сохранены", ws["A2"].font.bold is True and "FFFF00" in fill, fill)
    check("ширина столбца сохранена", abs((ws.column_dimensions["A"].width or 0) - 30) < 0.6)
    check("объединение сохранено", "E1:F1" in [str(r) for r in ws.merged_cells.ranges])
    check("формула осталась формулой", str(ws["D2"].value).startswith("="))
    wb.close()

    # ---------- структурные правки и полная перезапись
    post(base, "/api/insert-rows", {"sheet": name, "at": 0, "count": 2})
    post(base, "/api/delete-cols", {"sheet": name, "at": 3, "count": 1})
    meta2 = get(base, "/api/meta")
    check("строки/столбцы меняются", meta2["sheets"][0]["rows"] == 42 and len(meta2["sheets"][0]["cols"]) == 4,
          f"{meta2['sheets'][0]['rows']} строк, {len(meta2['sheets'][0]['cols'])} колонок")
    rewritten = tmp / "rewritten.xlsx"
    post(base, "/api/save", {"path": str(rewritten)})
    wb = openpyxl.load_workbook(rewritten)
    ws = wb["Данные"]
    check("полная перезапись даёт таблицу", ws.max_row >= 40 and ws.cell(row=1, column=1).value == "Товар")
    wb.close()

    # ---------- экспорт и локальный вопрос
    csv = get(base, "/api/export", sheet=name, format="csv")
    check("экспорт CSV", len(csv.get("raw", "").splitlines()) >= 40)
    lite = post(base, "/api/ask-lite", {"sheet": name, "question": "сумма по столбцу Цена"})
    check("вопрос без модели", lite.get("mode") == "rules" and lite.get("value") is not None,
          str(lite.get("value")))

    # ---------- CSV с точкой с запятой и запятой в числах
    csv_src = tmp / "data.csv"
    csv_src.write_text("Товар;Цена\nКрем;1 234,5\nТонik;890\n", encoding="utf-8")
    server.open_document(str(csv_src))
    wait_ready()
    csv_meta = get(base, "/api/meta")
    csv_rows = get(base, "/api/rows", sheet=csv_meta["sheets"][0]["name"], offset=0, limit=5)
    check("CSV: разделитель и десятичная запятая", csv_meta["sheets"][0]["rows"] == 2,
          f"{csv_meta['sheets'][0]['rows']} строк")
    kinds = csv_rows.get("kind", {})
    check("CSV: цена распознана числом", kinds.get("Цена") == "num", str(kinds))

    # ---------- .bak при сохранении
    server.open_document(str(book))
    wait_ready()
    base2 = start_http()
    name2 = sheet_name(base2)
    post(base2, "/api/edit", {"sheet": name2, "row": 0, "col": 0, "value": "Бэкап"})
    target = tmp / "with_bak.xlsx"
    shutil.copy(book, target)
    post(base2, "/api/save", {"path": str(target)})
    check("резервная копия .bak создаётся", Path(str(target) + ".bak").exists())

    # ---------- ошибки не роняют сервер
    bad = get(base, "/api/rows", sheet="Нет такого", offset=0, limit=1)
    check("несуществующий лист — ошибка, не падение", "error" in bad)

    # ---------- интерфейс отдаётся
    for asset in ("/", "/app.js", "/style.css"):
        with urllib.request.urlopen(base + asset, timeout=20) as r:
            ok = r.status == 200 and len(r.read()) > 500
        check(f"статика {asset}", ok)

    # ---------- холодное открытие реального файла
    if args.big and Path(args.big).exists():
        big = tmp / "big.xlsx"
        shutil.copy(args.big, big)
        t0 = time.perf_counter()
        server.open_document(str(big))
        first_ms = (time.perf_counter() - t0) * 1000
        took = wait_ready()
        rows = server.doc().sheets[0].nrows
        check("реальный файл: первая картинка", first_ms < 1500, f"{first_ms:.0f} мс, {rows} строк")
        check("реальный файл: полная загрузка", took < 12, f"{took:.2f} с")

    failed = [r for r in RESULTS if not r[1]]
    print(f"\n{len(RESULTS) - len(failed)}/{len(RESULTS)} проверок пройдено"
          + (f", провалов: {len(failed)}" if failed else ""))
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
