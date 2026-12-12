#!/usr/bin/env python3
"""Нагрузочная проверка: 200 операций, параллельные запросы, битые входы.

    python3 scripts/soak.py --file путь.xlsx --ops 200

Меряет память и задержки, проверяет, что сервер жив после ошибок и что
параллельные чтения не портят данные.
"""
from __future__ import annotations

import argparse
import json
import random
import shutil
import statistics
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from app import server  # noqa: E402


def rss_mb() -> float:
    import os
    import subprocess

    out = subprocess.check_output(["ps", "-o", "rss=", "-p", str(os.getpid())]).decode().strip()
    return int(out) / 1024


def get(base: str, path: str, **params) -> dict:
    url = base + path + ("?" + urllib.parse.urlencode(params) if params else "")
    t0 = time.perf_counter()
    try:
        with urllib.request.urlopen(url, timeout=60) as r:
            body = r.read().decode("utf-8-sig")
        code = r.status
    except urllib.error.HTTPError as e:
        body, code = e.read().decode("utf-8", "replace"), e.code
    dt = (time.perf_counter() - t0) * 1000
    try:
        return {"body": json.loads(body), "ms": dt, "code": code}
    except json.JSONDecodeError:
        return {"body": {"raw": body}, "ms": dt, "code": code}


def post(base: str, path: str, payload: dict) -> dict:
    req = urllib.request.Request(base + path, data=json.dumps(payload).encode(),
                                 headers={"Content-Type": "application/json"}, method="POST")
    t0 = time.perf_counter()
    try:
        with urllib.request.urlopen(req, timeout=120) as r:
            return {"body": json.loads(r.read().decode()), "ms": (time.perf_counter() - t0) * 1000,
                    "code": r.status}
    except urllib.error.HTTPError as e:
        return {"body": {"error": e.read().decode("utf-8", "replace")}, "ms": 0, "code": e.code}


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", required=True)
    ap.add_argument("--ops", type=int, default=200)
    ap.add_argument("--parallel", type=int, default=20)
    args = ap.parse_args()

    tmp = Path(tempfile.mkdtemp())
    src = tmp / "data.xlsx"
    shutil.copy(args.file, src)

    server.open_document(str(src))
    t0 = time.perf_counter()
    while server.STATE.get("loading") and time.perf_counter() - t0 < 60:
        time.sleep(0.02)
    load_s = time.perf_counter() - t0
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    sheet = get(base, "/api/meta")["body"]["sheets"][0]["name"]
    cols = [c["name"] for c in get(base, "/api/meta")["body"]["sheets"][0]["cols"]]
    numeric = [c["name"] for c in get(base, "/api/meta")["body"]["sheets"][0]["cols"] if c["kind"] == "num"]

    rss0 = rss_mb()
    lat: list[float] = []
    rnd = random.Random(11)
    print(f"загрузка {load_s:.2f} с, RSS {rss0:.0f} МБ, строк {server.doc().sheets[0].nrows}")

    for i in range(args.ops):
        kind = i % 6
        if kind == 0:
            col = rnd.choice(cols)
            res = get(base, "/api/rows", sheet=sheet, offset=0, limit=100,
                      sorts=json.dumps([{"col": col, "dir": "desc"}]))
        elif kind == 1:
            col = rnd.choice(numeric or cols)
            res = get(base, "/api/rows", sheet=sheet, offset=0, limit=50,
                      f=json.dumps({col: {"op": "between", "v": [0, 5000]}}))
        elif kind == 2:
            res = get(base, "/api/rows", sheet=sheet, offset=rnd.randrange(0, 1000), limit=100)
        elif kind == 3:
            res = get(base, "/api/distinct", sheet=sheet, col=rnd.choice(cols))
        elif kind == 4:
            res = post(base, "/api/edit", {"sheet": sheet, "row": rnd.randrange(0, 50),
                                           "col": 0, "value": f"правка {i}"})
            post(base, "/api/undo", {})
        else:
            res = post(base, "/api/ask-lite", {"sheet": sheet, "question": "сколько строк"})
        lat.append(res["ms"])
        if res.get("code", 200) >= 500:
            print("ошибка на операции", i, res["body"])
            return 1

    rss1 = rss_mb()
    lat.sort()
    p95 = lat[int(len(lat) * 0.95)] if lat else 0
    print(f"{args.ops} операций: медиана {statistics.median(lat):.0f} мс, p95 {p95:.0f} мс, "
          f"максимум {max(lat):.0f} мс, RSS {rss1:.0f} МБ (+{rss1 - rss0:.0f})")

    # ---------- параллельные чтения
    errors: list[str] = []
    totals: list[int] = []

    def worker(n: int) -> None:
        for _ in range(5):
            r = get(base, "/api/rows", sheet=sheet, offset=n * 7, limit=100)
            if r["code"] != 200:
                errors.append(str(r["body"])[:120])
            totals.append(r["body"].get("total", -1))

    threads = [threading.Thread(target=worker, args=(i,)) for i in range(args.parallel)]
    t0 = time.perf_counter()
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    dt = (time.perf_counter() - t0) * 1000
    ok = not errors and len(set(totals)) == 1
    print(f"параллельно {args.parallel}×5 запросов: {dt:.0f} мс, ошибок {len(errors)}, "
          f"одинаковый total: {len(set(totals)) == 1}")

    # ---------- битые входы
    cases = {
        "нет файла": lambda: post(base, "/api/open", {"path": str(tmp / "нет.xlsx")}),
        "не xlsx": lambda: post(base, "/api/open", {"path": str(write_text(tmp / "note.txt"))}),
        "битый xlsx": lambda: post(base, "/api/open", {"path": str(break_file(tmp))}),
        "плохой лист": lambda: get(base, "/api/rows", sheet="Нет такого", offset=0, limit=1),
    }
    for label, call in cases.items():
        r = call()
        print(f"{label}: код {r['code']}, ответ {str(r['body'])[:60]}")

    alive = get(base, "/api/meta")
    print("сервер жив после ошибок:", alive["code"] == 200)
    return 0 if ok and alive["code"] == 200 else 1


def write_text(path: Path) -> Path:
    path.write_text("просто текст", encoding="utf-8")
    return path


def break_file(tmp: Path) -> Path:
    good = tmp / "data.xlsx"
    bad = tmp / "broken.xlsx"
    data = good.read_bytes()[: 1024 * 200]
    bad.write_bytes(data)
    return bad


if __name__ == "__main__":
    raise SystemExit(main())
