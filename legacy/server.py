#!/usr/bin/env python3
"""Локальный просмотрщик больших xlsx/parquet-отчётов.

  python3 server.py <file.xlsx|file.parquet> [--port 8767] [--open]

Бэкенд: pyarrow (фильтры/сортировка по столбцам), фронтенд — index.html.
"""
import sys, os, json, csv, io, threading, argparse, subprocess, webbrowser, time
from pathlib import Path
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, unquote

import pyarrow as pa
import pyarrow.parquet as pq
import pyarrow.compute as pc

ROOT = Path(__file__).parent
DATA = ROOT / "data"
LOCK = threading.Lock()

STATE = {"table": None, "meta": None, "key": None, "cache": {}, "cache_order": []}


def load(path: str):
    p = Path(path).expanduser().resolve()
    if p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
        out = subprocess.run([sys.executable, str(ROOT / "ingest.py"), str(p)],
                             capture_output=True, text=True)
        if out.returncode != 0:
            raise SystemExit(out.stderr or out.stdout)
        info = json.loads(out.stdout.strip().splitlines()[-1])
        pq_path, meta_path = info["parquet"], info["meta"]
    else:
        pq_path = str(p)
        meta_path = str(p.with_suffix(".json"))
    meta = json.loads(Path(meta_path).read_text())
    STATE["table"] = pq.read_table(pq_path)
    STATE["meta"] = meta
    STATE["key"] = Path(pq_path).stem
    return meta


def colnames():
    return [c["name"] for c in STATE["meta"]["cols"]]


def build_mask(table, filters, q):
    masks = []
    names = colnames()
    for idx_s, f in filters.items():
        i = int(idx_s)
        if i < 0 or i >= len(names):
            continue
        col = table.column(names[i])
        op, v = f.get("op"), f.get("v")
        if v is None or v == "" or (isinstance(v, list) and all(x in (None, "") for x in v)):
            continue
        is_num = pa.types.is_integer(col.type) or pa.types.is_floating(col.type)
        if op == "contains":
            s = col if pa.types.is_string(col.type) else pc.cast(col, pa.string())
            masks.append(pc.match_substring(s, str(v), ignore_case=True))
        elif op == "eq":
            if is_num:
                try:
                    masks.append(pc.equal(col, float(str(v).replace(",", "."))))
                except ValueError:
                    pass
            else:
                masks.append(pc.equal(pc.cast(col, pa.string()), str(v)))
        elif op in ("gt", "gte", "lt", "lte") and is_num:
            try:
                x = float(str(v).replace(",", "."))
            except ValueError:
                continue
            fn = {"gt": pc.greater, "gte": pc.greater_equal, "lt": pc.less, "lte": pc.less_equal}[op]
            masks.append(fn(col, x))
        elif op == "between":
            lo, hi = (v + [None, None])[:2] if isinstance(v, list) else (None, None)
            try:
                if lo not in (None, ""):
                    masks.append(pc.greater_equal(col, float(str(lo).replace(",", "."))))
                if hi not in (None, ""):
                    masks.append(pc.less_equal(col, float(str(hi).replace(",", "."))))
            except ValueError:
                pass
        elif op == "range":  # текстовый/датовый диапазон, лексикографически
            lo, hi = (v + [None, None])[:2] if isinstance(v, list) else (None, None)
            s = pc.cast(col, pa.string())
            if lo not in (None, ""):
                masks.append(pc.greater_equal(s, str(lo)))
            if hi not in (None, ""):
                masks.append(pc.less_equal(s, str(hi)))
    if q:
        sub = []
        for name in names:
            col = table.column(name)
            if pa.types.is_string(col.type):
                sub.append(pc.fill_null(pc.match_substring(col, q, ignore_case=True), False))
        if sub:
            m = sub[0]
            for x in sub[1:]:
                m = pc.or_(m, x)
            masks.append(m)
    if not masks:
        return None
    m = masks[0]
    for x in masks[1:]:
        m = pc.and_(m, x)
    return pc.fill_null(m, False)


def query(sort_idx, sort_dir, filters, q):
    key = json.dumps({"s": sort_idx, "d": sort_dir, "f": filters, "q": q}, sort_keys=True)
    with LOCK:
        if key in STATE["cache"]:
            return STATE["cache"][key]
    table = STATE["table"]
    names = colnames()
    mask = build_mask(table, filters, q)
    t = table.filter(mask) if mask is not None else table
    if sort_idx is not None and 0 <= sort_idx < len(names):
        ind = pc.sort_indices(t, sort_keys=[(names[sort_idx], "ascending" if sort_dir != "desc" else "descending")],
                              null_placement="at_end")
        t = t.take(ind)
    sums = {}
    for i, c in enumerate(STATE["meta"]["cols"]):
        if c["kind"] == "num":
            col = t.column(c["name"])
            try:
                v = pc.sum(col).as_py()
            except Exception:
                v = None
            sums[i] = v
    res = {"table": t, "sums": sums, "total": t.num_rows}
    with LOCK:
        STATE["cache"][key] = res
        STATE["cache_order"].append(key)
        while len(STATE["cache_order"]) > 12:
            old = STATE["cache_order"].pop(0)
            STATE["cache"].pop(old, None)
    return res


def fmt_row(row):
    out = []
    for v in row:
        if v is None:
            out.append(None)
        elif isinstance(v, (int, float)) and not isinstance(v, bool):
            out.append(v)
        else:
            out.append(str(v))
    return out


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def _send(self, code, body: bytes, ctype="application/json; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        u = urlparse(self.path)
        qs = parse_qs(u.query)
        if u.path in ("/", "/index.html"):
            body = (ROOT / "index.html").read_bytes()
            return self._send(200, body, "text/html; charset=utf-8")
        if u.path == "/api/meta":
            meta = dict(STATE["meta"])
            meta["key"] = STATE["key"]
            return self._send(200, json.dumps(meta, ensure_ascii=False).encode())
        if u.path == "/api/rows":
            filters = json.loads(qs.get("f", ["{}"])[0] or "{}")
            q = qs.get("q", [""])[0]
            sort_idx = qs.get("sort", [""])[0]
            sort_idx = int(sort_idx) if sort_idx != "" else None
            sort_dir = qs.get("dir", ["asc"])[0]
            offset = int(qs.get("offset", ["0"])[0])
            limit = min(500, int(qs.get("limit", ["100"])[0]))
            res = query(sort_idx, sort_dir, filters, q)
            t = res["table"]
            chunk = t.slice(offset, limit)
            names = colnames()
            rows = [fmt_row(r) for r in zip(*[chunk.column(n).to_pylist() for n in names])]
            body = json.dumps({"total": res["total"], "offset": offset, "rows": rows,
                               "sums": res["sums"]}, ensure_ascii=False)
            return self._send(200, body.encode())
        if u.path == "/api/export.csv":
            filters = json.loads(qs.get("f", ["{}"])[0] or "{}")
            q = qs.get("q", [""])[0]
            sort_idx = qs.get("sort", [""])[0]
            sort_idx = int(sort_idx) if sort_idx != "" else None
            res = query(sort_idx, qs.get("dir", ["asc"])[0], filters, q)
            names = colnames()
            buf = io.StringIO()
            w = csv.writer(buf, delimiter="\t", lineterminator="\n")
            w.writerow(names)
            for r in zip(*[res["table"].column(n).to_pylist() for n in names]):
                w.writerow(["" if v is None else v for v in r])
            data = ("\ufeff" + buf.getvalue()).encode("utf-8")
            return self._send(200, data, "text/tab-separated-values; charset=utf-8",
                              {"Content-Disposition": 'attachment; filename="export.tsv"'})
        self._send(404, b'{"error":"not found"}')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--port", type=int, default=8767)
    ap.add_argument("--open", action="store_true")
    a = ap.parse_args()
    meta = load(a.file)
    print(f"loaded: {meta['source']}  rows={meta['rows']} cols={len(meta['cols'])}")
    port = a.port
    srv = None
    for _ in range(30):
        try:
            srv = ThreadingHTTPServer(("127.0.0.1", port), Handler)
            break
        except OSError:
            port += 1
    if srv is None:
        raise SystemExit("no free port")
    url = f"http://127.0.0.1:{port}/"
    print("serving", url)
    if a.open:
        webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
