#!/usr/bin/env python3
"""xlsx -> parquet + meta.json (быстрый локальный просмотр больших отчётов).

Usage: python3 ingest.py file.xlsx [outdir]
"""
import sys, os, json, re, time, hashlib, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2})?)?$")


def cache_key(path: Path) -> str:
    st = path.stat()
    h = hashlib.sha1(f"{path.resolve()}|{st.st_size}|{st.st_mtime_ns}".encode()).hexdigest()[:12]
    stem = re.sub(r"[^A-Za-z0-9_-]+", "_", path.stem)[:40]
    return f"{stem}_{h}"


def norm(v):
    if v is None:
        return None
    if isinstance(v, datetime.datetime):
        return v.date().isoformat()
    if isinstance(v, datetime.date):
        return v.isoformat()
    if isinstance(v, str):
        v = v.strip()
        return v if v else None
    return v


def main(src: str, outdir: str = None):
    p = Path(src).expanduser().resolve()
    out = Path(outdir or Path(__file__).parent / "data").expanduser()
    out.mkdir(parents=True, exist_ok=True)
    key = cache_key(p)
    pq = out / f"{key}.parquet"
    meta_path = out / f"{key}.json"
    if pq.exists() and meta_path.exists():
        print(json.dumps({"cached": True, "parquet": str(pq), "meta": str(meta_path), "key": key}))
        return

    t0 = time.time()
    try:
        df_all = pd.read_excel(p, sheet_name=0, header=None, engine="calamine", dtype=object)
        rows_iter = df_all.itertuples(index=False, name=None)
        header_raw = list(next(rows_iter))
        data_iter = rows_iter
    except Exception:
        wb = load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        it = ws.iter_rows(values_only=True)
        header_raw = list(next(it))
        data_iter = it
    while header_raw and all(c is None or str(c).strip() == "" for c in header_raw):
        header_raw = list(next(data_iter))
    header = []
    seen = {}
    for i, h in enumerate(header_raw):
        name = str(h).strip() if h is not None and str(h).strip() else f"col_{i+1}"
        if name in seen:
            seen[name] += 1
            name = f"{name} ({seen[name]})"
        else:
            seen[name] = 0
        header.append(name)
    ncols = len(header)

    cols = [[] for _ in range(ncols)]
    nrows = 0
    for row in data_iter:
        nrows += 1
        row = tuple(row[:ncols]) + (None,) * max(0, ncols - len(row))
        for i in range(ncols):
            cols[i].append(norm(row[i]))
    try:
        wb.close()
    except Exception:
        pass

    df = pd.DataFrame({header[i]: cols[i] for i in range(ncols)})

    # типизация
    meta_cols = []
    for name in df.columns:
        s = df[name]
        nonnull = s.dropna()
        n = len(nonnull)
        kind, out_s = "text", s
        num = pd.to_numeric(nonnull, errors="coerce")
        if n and num.notna().mean() >= 0.98:
            if (num.dropna() % 1 == 0).all():
                out_s = pd.to_numeric(s, errors="coerce").astype("Int64")
            else:
                out_s = pd.to_numeric(s, errors="coerce").astype("float64")
            kind = "num"
        elif n and nonnull.astype(str).str.match(DATE_RE).mean() >= 0.98:
            out_s = s.astype(str).str.slice(0, 10).where(s.notna(), None)
            kind = "date"
        else:
            out_s = s.astype(str).where(s.notna(), None)
        df[name] = out_s
        d = {"name": name, "kind": kind, "nonnull": int(n)}
        if kind == "num":
            v = pd.to_numeric(nonnull, errors="coerce").dropna()
            if len(v):
                d["min"], d["max"] = float(v.min()), float(v.max())
                d["sum"] = float(v.sum())
        elif kind == "date":
            v = nonnull.astype(str)
            d["min"], d["max"] = str(v.min()), str(v.max())
        else:
            vc = nonnull.astype(str).value_counts()
            d["distinct"] = int(len(vc))
            if len(vc) <= 40:
                d["top"] = [str(x) for x in vc.index[:40]]
        meta_cols.append(d)

    df.to_parquet(pq, index=False, compression="zstd")
    meta = {
        "source": str(p),
        "rows": nrows,
        "cols": meta_cols,
        "sheet": "Sheet1",
        "ingest_sec": round(time.time() - t0, 1),
    }
    meta_path.write_text(json.dumps(meta, ensure_ascii=False))
    print(json.dumps({"cached": False, "parquet": str(pq), "meta": str(meta_path), "key": key,
                      "rows": nrows, "cols": ncols, "sec": meta["ingest_sec"]}, ensure_ascii=False))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
