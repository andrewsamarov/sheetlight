"""Быстрый предпросмотр: первые строки листа без полного разбора xlsx.

Полный разбор книги на 143k×88 идёт ~4 с (calamine читает весь XML листа,
параметр n_rows не помогает). Но чтобы показать первую картинку, достаточно
прочитать несколько мегабайт zip-потока и остановиться: строки в XML идут по
порядку, а нужные части (workbook.xml, rels, sharedStrings) малы.

Ограничения: читается только первый лист книги; формулы возвращаются по
закэшированному значению; при очень большом sharedStrings (больше
SHARED_STRINGS_LIMIT) строковые ячейки остаются пустыми — это лучше, чем
ждать полного разбора.
"""
from __future__ import annotations

import html
import re
import zipfile
from pathlib import Path

from . import xlsx_patch as xp

SHARED_STRINGS_LIMIT = 40 * 1024 * 1024
ROW_END = b"</row>"
CELL_RE = re.compile(rb"<c\s+([^>]*?)(?:/>|>(.*?)</c>)", re.S)
ATTR_RE = re.compile(rb'(\w+)="([^"]*)"')
VALUE_RE = re.compile(rb"<v>(.*?)</v>", re.S)
INLINE_RE = re.compile(rb"<t[^>]*>(.*?)</t>", re.S)
REF_RE = re.compile(r"^([A-Z]{1,3})(\d+)$")


def col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _unescape(raw: bytes) -> str:
    text = raw.decode("utf-8", "replace")
    if "&" not in text:
        return text
    return html.unescape(text)


def _shared_strings(z: zipfile.ZipFile) -> list[str] | None:
    try:
        info = z.getinfo("xl/sharedStrings.xml")
    except KeyError:
        return None
    if info.file_size > SHARED_STRINGS_LIMIT:
        return None
    raw = z.read("xl/sharedStrings.xml")
    return [_unescape(m.group(1)) for m in INLINE_RE.finditer(raw)]


def _cell_value(inner: bytes, kind: bytes, shared: list[str] | None):
    if kind in (b"str", b"inlineStr"):
        m = INLINE_RE.search(inner)
        return _unescape(m.group(1)) if m else None
    m = VALUE_RE.search(inner)
    if not m:
        return None
    raw = m.group(1)
    if kind == b"s":
        try:
            idx = int(raw)
        except ValueError:
            return None
        return shared[idx] if shared and 0 <= idx < len(shared) else None
    if kind in (b"b",):
        return raw == b"1"
    text = raw.decode("utf-8", "replace")
    try:
        return float(text)
    except ValueError:
        return _unescape(raw)


def _parse_row(row_xml: bytes, shared: list[str] | None) -> dict[int, object]:
    values: dict[int, object] = {}
    for m in CELL_RE.finditer(row_xml):
        attrs = {k: v for k, v in ATTR_RE.findall(m.group(1) or b"")}
        ref = (attrs.get(b"r") or b"").decode("ascii", "replace")
        kind = attrs.get(b"t") or b""
        mm = REF_RE.match(ref)
        if not mm:
            continue
        col = col_index(mm.group(1))
        value = _cell_value(m.group(2) or b"", kind, shared)
        if value is not None and value != "":
            values[col] = value
    return values


def read_first_rows(path: str | Path, max_rows: int = 300) -> tuple[str, list[dict[int, object]]]:
    """Возвращает (имя листа, строки) для первого листа книги. max_rows — с заголовком."""
    from .store import zip_guard

    zip_guard(Path(path))
    with zipfile.ZipFile(path) as z:
        sheet_map = xp._read_sheet_map(z)
        if not sheet_map:
            return "", []
        name, sheet_path = next(iter(sheet_map.items()))
        shared = _shared_strings(z)
        rows: list[dict[int, object]] = []
        buf = b""
        with z.open(sheet_path) as f:
            while len(rows) < max_rows:
                chunk = f.read(1 << 20)
                if not chunk:
                    break
                buf += chunk
                while True:
                    i = buf.find(b"<row ")
                    if i < 0:
                        break
                    j = buf.find(ROW_END, i)
                    if j < 0:
                        break
                    rows.append(_parse_row(buf[i:j + len(ROW_END)], shared))
                    buf = buf[j + len(ROW_END):]
                    if len(rows) >= max_rows:
                        break
        if buf and len(rows) < max_rows:
            rows.append(_parse_row(buf, shared))
    return name, rows


def to_grid(rows: list[dict[int, object]]) -> tuple[list[str], list[list[object]]]:
    """Первая строка — заголовки; дальше данные. Пустые имена → «Столбец N»."""
    if not rows:
        return [], []
    header_row = rows[0]
    width = max(header_row.keys(), default=-1) + 1
    for r in rows[1:]:
        if r:
            width = max(width, max(r.keys()) + 1)
    names: list[str] = []
    for c in range(width):
        raw = header_row.get(c)
        label = str(raw).strip() if raw not in (None, "") else ""
        names.append(label or f"Столбец {c + 1}")
    data = [[r.get(c) for c in range(width)] for r in rows[1:]]
    return names, data
