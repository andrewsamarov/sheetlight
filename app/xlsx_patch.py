"""Сохранение без потери оформления: точечная правка XML внутри xlsx.

Файл не пересобирается: копируются все части как есть, меняется только XML
тех листов, где были правки (и только те ячейки, которые менялись). Стили,
ширины, объединённые ячейки, диаграммы и условное форматирование остаются
байт-в-байт, потому что мы их не касаемся.
"""
from __future__ import annotations

import datetime as dt
import io
import re
import shutil
import zipfile
from pathlib import Path

from lxml import etree

# Уровень deflate для перезаписываемых частей. 1 вместо 6: на листе 531 МБ
# компрессия падает с 5,0 с до 1,7 с, файл растёт примерно на 15 % — обмен
# скорости на размер, приемлемый для локального инструмента.
COMPRESSLEVEL = 1

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

ROW_START = b"<row "
ROW_END = b"</row>"
CELL_RE = re.compile(r"^([A-Z]{1,3})(\d+)$")

EXCEL_EPOCH = dt.datetime(1899, 12, 30)


def col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def col_letters(idx: int) -> str:
    s, n = "", idx + 1
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


# --------------------------------------------------------------- части книги
def _read_sheet_map(z: zipfile.ZipFile) -> dict[str, str]:
    """Имя листа → путь внутри архива (xl/worksheets/sheet1.xml и т.п.)."""
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels.findall(f"{{{NS_PKG_REL}}}Relationship"):
        target = rel.get("Target") or ""
        if target.startswith("/"):
            target = target.lstrip("/")
        elif not target.startswith("xl/"):
            target = "xl/" + target.lstrip("./")
        rid_to_target[rel.get("Id")] = target
    out = {}
    for sh in wb.find(f"{{{NS_MAIN}}}sheets"):
        name = sh.get("name")
        rid = sh.get(f"{{{NS_R}}}id")
        if rid in rid_to_target:
            out[name] = rid_to_target[rid]
    return out


def _date_styles(z: zipfile.ZipFile) -> set[int]:
    """Индексы стилей, которые форматируют число как дату."""
    try:
        styles = etree.fromstring(z.read("xl/styles.xml"))
    except KeyError:
        return set()
    builtin_date = set(range(14, 23)) | set(range(45, 48))
    custom = {}
    numfmts = styles.find(f"{{{NS_MAIN}}}numFmts")
    if numfmts is not None:
        for nf in numfmts:
            code = (nf.get("formatCode") or "").lower()
            custom[int(nf.get("numFmtId"))] = bool(re.search(r"[ymdhs]", code))
    out = set()
    cellxfs = styles.find(f"{{{NS_MAIN}}}cellXfs")
    if cellxfs is not None:
        for i, xf in enumerate(cellxfs):
            fmt = int(xf.get("numFmtId") or 0)
            if fmt in builtin_date or custom.get(fmt):
                out.add(i)
    return out


# ------------------------------------------------------------- запись ячейки
def _serial(value: str) -> float:
    d = dt.date.fromisoformat(value[:10])
    return float((d - EXCEL_EPOCH.date()).days)


def _escape(text: str) -> str:
    return (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def _set_cell(cell, value, kind: str, date_styles: set[int]):
    """Заполняет <c>: value — значение, ('formula', текст, кэш) — формула."""
    ns = f"{{{NS_MAIN}}}"
    for child in list(cell):
        cell.remove(child)
    style = cell.get("s")
    style_idx = int(style) if style and style.isdigit() else None

    if isinstance(value, tuple) and value and value[0] == "formula":
        _, text, cached = value
        f = etree.SubElement(cell, ns + "f")
        f.text = text[1:] if text.startswith("=") else text
        if cached is not None and not (isinstance(cached, str) and cached.startswith("#")):
            v = etree.SubElement(cell, ns + "v")
            if isinstance(cached, bool):
                cell.set("t", "b")
                v.text = "1" if cached else "0"
            elif isinstance(cached, (int, float)):
                cell.attrib.pop("t", None)
                v.text = repr(float(cached))
            else:
                cell.set("t", "str")
                v.text = str(cached)
        return

    if value is None or value == "":
        cell.getparent().remove(cell)
        return

    if isinstance(value, bool):
        cell.set("t", "b")
        etree.SubElement(cell, ns + "v").text = "1" if value else "0"
        return

    if isinstance(value, (int, float)):
        cell.attrib.pop("t", None)
        etree.SubElement(cell, ns + "v").text = repr(float(value))
        return

    text = str(value)
    looks_like_date = bool(re.match(r"^\d{4}-\d{2}-\d{2}", text))
    if style_idx is not None and style_idx in date_styles and (kind == "date" or looks_like_date):
        try:
            cell.attrib.pop("t", None)
            etree.SubElement(cell, ns + "v").text = repr(_serial(text))
            return
        except ValueError:
            pass
    cell.set("t", "inlineStr")
    is_el = etree.SubElement(cell, ns + "is")
    t = etree.SubElement(is_el, ns + "t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text


def _patch_row(row_xml: bytes, changes: dict[int, object], kinds: dict[int, str],
               date_styles: set[int]) -> bytes:
    """Правит одну строку: changes — {индекс столбца: значение}."""
    wrapper = (
        f'<root xmlns="{NS_MAIN}" xmlns:r="{NS_R}">'.encode() + row_xml + b"</root>"
    )
    root = etree.fromstring(wrapper)
    row = root[0]
    cells = {col_index(CELL_RE.match(c.get("r")).group(1)): c
             for c in row if c.get("r") and CELL_RE.match(c.get("r"))}
    row_number = row.get("r")

    for idx, value in changes.items():
        cell = cells.get(idx)
        if cell is None:
            if value is None or value == "":
                continue
            ref = f"{col_letters(idx)}{row_number}"
            cell = etree.Element(f"{{{NS_MAIN}}}c")
            cell.set("r", ref)
            _insert_sorted(row, cell, idx)
            cells[idx] = cell
        _set_cell(cell, value, kinds.get(idx, "text"), date_styles)

    rows = root.findall(f"{{{NS_MAIN}}}row")
    if not rows:
        return row_xml
    data = etree.tostring(rows[0])
    # лишние объявления namespace на каждой строке не нужны
    data = data.replace(f' xmlns="{NS_MAIN}"'.encode(), b"")
    return data.replace(f' xmlns:r="{NS_R}"'.encode(), b"")


def _insert_sorted(row, cell, idx: int) -> None:
    for existing in row:
        ref = existing.get("r")
        if not ref:
            continue
        m = CELL_RE.match(ref)
        if m and col_index(m.group(1)) > idx:
            existing.addprevious(cell)
            return
    row.append(cell)


def _rewrite_sheet(src: zipfile.ZipFile, sheet_path: str, out,
                   changes: dict[tuple[int, int], object], kinds: dict[int, str],
                   date_styles: set[int]) -> None:
    """Потоково переписывает XML листа, меняя только нужные строки."""
    rows_changed: dict[int, dict[int, object]] = {}
    for (r, c), v in changes.items():
        rows_changed.setdefault(r, {})[c] = v

    with src.open(sheet_path) as f:
        buf = b""
        done = False
        while True:
            chunk = f.read(1 << 20)
            if chunk:
                buf += chunk
            else:
                done = True
            while True:
                i = buf.find(ROW_START)
                if i < 0:
                    break
                j = buf.find(ROW_END, i)
                if j < 0:
                    break
                row_xml = buf[i:j + len(ROW_END)]
                out.write(buf[:i])
                m = re.match(rb'<row [^>]*?r="(\d+)"', row_xml)
                number = int(m.group(1)) if m else -1
                data_row = number - 2          # строка 1 — заголовок
                if data_row in rows_changed:
                    row_xml = _patch_row(row_xml, rows_changed.pop(data_row), kinds, date_styles)
                out.write(row_xml)
                buf = buf[j + len(ROW_END):]
            if done:
                break
    if buf:
        out.write(buf)


def _force_recalc(workbook_xml: bytes) -> bytes:
    """Просим Excel пересчитать формулы при открытии."""
    m = re.search(rb"<calcPr([^>]*)/>", workbook_xml)
    if m:
        attrs = re.sub(rb'\s*fullCalcOnLoad="[^"]*"', b"", m.group(1)).rstrip()
        new = b"<calcPr" + attrs + b' fullCalcOnLoad="1"/>'
        return workbook_xml[:m.start()] + new + workbook_xml[m.end():]
    if b"</workbook>" in workbook_xml:
        return workbook_xml.replace(b"</workbook>", b'<calcPr fullCalcOnLoad="1"/></workbook>', 1)
    return workbook_xml


def save_patched(src_path: str | Path, dst_path: str | Path,
                 changes_by_sheet: dict[str, dict[tuple[int, int], object]],
                 kinds_by_sheet: dict[str, dict[int, str]] | None = None) -> Path:
    """Копирует xlsx и меняет только указанные ячейки.

    changes_by_sheet: {имя листа: {(строка, столбец): значение}}
    значение: None | число | строка | ("formula", текст, кэш)
    """
    src_path = Path(src_path)
    dst_path = Path(dst_path)
    kinds_by_sheet = kinds_by_sheet or {}
    tmp = dst_path.with_suffix(dst_path.suffix + ".tmp")

    try:
        _copy_with_patches(src_path, tmp, changes_by_sheet, kinds_by_sheet)
    except Exception:
        tmp.unlink(missing_ok=True)
        raise
    shutil.move(str(tmp), str(dst_path))
    return dst_path


def _copy_with_patches(src_path: Path, tmp: Path,
                       changes_by_sheet: dict[str, dict[tuple[int, int], object]],
                       kinds_by_sheet: dict[str, dict[int, str]]) -> None:
    with zipfile.ZipFile(src_path) as zin:
        sheet_map = _read_sheet_map(zin)
        date_styles = _date_styles(zin)
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=COMPRESSLEVEL) as zout:
            for info in zin.infolist():
                data_name = info.filename
                target_sheet = next((name for name, path in sheet_map.items()
                                     if path == data_name), None)
                if target_sheet and changes_by_sheet.get(target_sheet):
                    # Имя, а не ZipInfo из исходного архива: zout.open() мутирует
                    # header_offset у переданного объекта, после чего чтение листа
                    # через zin отдаёт чужую часть архива. По имени zipfile берёт
                    # compresslevel из ZipFile (иначе — уровень по умолчанию, 6).
                    with zout.open(info.filename, "w") as raw:
                        out = io.BufferedWriter(raw, 1 << 20)
                        _rewrite_sheet(zin, data_name, out,
                                       dict(changes_by_sheet[target_sheet]),
                                       kinds_by_sheet.get(target_sheet, {}), date_styles)
                        out.flush()
                elif data_name == "xl/workbook.xml":
                    zout.writestr(info, _force_recalc(zin.read(data_name)))
                else:
                    zout.writestr(info, zin.read(data_name))