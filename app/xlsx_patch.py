"""Сохранение без потери оформления: точечная правка XML внутри xlsx.

Файл не пересобирается: копируются все части как есть, меняется только XML
тех листов, где были правки (и только те ячейки, которые менялись). Стили,
ширины, объединённые ячейки, диаграммы и условное форматирование остаются
байт-в-байт, потому что мы их не касаемся.
"""
from __future__ import annotations

import copy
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


# ------------------------------------------------------- форматы чисел в файл
NUMFMT_CODES = {
    "int": "0",
    "money": '# ##0.00\\ "₽"',
    "pct": "0.0%",
    "date": "DD.MM.YYYY",
}
CELL_TAG = re.compile(rb"<c\s+([^>]*?)(/?)>")
ATTR_PAT = re.compile(rb'([\w:]+)="([^"]*)"')


def _styles_with_formats(z: zipfile.ZipFile, wanted: set[str]):
    """Возвращает (новый styles.xml или None, xf_for(base_s, fmt) -> индекс).

    Форматы добавляются как новые cellXfs, склонированные с исходного стиля
    ячейки: жирный/заливка сохраняются, меняется только numFmtId.
    """
    if not wanted:
        return None, (lambda base, fmt: base)
    try:
        raw = z.read("xl/styles.xml")
    except KeyError:
        return None, (lambda base, fmt: base)
    root = etree.fromstring(raw)
    numfmts = root.find(f"{{{NS_MAIN}}}numFmts")
    if numfmts is None:
        numfmts = etree.SubElement(root, f"{{{NS_MAIN}}}numFmts")
        root.remove(numfmts)
        root.insert(0, numfmts)
    existing = {int(nf.get("numFmtId")): (nf.get("formatCode") or "") for nf in numfmts}
    code_to_id = {code: i for i, code in existing.items()}
    next_id = max([163, *existing.keys()]) + 1
    fmt_id: dict[str, int] = {}
    for fmt in wanted:
        code = NUMFMT_CODES[fmt]
        if code not in code_to_id:
            nf = etree.SubElement(numfmts, f"{{{NS_MAIN}}}numFmt")
            nf.set("numFmtId", str(next_id))
            nf.set("formatCode", code)
            code_to_id[code] = next_id
            next_id += 1
        fmt_id[fmt] = code_to_id[code]
    numfmts.set("count", str(len(numfmts)))
    cellxfs = root.find(f"{{{NS_MAIN}}}cellXfs")
    if cellxfs is None:
        return None, (lambda base, fmt: base)
    built: dict[tuple[int, str], int] = {}

    def xf_for(base: int, fmt: str) -> int:
        key = (base, fmt)
        if key in built:
            return built[key]
        try:
            source = cellxfs[base]
        except IndexError:
            source = cellxfs[0]
        clone = copy.deepcopy(source)
        clone.set("numFmtId", str(fmt_id[fmt]))
        clone.set("applyNumberFormat", "1")
        cellxfs.append(clone)
        idx = len(cellxfs) - 1
        built[key] = idx
        return idx

    for fmt in wanted:          # xf должны попасть в файл до сериализации
        for base in range(min(len(cellxfs), 64)):
            xf_for(base, fmt)
    cellxfs.set("count", str(len(cellxfs)))
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), xf_for


STYLE_ATTR = re.compile(rb'\bs="(\d+)"')
COL_OF_TAG = re.compile(rb'<c\s+r="([A-Z]+)')


def _formats_pattern(formats: dict[int, str]) -> re.Pattern:
    letters = b"|".join(re.escape(col_letters(c).encode()) for c in sorted(formats, reverse=True))
    return re.compile(rb'<c\s+r="(?:' + letters + rb')\d+"[^>]*?(?:/>|>)')


def _apply_formats(row_xml: bytes, formats: dict[int, str], xf_for) -> bytes:
    """Проставляет s ячейкам нужных колонок: формат живёт в стиле ячейки."""
    if not formats:
        return row_xml
    pattern = _formats_pattern(formats)

    def once(m: re.Match) -> bytes:
        tag = m.group(0)
        tag_match = COL_OF_TAG.match(tag)
        if tag_match is None:
            return tag
        col = col_index(tag_match.group(1).decode("ascii"))
        fmt = formats.get(col)
        if not fmt:
            return tag
        style = STYLE_ATTR.search(tag)
        base = int(style.group(1)) if style else 0
        new = xf_for(base, fmt)
        if style:
            return tag[:style.start()] + b's="%d"' % new + tag[style.end():]
        return tag.replace(b"<c ", b'<c s="%d" ' % new, 1)

    return pattern.sub(once, row_xml)


def _patch_cols(chunk: bytes, formats: dict[int, str], xf_for) -> bytes:
    """Ставит формат на колонку: <col style=... customFormat="1">.

    Ячейки без собственного s наследуют стиль колонки — в отчётах это все
    данные, поэтому переписывать 143 тысячи строк не нужно (иначе сохранение
    растягивалось с 4 до 23 секунд).
    """
    if not formats:
        return chunk
    start = chunk.find(b"<cols>")
    end = chunk.find(b"</cols>")
    wanted = {col: xf_for(0, fmt) for col, fmt in formats.items()}
    if start >= 0 and end > start:
        head, body, tail = chunk[:start], chunk[start + 6:end], chunk[end + 7:]
        try:
            node = etree.fromstring(b'<cols xmlns="' + NS_MAIN.encode() + b'">' + body + b"</cols>")
        except etree.XMLSyntaxError:
            return chunk
        for col, style in wanted.items():
            span = next((c for c in node if int(c.get("min") or 0) <= col + 1 <= int(c.get("max") or 0)), None)
            if span is None:
                span = etree.SubElement(node, f"{{{NS_MAIN}}}col")
                span.set("min", str(col + 1))
                span.set("max", str(col + 1))
            span.set("style", str(style))
        node.set("count", str(len(node))) if node.get("count") else None
        fixed = etree.tostring(node)
        fixed = fixed.replace(b' xmlns="' + NS_MAIN.encode() + b'"', b"")
        return head + fixed + tail
    add = "".join(f'<col min="{c + 1}" max="{c + 1}" style="{s}"/>'
                  for c, s in sorted(wanted.items()))
    node = ("<cols>" + add + "</cols>").encode()
    idx = chunk.find(b"<sheetData")
    if idx < 0:
        return chunk
    return chunk[:idx] + node + chunk[idx:]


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
    cells = {}
    for c in row:
        m = CELL_RE.match(c.get("r") or "")
        if m is not None:
            cells[col_index(m.group(1))] = c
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
                   date_styles: set[int], formats: dict[int, str] | None = None,
                   xf_for=None, offset: int = 1) -> None:
    """Потоково переписывает XML листа, меняя только нужные строки."""
    rows_changed: dict[int, dict[int, object]] = {}
    for (r, c), v in changes.items():
        rows_changed.setdefault(r, {})[c] = v

    cols_done = False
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
                prefix = buf[:i]
                if formats and not cols_done:
                    prefix = _patch_cols(prefix, formats, xf_for)
                    cols_done = True
                out.write(prefix)
                m = re.match(rb'<row [^>]*?r="(\d+)"', row_xml)
                number = int(m.group(1)) if m else -1
                row_key = number - 1             # 0 — первая строка файла (заголовок)
                if row_key in rows_changed:
                    row_xml = _patch_row(row_xml, rows_changed.pop(row_key), kinds, date_styles)
                if formats:
                    row_xml = _apply_formats(row_xml, formats, xf_for)
                out.write(row_xml)
                buf = buf[j + len(ROW_END):]
            if done:
                break
    if buf:
        if formats and not cols_done:
            buf = _patch_cols(buf, formats, xf_for)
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
                 kinds_by_sheet: dict[str, dict[int, str]] | None = None,
                 formats_by_sheet: dict[str, dict[int, str]] | None = None,
                 offsets: dict[str, int] | None = None) -> Path:
    """Копирует xlsx и меняет только указанные ячейки.

    changes_by_sheet: {имя листа: {(строка, столбец): значение}}
    значение: None | число | строка | ("formula", текст, кэш)
    """
    src_path = Path(src_path)
    dst_path = Path(dst_path)
    kinds_by_sheet = kinds_by_sheet or {}
    formats_by_sheet = formats_by_sheet or {}
    offsets = offsets or {}
    tmp = dst_path.with_suffix(dst_path.suffix + ".tmp")

    try:
        _copy_with_patches(src_path, tmp, changes_by_sheet, kinds_by_sheet, formats_by_sheet, offsets)
    except Exception:
        tmp.unlink(missing_ok=True)
        raise
    shutil.move(str(tmp), str(dst_path))
    return dst_path


def _copy_with_patches(src_path: Path, tmp: Path,
                       changes_by_sheet: dict[str, dict[tuple[int, int], object]],
                       kinds_by_sheet: dict[str, dict[int, str]],
                       formats_by_sheet: dict[str, dict[int, str]] | None = None,
                       offsets: dict[str, int] | None = None) -> None:
    formats_by_sheet = formats_by_sheet or {}
    with zipfile.ZipFile(src_path) as zin:
        sheet_map = _read_sheet_map(zin)
        date_styles = _date_styles(zin)
        wanted = {f for fmts in formats_by_sheet.values() for f in fmts.values()}
        styles_bytes, xf_for = _styles_with_formats(zin, wanted)
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=COMPRESSLEVEL) as zout:
            for info in zin.infolist():
                data_name = info.filename
                target_sheet = next((name for name, path in sheet_map.items()
                                     if path == data_name), None)
                has_formats = bool(target_sheet and formats_by_sheet.get(target_sheet))
                if target_sheet and (changes_by_sheet.get(target_sheet) or has_formats):
                    # Имя, а не ZipInfo из исходного архива: zout.open() мутирует
                    # header_offset у переданного объекта, после чего чтение листа
                    # через zin отдаёт чужую часть архива. По имени zipfile берёт
                    # compresslevel из ZipFile (иначе — уровень по умолчанию, 6).
                    with zout.open(info.filename, "w") as raw:
                        out = io.BufferedWriter(raw, 1 << 20)  # type: ignore[arg-type]  # ZipExtFile — поток байт
                        _rewrite_sheet(zin, data_name, out,
                                       dict(changes_by_sheet.get(target_sheet) or {}),
                                       kinds_by_sheet.get(target_sheet, {}), date_styles,
                                       formats_by_sheet.get(target_sheet), xf_for,
                                       (offsets or {}).get(target_sheet, 1))
                        out.flush()
                elif data_name == "xl/styles.xml" and styles_bytes is not None:
                    zout.writestr(info, styles_bytes)
                elif data_name == "xl/workbook.xml":
                    zout.writestr(info, _force_recalc(zin.read(data_name)))
                else:
                    zout.writestr(info, zin.read(data_name))