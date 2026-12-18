"""Документ: загрузка xlsx/csv, правки поверх исходника, формулы, сохранение."""
from __future__ import annotations

import csv as _csv
import datetime as _dt
import hashlib
import json
import re
import shutil
import time
import zipfile
from pathlib import Path

import pyarrow as pa
import pyarrow.compute as pc
import pyarrow.parquet as pq

from . import formulas
from .paths import cache_dir
from .xlsx_patch import save_patched as patch_save

DATA = Path(__file__).resolve().parent.parent / "data"
CACHE = cache_dir()

MISSING = object()

ZIP_MAX_UNPACKED = 4 * 1024**3      # больше 4 ГБ после распаковки не открываем
ZIP_MAX_RATIO = 200                 # и не принимаем сжатие сильнее 200:1
ZIP_RATIO_MIN_PACKED = 1 << 20      # ratio проверяем только для файлов больше 1 МБ


def zip_guard(path: Path) -> None:
    """Крошечный файл, раздувающийся в гигабайты, ловим до разбора."""
    try:
        with zipfile.ZipFile(path) as z:
            total = sum(i.file_size for i in z.infolist())
        packed = path.stat().st_size
    except (zipfile.BadZipFile, OSError):
        return
    if total > ZIP_MAX_UNPACKED:
        raise ValueError(f"файл распаковывается в {total / 2**30:.1f} ГБ — отказ")
    if packed >= ZIP_RATIO_MIN_PACKED and total / packed > ZIP_MAX_RATIO:
        raise ValueError(f"сжатие {total / packed:.0f}:1 — похоже на архивную бомбу")


def csv_safe(value):
    """CSV для Excel: значение, начинающееся с =, +, @ или -, не должно стать формулой."""
    if not isinstance(value, str) or not value:
        return value
    first = value[0]
    if first in "=+@\t\r":
        return "'" + value
    if first == "-":
        try:
            float(value.replace(" ", "").replace(",", "."))
        except ValueError:
            return "'" + value
    return value




def _compact_text(col):
    """Обрезает пробелы по краям и пустые строки делает null. Внутренние не трогает."""
    out = pc.utf8_trim_whitespace(col)
    return pc.if_else(pc.equal(out, ""), pa.scalar(None, pa.string()), out)


def _no_spaces(col):
    """Копия без пробелов и NBSP — только для распознавания чисел."""
    out = pc.replace_substring(col, pattern="\u00a0", replacement="")
    return pc.replace_substring(out, pattern=" ", replacement="")


def _csv_numeric(col):
    """Столбец текста → float64, если почти всё числа (в том числе «1 234,56»)."""
    dotted = pc.replace_substring(col, pattern=",", replacement=".")
    try:
        return pc.cast(dotted, pa.float64(), safe=False)
    except (pa.ArrowInvalid, pa.ArrowNotImplementedError, pa.ArrowTypeError):
        return None


def _csv_column(col):
    """Один столбец прочитанного CSV → (массив, вид)."""
    if pa.types.is_date(col.type) or pa.types.is_timestamp(col.type):
        return pc.cast(col, pa.string()), "date"
    if pa.types.is_integer(col.type) or pa.types.is_floating(col.type):
        return pc.cast(col, pa.float64()), "num"
    if not (pa.types.is_string(col.type) or pa.types.is_large_string(col.type)):
        return col, "text"
    filled = len(col) - col.null_count
    text = _compact_text(col)
    num = _csv_numeric(_no_spaces(text))
    if num is not None:
        valid = len(num) - num.null_count
        if filled and valid / filled > 0.95:
            return num, "num"
    mask = pc.match_substring_regex(pc.fill_null(text, ""), r"^\d{4}-\d{2}-\d{2}$")
    hits = pc.sum(pc.cast(pc.fill_null(mask, False), pa.int64())).as_py() or 0
    if filled and hits / filled > 0.95:
        return text, "date"
    return text, "text"


def _risky_text(col):
    """Маска значений, которые Excel примет за формулу."""
    mask = None
    for pattern in ("=", "+", "@", "\t", "\r"):
        hit = pc.starts_with(col, pattern=pattern)
        mask = hit if mask is None else pc.or_kleene(mask, hit)
    minus = pc.starts_with(col, pattern="-")
    if minus is not None:
        numbers = None
        try:
            numbers = pc.is_valid(pc.cast(col, pa.float64(), safe=False))
        except (pa.ArrowInvalid, pa.ArrowNotImplementedError, pa.ArrowTypeError):
            numbers = None
        unsafe_minus = minus if numbers is None else pc.and_kleene(minus, pc.invert(numbers))
        mask = unsafe_minus if mask is None else pc.or_kleene(mask, unsafe_minus)
    return pc.fill_null(mask, False)


def _sanitize_table(table: pa.Table) -> pa.Table:
    cols, names = [], []
    for i in range(table.num_columns):
        col = table.column(i)
        names.append(table.column_names[i])
        if pa.types.is_string(col.type) or pa.types.is_large_string(col.type):
            risky = _risky_text(col)
            if (pc.sum(pc.cast(risky, pa.int64())).as_py() or 0) > 0:
                quoted = pc.binary_join_element_wise(pa.scalar("'"), col, pa.scalar(""))
                col = pc.if_else(risky, quoted, col)
        cols.append(col)
    return pa.table(cols, names=names)


def csv_bytes(table: pa.Table, delimiter: str = ";") -> bytes:
    """Таблица → CSV в памяти, с защитой от формул Excel."""
    import pyarrow.csv as pacsv

    sink = pa.BufferOutputStream()
    pacsv.write_csv(_sanitize_table(table), sink,
                    write_options=pacsv.WriteOptions(delimiter=delimiter, include_header=True))
    return b"\xef\xbb\xbf" + sink.getvalue().to_pybytes()


DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
RU_DATE_RE = re.compile(r"^(\d{2})\.(\d{2})\.(\d{4})$")
NUM_RE = re.compile(r"^[-+]?\d{1,3}(?:[ \u00a0]\d{3})*(?:[.,]\d+)?$|^[-+]?\d+(?:[.,]\d+)?$")


def parse_user_value(s: str):
    """Строка из ввода/CSV → число, дата или текст. Понимает оба разделителя."""
    if s is None:
        return None
    s = str(s).strip()
    if s == "":
        return None
    if NUM_RE.match(s):
        t = s.replace("\u00a0", "").replace(" ", "").replace(",", ".")
        try:
            if "." in t:
                return float(t)
            return int(t)
        except ValueError:
            pass
    m = RU_DATE_RE.match(s)
    if m:
        d, mo, y = m.groups()
        try:
            return _dt.date(int(y), int(mo), int(d)).isoformat()
        except ValueError:
            pass
    if DATE_RE.match(s):
        return s
    return s


def _kind_of_type(t: pa.DataType) -> str:
    if pa.types.is_floating(t) or pa.types.is_integer(t):
        return "num"
    if pa.types.is_boolean(t):
        return "bool"
    if pa.types.is_timestamp(t) or pa.types.is_date(t):
        return "date"
    return "text"


def _normalize_dates(table: pa.Table, kinds: list[str]) -> pa.Table:
    """Даты приводим к ISO-строкам: сравнение и сортировка лексикографические."""
    cols = []
    for i in range(table.num_columns):
        col = table.column(i)
        if kinds[i] == "date" and (pa.types.is_timestamp(col.type) or pa.types.is_date(col.type)):
            cols.append(pc.strftime(col, format="%Y-%m-%d"))
        else:
            cols.append(col)
    return pa.Table.from_arrays(cols, names=table.column_names)


def _looks_misparsed(table: pa.Table) -> bool:
    """Признак того, что шапку взяли не из той строки: куча безымянных столбцов."""
    names = [str(n) for n in table.column_names]
    unnamed = sum(1 for n in names if n.startswith("__UNNAMED__"))
    return unnamed >= max(1, int(len(names) * 0.25))


def _column_from_values(values: list) -> tuple[pa.Array, str]:
    """Список значений → типизированный массив и вид столбца."""
    cleaned = [None if (v is None or (isinstance(v, str) and v.strip() == "")) else v for v in values]
    filled = [v for v in cleaned if v is not None]
    if filled:
        nums = [parse_user_value(v) for v in filled]
        if sum(1 for v in nums if isinstance(v, (int, float)) and not isinstance(v, bool)) >= 0.95 * len(filled):
            return pa.array([parse_user_value(v) if v is not None else None for v in cleaned], type=pa.float64()), "num"
        dates = [v for v in filled if isinstance(v, str) and DATE_RE.match(v.strip()[:10])]
        if len(dates) >= 0.95 * len(filled):
            return pa.array([None if v is None else str(v).strip()[:10] for v in cleaned], type=pa.string()), "date"
    return pa.array([None if v is None else str(v) for v in cleaned], type=pa.string()), "text"


def _rescue_header(wb, sheet_name: str) -> tuple[pa.Table, int]:
    """Ищем настоящую строку заголовка в первых строках листа."""
    raw = wb.load_sheet(sheet_name, header_row=None).to_arrow()
    if isinstance(raw, pa.RecordBatch):
        raw = pa.Table.from_batches([raw])
    rows = raw.to_pylist()
    best_k, best_n = 0, -1
    for k in range(min(10, len(rows))):
        nonempty = sum(1 for v in rows[k].values() if v not in (None, ""))
        if nonempty < 3:
            continue
        if nonempty > best_n:
            best_k, best_n = k, nonempty
    header = list(rows[best_k].values())
    names: list[str] = []
    seen: dict[str, int] = {}
    for i, v in enumerate(header):
        name = str(v).strip() if v not in (None, "") else f"col_{i+1}"
        if name in seen:
            seen[name] += 1
            name = f"{name} ({seen[name]})"
        else:
            seen[name] = 0
        names.append(name)
    body = rows[best_k + 1:]
    if not body:
        return pa.Table.from_arrays([pa.array([], pa.string()) for _ in names], names=names), best_k + 1
    keys = list(body[0].keys())
    cols = []
    for i in range(len(names)):
        values = [row[keys[i]] for row in body]
        col, _kind = _column_from_values(values)
        cols.append(col)
    return pa.Table.from_arrays(cols, names=names), best_k + 1


def _detect_kinds(table: pa.Table) -> list[str]:
    kinds = []
    n = table.num_rows
    for i in range(table.num_columns):
        col = table.column(i)
        k = _kind_of_type(col.type)
        if k == "text" and n:
            sample = [v for v in col.slice(0, min(n, 400)).to_pylist() if v not in (None, "")]
            if sample and sum(1 for v in sample if DATE_RE.match(str(v))) / len(sample) > 0.9:
                k = "date"
        kinds.append(k)
    return kinds


# ------------------------------------------------------------------ лист
class Sheet:
    def __init__(self, doc: Document, name: str, table: pa.Table, kinds: list[str],
                 offset: int = 1):
        self.doc = doc
        self.name = name
        self.table = table
        self.kinds = kinds
        # сколько строк над данными (шапка и, если нашли позже, титульные строки)
        self.offset = max(1, int(offset))
        self.patches: dict[tuple[int, int], tuple[str, object]] = {}
        self.headers: dict[int, str] = {}
        self._fcache: dict[tuple[str, int, int], object] = {}
        self._cols: dict[int, pa.Array] = {}
        self._sums: dict[int, float | None] | None = None

    # --- базовые свойства
    @property
    def row0(self) -> int:
        """Номер первой строки данных в терминах Excel (1-based)."""
        return self.offset + 1

    @property
    def nrows(self) -> int:
        return self.table.num_rows

    @property
    def ncols(self) -> int:
        return self.table.num_columns

    @property
    def column_names(self) -> list[str]:
        if not self.headers:
            return list(self.table.column_names)
        return [self.headers.get(i, name) for i, name in enumerate(self.table.column_names)]

    def col_index(self, name: str) -> int:
        try:
            return self.table.column_names.index(name)
        except ValueError:
            raise KeyError(name) from None

    # --- значения
    def raw(self, r: int, c: int):
        p = self.patches.get((r, c))
        if p is not None:
            return p[1] if p[0] == "v" else p[1]
        return self.table.column(c)[r].as_py() if 0 <= r < self.nrows else None

    def value(self, r: int, c: int, stack: tuple | None = None):
        p = self.patches.get((r, c))
        if p is None:
            return self.table.column(c)[r].as_py() if 0 <= r < self.nrows else None
        if p[0] == "v":
            return p[1]
        stack = stack or ()
        key = (self.name, r, c)
        if key in self._fcache:
            return self._fcache[key]
        if key in stack:
            return "#ЦИКЛ"
        try:
            ast = formulas.parse_formula(str(p[1]))
            val = formulas.evaluate(ast, _Ctx(self.doc, self, stack + (key,)))
        except formulas.FormulaError as e:
            val = e.code
        except Exception:
            val = "#ОШИБКА"
        self._fcache[key] = val
        return val

    def formula_text(self, r: int, c: int):
        p = self.patches.get((r, c))
        return p[1] if p and p[0] == "f" else None

    # --- эффективный столбец
    def col(self, c: int) -> pa.Array | pa.ChunkedArray:
        if c in self._cols:
            return self._cols[c]
        rows = sorted({r for (r, cc) in self.patches if cc == c})
        if not rows:
            out = self.table.column(c)
        else:
            base = self.table.column(c).to_pandas().copy()
            vals = {r: self.value(r, c) for r in rows if r < len(base)}
            if any(v is not None and not isinstance(v, (int, float, bool)) for v in vals.values()):
                base = base.astype(object)
            for r, v in vals.items():
                base.iloc[r] = v
            try:
                out = pa.array(base, type=self.table.column(c).type)
            except (pa.ArrowInvalid, pa.ArrowTypeError):
                out = pa.array([None if (v is None or v == "") else str(v) for v in base])
        self._cols[c] = out
        return out

    def distinct(self, c: int, limit: int = 20000) -> dict:
        col = self.col(c)
        vc = pc.value_counts(col)
        vals = vc.to_pylist()
        vals.sort(key=lambda d: (-d["counts"], str(d["values"])))
        return {"values": vals[:limit], "truncated": len(vals) > limit, "total_distinct": len(vals)}

    def sums(self) -> dict[int, float | None]:
        if self._sums is not None:
            return self._sums
        out: dict[int, float | None] = {}
        for c, k in enumerate(self.kinds):
            if k != "num":
                continue
            try:
                v = pc.sum(pc.cast(self.col(c), pa.float64())).as_py()
            except Exception:
                v = None
            out[c] = v
        self._sums = out
        return out

    # --- правки
    def set(self, r: int, c: int, raw_value) -> object:
        if not (0 <= r < self.nrows and 0 <= c < self.ncols):
            raise IndexError("ячейка вне таблицы")
        old = self.patches.get((r, c), MISSING)
        if isinstance(raw_value, str) and raw_value.startswith("="):
            self.patches[(r, c)] = ("f", raw_value)
        else:
            self.patches[(r, c)] = ("v", raw_value)
        self._invalidate(c)
        return old

    def restore(self, r: int, c: int, patch):
        if patch is MISSING:
            self.patches.pop((r, c), None)
        else:
            self.patches[(r, c)] = patch
        self._invalidate(c)

    def _invalidate(self, c: int):
        self._cols.pop(c, None)
        self._fcache.clear()
        self._sums = None

    def eff_value(self, r: int, c: int):
        """Значение для показа: числа — числами, даты — ISO."""
        v = self.value(r, c)
        if isinstance(v, bool):
            return "ИСТИНА" if v else "ЛОЖЬ"
        return v


class _Ctx(formulas.Ctx):
    def __init__(self, doc: Document, sheet: Sheet, stack: tuple):
        self.doc = doc
        self.sheet = sheet
        self.stack = stack

    def _sheet(self, name):
        return self.doc.sheet_by_name(name) if name else self.sheet

    # Ссылки в формулах живут в координатах Excel, а таблица начинается ниже
    # шапки: сдвигаем на offset, иначе сохранённая формула считает не то.
    def get(self, sheet, row, col):
        s = self._sheet(sheet)
        if s is None:
            raise formulas.FormulaError("#ССЫЛКА", f"нет листа {sheet}")
        idx = row - s.offset
        if not (0 <= idx < s.nrows and 0 <= col < s.ncols):
            return None
        return s.value(idx, col, self.stack)

    def range(self, sheet, r1, c1, r2, c2):
        s = self._sheet(sheet)
        if s is None:
            raise formulas.FormulaError("#ССЫЛКА", f"нет листа {sheet}")
        lo = max(0, r1 - s.offset)
        hi = min(s.nrows - 1, r2 - s.offset)
        if hi < lo:
            return []
        return [[s.value(r, c, self.stack) for c in range(c1, c2 + 1)] for r in range(lo, hi + 1)]


# ------------------------------------------------------------- документ
class Document:
    def __init__(self, path: str | Path):
        self.path = Path(path).expanduser().resolve()
        self.sheets: list[Sheet] = []
        self.undo: list[tuple] = []
        self.redo: list[tuple] = []
        self._group = 0
        self.dirty = False
        self.preview = False
        self.structural = False
        self.loaded_at = time.time()

    # --- загрузка
    @classmethod
    def open(cls, path) -> Document:
        doc = cls(path)
        doc._load()
        return doc

    @classmethod
    def open_preview(cls, path, max_rows: int = 300) -> Document:
        """Мгновенная картинка: первые строки первого листа без полного разбора."""
        from . import preview as preview_mod

        doc = cls(path)
        name, rows = preview_mod.read_first_rows(doc.path, max_rows=max_rows)
        if not rows:
            raise ValueError("не удалось прочитать первые строки")
        names, data = preview_mod.to_grid(rows)
        columns = []
        for c, _col_name in enumerate(names):
            values = [r[c] if c < len(r) else None for r in data]
            present = [v for v in values if v is not None and v != ""]
            if present and all(isinstance(v, float) for v in present):
                columns.append(pa.array([v if isinstance(v, float) else None for v in values], type=pa.float64()))
            else:
                columns.append(pa.array([None if v is None else str(v) for v in values], type=pa.string()))
        table = pa.table({n: col for n, col in zip(names, columns, strict=True)})
        kinds = _detect_kinds(table)
        doc.sheets.append(Sheet(doc, name or doc.path.stem, table, kinds))
        doc.preview = True
        return doc

    @classmethod
    def empty(cls, title: str = "Лист1", columns=("Столбец 1", "Столбец 2")) -> Document:
        """Пустой документ: приложение открывается без файла, а не молча выходит."""
        doc = cls(Path.cwd() / "Без имени.xlsx")
        table = pa.table({name: pa.array([], type=pa.string()) for name in columns})
        doc.sheets.append(Sheet(doc, title, table, ["text"] * len(columns)))
        return doc

    def _cache_key(self, sheet_name: str, suffix="parquet") -> Path:
        st = self.path.stat()
        h = hashlib.sha1(f"v3|{self.path}|{st.st_size}|{st.st_mtime_ns}|{sheet_name}".encode(),
                         usedforsecurity=False).hexdigest()[:16]
        stem = re.sub(r"[^A-Za-z0-9_-]+", "_", self.path.stem)[:32]
        return CACHE / f"{stem}_{h}.{suffix}"

    def _load(self):
        ext = self.path.suffix.lower()
        if ext == ".csv":
            self._load_csv()
        else:
            self._load_xlsx()

    def _load_xlsx(self):
        import fastexcel

        zip_guard(self.path)

        wb = fastexcel.read_excel(str(self.path))
        for name in wb.sheet_names:
            cache_parq = self._cache_key(name)
            meta_path = cache_parq.with_suffix(".json")
            if cache_parq.exists() and meta_path.exists():
                cached = json.loads(meta_path.read_text())
                table = pq.read_table(cache_parq)
                kinds = cached["kinds"]
                offset = int(cached.get("offset", 1))
            else:
                sheet = wb.load_sheet(name, header_row=0)
                table = sheet.to_arrow()
                if isinstance(table, pa.RecordBatch):
                    table = pa.Table.from_batches([table])
                offset = 1
                if _looks_misparsed(table):
                    table, offset = _rescue_header(wb, name)
                kinds = _detect_kinds(table)
                table = _normalize_dates(table, kinds)
                pq.write_table(table, cache_parq, compression="zstd")
                meta_path.write_text(json.dumps({"kinds": kinds, "sheet": name, "offset": offset}))
            names: list[str] = []
            seen: dict[str, int] = {}
            for cname in table.column_names:
                base = str(cname).strip() if cname is not None else ""
                base = base or f"col_{len(names)+1}"
                if base in seen:
                    seen[base] += 1
                    base = f"{base} ({seen[base]})"
                else:
                    seen[base] = 0
                names.append(base)
            table = table.rename_columns(names)
            self.sheets.append(Sheet(self, str(name), table, kinds, offset))
        if not self.sheets:
            raise ValueError("в файле нет листов")

    def _load_csv(self):
        raw = self.path.read_bytes()[:65536]
        text = raw.decode("utf-8", "replace")
        try:
            dialect = _csv.Sniffer().sniff(text[:8192], delimiters=",;\t|")
            sep = dialect.delimiter
        except _csv.Error:
            sep = "," if text.count(",") >= text.count(";") else ";"
        import pyarrow.csv as pacsv

        table = pacsv.read_csv(self.path, parse_options=pacsv.ParseOptions(delimiter=sep))
        cols, kinds = [], []
        for i in range(table.num_columns):
            converted, kind = _csv_column(table.column(i))
            cols.append(converted)
            kinds.append(kind)
        merged = pa.table({str(name): col for name, col in zip(table.column_names, cols, strict=True)})
        self.sheets.append(Sheet(self, self.path.stem, merged, kinds))

    # --- доступ
    def sheet_by_name(self, name: str | None):
        if not name:
            return None
        for s in self.sheets:
            if s.name == name:
                return s
        return None

    def sheet(self, name: str | None) -> Sheet:
        if name:
            s = self.sheet_by_name(name)
            if s is None:
                raise KeyError(name)
            return s
        return self.sheets[0]

    def default_sheet_index(self) -> int:
        """Первый лист пустой (титул), а данные на другом — открываем данные."""
        if not self.sheets:
            return 0
        first = self.sheets[0].nrows
        best = max(range(len(self.sheets)), key=lambda i: self.sheets[i].nrows)
        if best != 0 and first < 5 and self.sheets[best].nrows >= max(10, first * 3):
            return best
        return 0

    def is_dirty(self) -> bool:
        return any(sh.patches or sh.headers for sh in self.sheets)

    def rename_column(self, sheet_name: str, col: int, name: str) -> str:
        s = self.sheet(sheet_name)
        if not (0 <= col < s.ncols):
            raise IndexError("столбец вне таблицы")
        name = (name or "").strip()
        if not name:
            raise ValueError("пустое имя столбца")
        others = {n for i, n in enumerate(s.column_names) if i != col}
        base, k = name, 2
        while name in others:
            name = f"{base} ({k})"
            k += 1
        s.headers[col] = name
        s._sums = None
        return name

    def meta(self) -> dict:
        return {
            "path": str(self.path),
            "name": self.path.name,
            "dirty": self.is_dirty(),
            "preview": self.preview,
            "active": self.sheets[self.default_sheet_index()].name,
            "sheets": [{
                "name": s.name,
                "rows": s.nrows,
                "row0": s.row0,
                "cols": [self._col_meta(s, i) for i in range(s.ncols)],
            } for s in self.sheets],
        }

    def _col_meta(self, s: Sheet, i: int) -> dict:
        col = s.col(i)
        try:
            text = pc.cast(col, pa.string())
            filled = pc.and_(pc.is_valid(col), pc.not_equal(pc.fill_null(text, ""), ""))
            nonnull = pc.sum(pc.cast(filled, pa.int64())).as_py()
        except Exception:
            nonnull = s.nrows
        d = {"name": s.column_names[i], "kind": s.kinds[i], "nonnull": int(nonnull or 0)}
        if s.kinds[i] == "num":
            try:
                mn = pc.min(pc.cast(col, pa.float64())).as_py()
                mx = pc.max(pc.cast(col, pa.float64())).as_py()
                if mn is not None:
                    d["min"], d["max"] = float(mn), float(mx)
            except Exception:
                pass
        return d

    # --- правки и отмена
    def _coerce(self, kind: str, raw):
        if isinstance(raw, str):
            t = raw.strip()
            if t.startswith("="):
                return t
            if kind == "text":
                return t if t else None
            v = parse_user_value(t)
            return v
        return raw

    def edit(self, sheet_name, r, c, raw):
        s = self.sheet(sheet_name)
        raw = self._coerce(s.kinds[c], raw)
        old = s.set(r, c, raw)
        self.undo.append((s.name, r, c, old, self._group))
        self.redo.clear()
        self.dirty = True
        return s.value(r, c)

    def edit_many(self, sheet_name, r0: int, c0: int, rows: list) -> int:
        s = self.sheet(sheet_name)
        n = 0
        for i, row in enumerate(rows):
            r = r0 + i
            if r >= s.nrows:
                break
            for j, val in enumerate(row):
                c = c0 + j
                if c >= s.ncols:
                    break
                raw = self._coerce(s.kinds[c], val)
                old = s.patches.get((r, c), MISSING)
                s.patches[(r, c)] = ("f", raw) if isinstance(raw, str) and raw.startswith("=") else ("v", raw)
                self.undo.append((s.name, r, c, old, self._group))
                n += 1
        s._cols.clear()
        s._fcache.clear()
        s._sums = None
        self.redo.clear()
        self.dirty = True
        return n

    def begin_group(self) -> None:
        """Начать шаг отмены: все правки до следующего вызова отменяются разом."""
        self._group += 1

    def undo_last(self):
        if not self.undo:
            return None
        group = self.undo[-1][4]
        last = None
        count = 0
        while self.undo and self.undo[-1][4] == group:
            name, r, c, old, g = self.undo.pop()
            s = self.sheet(name)
            cur = s.patches.get((r, c), MISSING)
            s.restore(r, c, old)
            self.redo.append((name, r, c, cur, g))
            last = {"sheet": name, "row": r, "col": c, "value": s.value(r, c)}
            count += 1
        self.dirty = True
        return {**(last or {}), "count": count}

    def redo_last(self):
        if not self.redo:
            return None
        group = self.redo[-1][4]
        last = None
        count = 0
        while self.redo and self.redo[-1][4] == group:
            name, r, c, new, g = self.redo.pop()
            s = self.sheet(name)
            cur = s.patches.get((r, c), MISSING)
            s.restore(r, c, new)
            self.undo.append((name, r, c, cur, g))
            last = {"sheet": name, "row": r, "col": c, "value": s.value(r, c)}
            count += 1
        self.dirty = True
        return {**(last or {}), "count": count}

    # --- сохранение
    def _collect_changes(self):
        changes, kinds = {}, {}
        for sh in self.sheets:
            if not sh.patches and not sh.headers:
                continue
            sheet_changes: dict[tuple[int, int], object] = {}
            for (r, c), p in sh.patches.items():
                row = r + 1                    # 0 — заголовок, данные начинаются с 1
                if p[0] == "f":
                    sheet_changes[(row, c)] = ("formula", p[1], sh.value(r, c))
                else:
                    sheet_changes[(row, c)] = p[1]
            for c, name in sh.headers.items():
                sheet_changes[(0, c)] = name
            changes[sh.name] = sheet_changes
            kinds[sh.name] = {i: k for i, k in enumerate(sh.kinds)}
        return changes, kinds

    def _absorb_patches(self):
        """Правки становятся частью таблицы, история отмены очищается."""
        for sh in self.sheets:
            cols = [sh.col(c) for c in range(sh.ncols)]
            names = sh.column_names
            sh.table = pa.Table.from_arrays(cols, names=names)
            sh.patches.clear()
            sh.headers.clear()
            sh._cols.clear()
            sh._fcache.clear()
            sh._sums = None
        self.undo.clear()
        self.redo.clear()
        self.dirty = False

    # --- структурные правки (сохраняются только полной перезаписью)
    def _hollow_like(self, table: pa.Table, count: int) -> pa.Table:
        return pa.table({name: pa.nulls(count, type=table.column(name).type)
                         for name in table.column_names})

    def insert_rows(self, sheet_name: str, at: int, count: int = 1) -> int:
        s = self.sheet(sheet_name)
        at = max(0, min(at, s.nrows))
        count = max(1, int(count))
        table = s.table
        s.table = pa.concat_tables([table.slice(0, at), self._hollow_like(table, count), table.slice(at)])
        s.patches = {((r + count if r >= at else r), c): p for (r, c), p in s.patches.items()}
        self._after_structure(s)
        return count

    def delete_rows(self, sheet_name: str, at: int, count: int = 1) -> int:
        s = self.sheet(sheet_name)
        count = max(1, int(count))
        at = max(0, min(at, max(0, s.nrows - count)))
        table = s.table
        s.table = pa.concat_tables([table.slice(0, at), table.slice(at + count)])
        patches = {}
        for (r, c), p in s.patches.items():
            if at <= r < at + count:
                continue
            patches[(r - count if r >= at + count else r, c)] = p
        s.patches = patches
        self._after_structure(s)
        return count

    def insert_columns(self, sheet_name: str, at: int, count: int = 1) -> int:
        s = self.sheet(sheet_name)
        at = max(0, min(at, s.ncols))
        count = max(1, int(count))
        table = s.table
        empty = self._hollow_like(table, table.num_rows)
        names = list(table.column_names)
        cols = [table.column(i) for i in range(table.num_columns)]
        kinds = list(s.kinds)
        new_names, new_cols, new_kinds = [], [], []
        for i in range(count):
            base = f"Столбец {at + i + 1}"
            name, k = base, 1
            while name in names or name in new_names:
                k += 1
                name = f"{base} ({k})"
            new_names.append(name)
            new_cols.append(empty.column(0))
            new_kinds.append("text")
        s.table = pa.table({n: c for n, c in zip(names[:at] + new_names + names[at:],
                                                 cols[:at] + new_cols + cols[at:], strict=True)})
        s.kinds = kinds[:at] + new_kinds + kinds[at:]
        s.patches = {(r, c + count if c >= at else c): p for (r, c), p in s.patches.items()}
        self._after_structure(s)
        return count

    def delete_columns(self, sheet_name: str, at: int, count: int = 1) -> int:
        s = self.sheet(sheet_name)
        count = max(1, min(int(count), s.ncols - at))
        keep = [i for i in range(s.ncols) if not (at <= i < at + count)]
        s.table = s.table.select(keep)
        s.kinds = [s.kinds[i] for i in keep]
        s.patches = {(r, c - count if c >= at + count else c): p
                     for (r, c), p in s.patches.items() if not (at <= c < at + count)}
        self._after_structure(s)
        return count

    def _after_structure(self, s: Sheet) -> None:
        s._cols.clear()
        s._fcache.clear()
        s._sums = None
        self.structural = True
        self.dirty = True
        self.redo.clear()

    def save(self, target=None, backup=True, formats: dict | None = None) -> Path:
        import xlsxwriter

        target = Path(target).expanduser().resolve() if target else self.path
        if target.suffix.lower() == ".csv":
            self.export_csv(target)
            return target

        changes, kinds = self._collect_changes()
        can_patch = (
            not self.structural
            and bool(changes or formats)
            and self.path.suffix.lower() in (".xlsx", ".xlsm", ".xltx")
            and self.path.exists()
        )
        if can_patch:
            if backup and target.exists():
                shutil.copy2(target, target.with_suffix(target.suffix + ".bak"))
            by_sheet = {}
            for sheet_name, cols in (formats or {}).items():
                try:
                    s = self.sheet(sheet_name)
                except KeyError:
                    continue
                idx = {s.column_names.index(name): fmt for name, fmt in cols.items()
                       if name in s.column_names and fmt in {"int", "money", "pct", "date"}}
                if idx:
                    by_sheet[s.sheet_name if hasattr(s, "sheet_name") else sheet_name] = idx
            patch_save(self.path, target, changes, kinds, by_sheet,
                       {s.name: s.offset for s in self.sheets})
            self._absorb_patches()
            self.path = target
            return target

        # резервный путь: полная перезапись (csv → xlsx, файлы без правок в xlsx)
        if backup and target.exists():
            shutil.copy2(target, target.with_suffix(target.suffix + ".bak"))
        wb = xlsxwriter.Workbook(str(target), {"constant_memory": True,
                                               "default_date_format": "yyyy-mm-dd"})
        for sh in self.sheets:
            ws = wb.add_worksheet(sh.name[:31])
            for c, name in enumerate(sh.column_names):
                ws.write_string(0, c, name)
            date_idx = [c for c, k in enumerate(sh.kinds) if k == "date"]
            patches_by_row: dict[int, dict] = {}
            for (r, c), p in sh.patches.items():
                patches_by_row.setdefault(r, {})[c] = p

            def as_dt(v):
                if isinstance(v, str) and DATE_RE.match(v):
                    try:
                        return _dt.datetime.strptime(v, "%Y-%m-%d")
                    except ValueError:
                        return v
                return v

            base = 0
            for batch in sh.table.to_batches(max_chunksize=20000):
                data = batch.to_pydict()
                cols = [data[n] for n in batch.schema.names]
                for c in date_idx:
                    cols[c] = [as_dt(v) for v in cols[c]]
                for i in range(batch.num_rows):
                    r, rr = base + i, base + i + sh.offset
                    patches = patches_by_row.get(r)
                    if not patches:
                        ws.write_row(rr, 0, [None if v is None or v == "" else v for v in (col[i] for col in cols)])
                        continue
                    vals = [col[i] for col in cols]
                    for c, p in patches.items():
                        vals[c] = None if p[0] == "f" else (as_dt(p[1]) if c in date_idx else p[1])
                    ws.write_row(rr, 0, [None if v is None or v == "" else v for v in vals])
                    for c, p in patches.items():
                        if p[0] != "f":
                            continue
                        val = sh.value(r, c)
                        cached = None if (isinstance(val, str) and val.startswith("#")) else val
                        ws.write_formula(rr, c, p[1], None, cached)
                base += batch.num_rows
        wb.close()
        self._absorb_patches()
        self.path = target
        return target

    def export_csv(self, target, sheet_name=None, delimiter=";") -> Path:
        s = self.sheet(sheet_name)
        target = Path(target).expanduser().resolve()
        table = pa.table({name: s.col(i) for i, name in enumerate(s.column_names)})
        target.write_bytes(csv_bytes(table, delimiter))
        return target