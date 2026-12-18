"""Запросы к листу: фильтры по значениям, сортировка, суммы, поиск."""
from __future__ import annotations

import json
import re
import threading
from typing import Any

import pyarrow as pa
import pyarrow.compute as pc

from .store import Sheet

OPS = ("in", "between", "contains", "notempty", "gt", "gte", "lt", "lte", "eq")


def _as_float(v):
    try:
        return float(str(v).replace("\u00a0", "").replace(" ", "").replace(",", "."))
    except (TypeError, ValueError):
        return None


def _mask_for(sheet: Sheet, col_idx: int, spec: dict):
    kind = sheet.kinds[col_idx]
    col = sheet.col(col_idx)
    op = spec.get("op")

    if op == "in":
        vals = spec.get("v") or []
        if not vals:
            return None
        want_null = any(v is None for v in vals)
        vals = [v for v in vals if v is not None]
        if kind in ("num", "bool"):
            nums = [x for x in (_as_float(v) for v in vals) if x is not None]
            arr = pc.cast(col, pa.float64())
            m = pc.is_in(arr, value_set=pa.array(nums, pa.float64())) if nums else pc.is_null(arr)
        elif kind == "date":
            m = pc.is_in(pc.cast(col, pa.string()), value_set=pa.array([str(v) for v in vals], pa.string()))
        else:
            m = pc.is_in(pc.cast(col, pa.string()), value_set=pa.array([str(v) for v in vals], pa.string()))
        if want_null:
            m = pc.or_(pc.fill_null(m, False), pc.is_null(col))
        return m

    if op == "between":
        lo, hi = (spec.get("v") or [None, None])[:2]
        arr = pc.cast(col, pa.float64())
        masks = []
        if lo not in (None, "", False):
            x = _as_float(lo)
            if x is not None:
                masks.append(pc.greater_equal(arr, x))
        if hi not in (None, "", False):
            x = _as_float(hi)
            if x is not None:
                masks.append(pc.less_equal(arr, x))
        if not masks:
            return None
        m = masks[0]
        for x in masks[1:]:
            m = pc.and_(m, x)
        return m

    if op == "contains":
        needle = spec.get("v")
        if needle in (None, ""):
            return None
        return _ci_contains(col, str(needle))

    if op == "notempty":
        text = pc.cast(col, pa.string())
        return pc.and_(pc.is_valid(col), pc.not_equal(pc.fill_null(text, ""), ""))

    if op in ("gt", "gte", "lt", "lte", "eq"):
        x = _as_float(spec.get("v"))
        if x is None:
            return None
        arr = pc.cast(col, pa.float64())
        fn = {"gt": pc.greater, "gte": pc.greater_equal, "lt": pc.less,
              "lte": pc.less_equal, "eq": pc.equal}[op]
        return fn(arr, x)

    return None


def apply_filters(sheet: Sheet, filters: dict[str, dict], q: str = "") -> pa.Table:
    if not filters and not q and not sheet.patches:
        return sheet.table                      # без правок и фильтров копия не нужна
    table = pa.Table.from_arrays([sheet.col(c) for c in range(sheet.ncols)],
                                 names=sheet.column_names)
    masks = []
    for key, spec in (filters or {}).items():
        try:
            c = sheet.col_index(key)
        except KeyError:
            continue
        if spec.get("op") not in OPS:
            continue
        m = _mask_for(sheet, c, spec)
        if m is not None:
            masks.append(pc.fill_null(m, False))
    if q:
        masks.append(_search_mask(sheet, q))
    if not masks:
        return table
    m = masks[0]
    for x in masks[1:]:
        m = pc.and_(m, x)
    return table.filter(pc.fill_null(m, False))


def sort_order(table: pa.Table, col: str | None, direction: str = "asc",
               sorts: list[dict] | None = None) -> pa.Array | None:
    """Индексы сортировки вместо копии таблицы: 143k строк — это 1 МБ, а не 300."""
    keys = []
    if sorts:
        for s in sorts:
            name = s.get("col")
            if name in table.column_names:
                keys.append((name, "descending" if s.get("dir") == "desc" else "ascending"))
    elif col and col in table.column_names:
        keys.append((col, "ascending" if direction != "desc" else "descending"))
    if not keys:
        return None
    return pc.sort_indices(table, sort_keys=keys, null_placement="at_end")


def sort_table(table: pa.Table, col: str | None, direction: str = "asc",
               sorts: list[dict] | None = None) -> pa.Table:
    """Одна колонка или список сортировок [{col, dir}] по приоритету."""
    keys = []
    if sorts:
        for s in sorts:
            name = s.get("col")
            if name in table.column_names:
                order = "descending" if s.get("dir") == "desc" else "ascending"
                keys.append((name, order))
    elif col and col in table.column_names:
        keys.append((col, "ascending" if direction != "desc" else "descending"))
    if not keys:
        return table
    idx = pc.sort_indices(table, sort_keys=keys, null_placement="at_end")
    return table.take(idx)


def sums(table: pa.Table, kinds: dict[str, str]) -> dict[str, float | None]:
    out = {}
    for name, kind in kinds.items():
        if kind != "num":
            continue
        try:
            out[name] = pc.sum(pc.cast(table.column(name), pa.float64())).as_py()
        except Exception:
            out[name] = None
    return out


def distinct_values(sheet: Sheet, col: str, limit: int = 5000) -> dict:
    idx = sheet.col_index(col)
    # значения показываем из всего столбца (без фильтра этого столбца)
    table = pa.Table.from_arrays([sheet.col(c) for c in range(sheet.ncols)],
                                 names=sheet.column_names)
    vc = pc.value_counts(table.column(col))
    rows = vc.to_pylist()
    rows.sort(key=lambda d: (-d["counts"], str(d["values"])))
    total = len(rows)
    return {"values": rows[:limit], "total": total, "truncated": total > limit, "kind": sheet.kinds[idx]}


def _release_memory() -> None:
    """Arrow/jemalloc не отдаёт освобождённые блоки ОС сам — просим явно."""
    try:
        import pyarrow as pa

        pa.default_memory_pool().release_unused()
    except Exception:  # noqa: BLE001
        pass


DATE_ISO = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
DATE_RU = re.compile(r"^(\d{2})\.(\d{2})\.(\d{4})$")
DATE_RU_SHORT = re.compile(r"^(\d{2})\.(\d{2})$")


def _ci_contains(col, needle: str):
    """Подстрока без учёта регистра, включая кириллицу (Arrow игнорирует только ASCII)."""
    text = col if pa.types.is_string(col.type) else pc.cast(col, pa.string())
    return pc.fill_null(pc.match_substring(pc.utf8_lower(text), needle.lower()), False)


def _search_mask(sheet: Sheet, needle: str):
    """Поиск по всем столбцам: текст, числа (равенство) и даты в обоих форматах."""
    needle = needle.strip()
    if not needle:
        return pc.fill_null(pc.array([False] * sheet.nrows), False)
    needle_num = None
    if re.fullmatch(r"[-+]?[\d\s]+(?:[.,]\d+)?", needle):
        needle_num = _as_float(needle)
    date_variants = []
    m_ru = DATE_RU.match(needle)
    if m_ru:
        date_variants.append(f"{m_ru.group(3)}-{m_ru.group(2)}-{m_ru.group(1)}")
    m_short = DATE_RU_SHORT.match(needle)
    if m_short:
        date_variants.append(f"-{m_short.group(2)}-{m_short.group(1)}")

    subs = []
    for c in range(sheet.ncols):
        col = sheet.col(c)
        kind = sheet.kinds[c]
        if kind == "num":
            if needle_num is None:
                continue
            subs.append(pc.fill_null(pc.equal(pc.cast(col, pa.float64()), needle_num), False))
            continue
        if not pa.types.is_string(col.type):
            continue
        m = _ci_contains(col, needle)
        for variant in date_variants:
            m = pc.or_(m, _ci_contains(col, variant))
        subs.append(pc.fill_null(m, False))
    if not subs:
        return pc.fill_null(pc.array([False] * sheet.nrows), False)
    out = subs[0]
    for x in subs[1:]:
        out = pc.or_(out, x)
    return out


class QueryCache:
    """LRU по числу результатов и по суммарной памяти (иначе 8 копий листа = ГиБ)."""

    def __init__(self, size: int = 6, budget_bytes: int = 128 * 1024 * 1024):
        self.size = size
        self.budget = budget_bytes
        self.data: dict[str, Any] = {}
        self.sizes: dict[str, int] = {}
        self.order: list[str] = []
        self.lock = threading.Lock()

    @property
    def used(self) -> int:
        return sum(self.sizes.values())

    def key(self, sheet: str, filters: dict, sort_col, direction, q, sorts=None) -> str:
        return json.dumps([sheet, filters, sort_col, direction, q, sorts], sort_keys=True, ensure_ascii=False)

    def get(self, k):
        with self.lock:
            return self.data.get(k)

    def clear(self):
        with self.lock:
            self.data.clear()
            self.sizes.clear()
            self.order.clear()

    def put(self, k, v):
        weight = int(v.get("weight", 0)) if isinstance(v, dict) else 0
        with self.lock:
            if k in self.data:
                self.order.remove(k)
            self.data[k] = v
            self.sizes[k] = weight
            self.order.append(k)
            dropped = False
            while self.order and (len(self.order) > self.size or self.used > self.budget):
                if len(self.order) == 1:
                    break                      # единственный результат не выбрасываем
                old = self.order.pop(0)
                self.data.pop(old, None)
                self.sizes.pop(old, None)
                dropped = True
        if dropped:
            _release_memory()