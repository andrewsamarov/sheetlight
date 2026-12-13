"""Поиск и замена по листу: текст — подстрокой, числа — по значению.

Правила, от которых зависит поведение:
- текст заменяется литерально: `\\1`, `$` и регулярные символы в замене не
  имеют спец-смысла;
- числа сравниваются как значения (`100`, `100.0`, `100,0`, `1 00` — одно и то же)
  и заменяются только числом; замена нечислом не портит ячейку, а считается
  пропущенной;
- колонки-даты и ячейки с формулами не трогаем: замена подстроки в ISO-дате
  ломает значение, а замена в формуле убивает формулу;
- правки пользователя видны: если ячейка уже правилась, сравниваем её текущее
  значение, а не исходное из файла.
"""
from __future__ import annotations

import re

import pyarrow as pa
import pyarrow.compute as pc

from .store import Document


def as_number(text: object) -> float | None:
    cleaned = str(text).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _literal(text: str, pattern: str, replace: str, flags: int = 0) -> str:
    """Замена без интерпретации `\\1` и `$` как групп регулярки."""
    return re.sub(pattern, lambda _m: replace, text, flags=flags)


CONFIRM_OVER = 20_000     # больше — спрашиваем подтверждение
HARD_LIMIT = 100_000      # больше — отказываем: правки живут в памяти и в undo


def count_matches(doc: Document, sheet_name: str, find: str, case: bool = False) -> int:
    """Сколько ячеек затронет замена — до всяких правок."""
    sheet = doc.sheet(sheet_name)
    find_num = as_number(find)
    total = 0
    for ci in range(sheet.ncols):
        column = sheet.table.column(ci)
        if sheet.kinds[ci] == "date":
            continue
        patches = {r: p for (r, c), p in sheet.patches.items() if c == ci}
        if pa.types.is_string(column.type) or pa.types.is_large_string(column.type):
            hit = set(pc.indices_nonzero(
                pc.match_substring(column, find, ignore_case=not case)).to_pylist())
            hit |= {r for r, p in patches.items()
                    if p[0] == "v" and isinstance(p[1], str) and _hit(p[1], find, case)}
            total += len([r for r in hit if not (r in patches and patches[r][0] == "f")])
        elif find_num is not None and (pa.types.is_integer(column.type) or pa.types.is_floating(column.type)):
            try:
                mask = pc.equal(pc.cast(column, pa.float64()), pa.scalar(find_num, pa.float64()))
                total += int(pc.sum(pc.cast(mask, pa.int64())).as_py() or 0)
            except Exception:  # noqa: BLE001
                pass
        if total > HARD_LIMIT:
            return total
    return total


def replace_in_sheet(doc: Document, sheet_name: str, find: str,
                     replace: str, case: bool = False,
                     force: bool = False) -> dict:
    find = str(find or "")
    replace = str(replace or "")
    if not find:
        return {"changed": 0, "skipped": 0, "formulas": 0, "dates": 0, "same": False}
    if find == replace:
        return {"changed": 0, "skipped": 0, "formulas": 0, "dates": 0, "same": True}

    matched = count_matches(doc, sheet_name, find, case)
    if matched > HARD_LIMIT:
        return {"changed": 0, "skipped": 0, "formulas": 0, "dates": 0, "same": False,
                "too_many": matched, "limit": HARD_LIMIT}
    if matched > CONFIRM_OVER and not force:
        return {"changed": 0, "skipped": 0, "formulas": 0, "dates": 0, "same": False,
                "need_confirm": matched}

    find_num = as_number(find)
    replace_num = as_number(replace) if replace else None
    flags = 0 if case else re.IGNORECASE
    pattern = re.escape(find)

    sheet = doc.sheet(sheet_name)
    doc.begin_group()
    changed = skipped = formulas = dates = 0

    for ci in range(sheet.ncols):
        column = sheet.table.column(ci)
        kind = sheet.kinds[ci]
        if kind == "date":
            dates += 1
            continue
        patches = {r: p for (r, c), p in sheet.patches.items() if c == ci}

        if pa.types.is_string(column.type) or pa.types.is_large_string(column.type):
            candidates = set(pc.indices_nonzero(
                pc.match_substring(column, find, ignore_case=not case)).to_pylist())
            candidates |= {r for r, p in patches.items()
                           if p[0] == "v" and isinstance(p[1], str) and _hit(p[1], find, case)}
            for r in sorted(candidates):
                patch = patches.get(r)
                if patch and patch[0] == "f":
                    formulas += 1
                    continue
                current = sheet.value(r, ci)
                if not isinstance(current, str) or not _hit(current, find, case):
                    continue
                updated = _literal(current, pattern, replace, flags)
                if updated != current:
                    doc.edit(sheet_name, r, ci, updated)
                    changed += 1
            continue

        numeric = pa.types.is_integer(column.type) or pa.types.is_floating(column.type)
        if not numeric or find_num is None:
            continue
        candidates = set()
        try:
            mask = pc.equal(pc.cast(column, pa.float64()), pa.scalar(find_num, pa.float64()))
            candidates |= set(pc.indices_nonzero(mask).to_pylist())
        except Exception:  # noqa: BLE001
            pass
        for r, p in patches.items():
            if p[0] == "f":
                if as_number(sheet.value(r, ci)) == find_num:
                    formulas += 1
                    candidates.add(r)
                continue
            if as_number(p[1]) == find_num:
                candidates.add(r)
        for r in sorted(candidates):
            patch = patches.get(r)
            if patch and patch[0] == "f":
                continue
            if replace_num is None:
                skipped += 1
                continue
            doc.edit(sheet_name, r, ci, replace_num)
            changed += 1

    return {"changed": changed, "skipped": skipped, "formulas": formulas,
            "dates": dates, "same": False}


def _hit(value: str, find: str, case: bool) -> bool:
    return find in value if case else find.lower() in value.lower()
