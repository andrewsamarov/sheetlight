"""Разбор вопросов на естественном языке без модели.

Покрывает типовые запросы к таблице («сумма по столбцу X где Y = Z»,
«сколько строк с …», «за ноябрь») детерминированными правилами: 0 МБ, 0 мс,
работает офлайн. Сложные формулировки — на усмотрение опциональной модели.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

AGGREGATES = [
    (r"\b(сумм\w*|итог\w*|всего)\b", "sum"),
    (r"\b(средн\w*)\b", "avg"),
    (r"\b(сколько|кол-?во|количеств\w*)\b", "count"),
    (r"\b(максим\w*|макс\.?)\b", "max"),
    (r"\b(миним\w*|мин\.?)\b", "min"),
]
COMPARE = [
    (r"(>=|не меньше|не менее|больше или равно)", "gte"),
    (r"(<=|не больше|не более|меньше или равно)", "lte"),
    (r"(>|больше|выше|свыше)", "gt"),
    (r"(<|меньше|ниже)", "lt"),
    (r"(=|равно|равен|равна|это)", "eq"),
]
MONTHS = {
    "январ": 1, "феврал": 2, "март": 3, "апрел": 4, "ма": 5, "июн": 6,
    "июл": 7, "август": 8, "сентябр": 9, "октябр": 10, "ноябр": 11, "декабр": 12,
}


@dataclass
class Ask:
    text: str
    aggregate: str | None = None
    column: str | None = None
    filters: list[dict] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    confident: bool = True

    def to_dict(self) -> dict:
        return {"text": self.text, "aggregate": self.aggregate,
                "column": self.column, "filters": self.filters,
                "notes": self.notes, "confident": self.confident}


def _low(text: str) -> str:
    """Нижний регистр без обрезки пробелов — индексы должны совпадать с исходником."""
    return text.lower().replace("ё", "е")


def _norm(text: str) -> str:
    return _low(text).strip()


def _find_column(chunk: str, columns: list[dict]) -> tuple[str | None, str]:
    """Ищет самое длинное имя столбца в куске текста; возвращает (имя, остаток)."""
    best = None
    for col in columns:
        name = col["name"]
        low = _norm(name)
        if low and low in chunk and (best is None or len(name) > len(best[0])):
            best = (name, low)
    if not best:
        return None, chunk
    name, low = best
    idx = chunk.find(low)
    rest = (chunk[:idx] + " " + chunk[idx + len(low):]).strip()
    return name, rest


def _clean_value(raw: str) -> str:
    v = raw.strip(" ,.;:!?«»\"='")
    v = re.sub(r"^(это|равно|равен|равна)\s+", "", v)
    return v.strip(" ,.;:!?«»\"='")


def parse(text: str, columns: list[dict]) -> Ask:
    ask = Ask(text=text)
    low = _norm(text)

    for pattern, agg in AGGREGATES:
        if re.search(pattern, low):
            ask.aggregate = agg
            break

    # столбец для агрегата: «по столбцу X», «столбец X», иначе первое имя в тексте
    m = re.search(
        r"(?:по\s+столбцу|столбец|колонк[еи]|по\s+полю)\s*[«\"']?([^»\"',.]{2,60}?)"
        r"(?=\s+где\b|\s+при\b|\s+за\b|[,.]|$)", low)
    if m:
        name, _ = _find_column(m.group(1), columns)
        if name:
            ask.column = name
    if ask.column is None:
        name, _ = _find_column(low, columns)
        ask.column = name

    # «за ноябрь 2026» → фильтр по первой дате
    mm = re.search(r"\bза\s+([а-я]+)(?:\s+(\d{4}))?", low)
    if mm:
        month_word, year = mm.group(1), mm.group(2)
        month = next((num for stem, num in MONTHS.items() if month_word.startswith(stem)), None)
        date_col = next((c["name"] for c in columns if c.get("kind") == "date"), None)
        if month and date_col:
            y = int(year) if year else 2026
            start = f"{y}-{month:02d}-01"
            end_month = month + 1 if month < 12 else 1
            end_year = y if month < 12 else y + 1
            end = f"{end_year}-{end_month:02d}-01"
            ask.filters.append({"col": date_col, "op": "between", "values": [start, end]})
            ask.notes.append(f"период: {start} — до {end} (не включая)")

    # условия: «где <столбец> <оператор> <значение>»
    condition = re.split(r"\bгде\b|\bпри условии\b|\bи\b(?=\s*[А-Яа-я])", text, maxsplit=1)
    if len(condition) == 2:
        tail = condition[1]
        tail_low = _low(tail)
        col_name, rest = _find_column(tail_low, columns)
        if col_name:
            rest_low = tail_low
            for pattern, op in COMPARE:
                m2 = re.search(pattern, rest_low)
                if not m2:
                    continue
                after = tail[rest_low.find(m2.group(0)) + len(m2.group(0)):]
                value = _clean_value(after.split(",")[0].split(" и ")[0])
                if not value:
                    break
                kind = next((c.get("kind") for c in columns if c["name"] == col_name), "text")
                if kind == "num" or re.fullmatch(r"-?\d+(?:[.,]\d+)?", value.replace(" ", "")):
                    num = float(value.replace(" ", "").replace(",", "."))
                    if op == "eq":
                        ask.filters.append({"col": col_name, "op": "between", "values": [num, num]})
                    else:
                        ask.filters.append({"col": col_name, "op": op, "value": num})
                else:
                    ask.filters.append({"col": col_name, "op": "in", "values": [value]})
                break

    ask.confident = _check(ask, columns)
    return ask


GROUP_HINTS = ("по бренд", "по категор", "по склад", "по месяц", "по предмет",
               "сравн", "сгруппир", "топ-", "тренд", "динамик")


def _check(ask: Ask, columns: list[dict]) -> bool:
    """Проверка правдоподобия: лучше честно сказать «не понял», чем соврать."""
    kinds = {c["name"]: c.get("kind") for c in columns}
    low = _norm(ask.text)

    if any(h in low for h in GROUP_HINTS):
        ask.notes.append("похоже на группировку/сравнение — правила этого не умеют")
        return False
    if ask.aggregate in ("sum", "avg", "max", "min"):
        if not ask.column:
            ask.notes.append("не понял, по какому столбцу считать")
            return False
        if kinds.get(ask.column) != "num":
            ask.notes.append(f"«{ask.column}» — не числовой столбец, считать нечего")
            return False
    if ask.aggregate is None and not ask.filters:
        ask.notes.append("не нашёл ни действия, ни условий")
        return False
    return True