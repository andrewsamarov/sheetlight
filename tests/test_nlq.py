"""Разбор вопросов без модели: типовые формулировки."""
from app.nlq import parse

COLUMNS = [
    {"name": "Бренд", "kind": "text"},
    {"name": "Предмет", "kind": "text"},
    {"name": "Цена розничная", "kind": "num"},
    {"name": "Дата продажи", "kind": "date"},
    {"name": "К перечислению Продавцу", "kind": "num"},
]


def test_sum_by_column_name():
    a = parse("Сумма по столбцу «К перечислению Продавцу»", COLUMNS)
    assert a.aggregate == "sum"
    assert a.column == "К перечислению Продавцу"


def test_average():
    a = parse("среднее по столбцу Цена розничная", COLUMNS)
    assert a.aggregate == "avg"
    assert a.column == "Цена розничная"


def test_count_rows():
    a = parse("Сколько строк в таблице", COLUMNS)
    assert a.aggregate == "count"


def test_filter_equals_text():
    a = parse("сумма где Бренд = Гельтек", COLUMNS)
    assert a.aggregate == "sum"
    assert {"col": "Бренд", "op": "in", "values": ["Гельтек"]} in a.filters


def test_filter_greater_number():
    a = parse("сумма где Цена розничная больше 1000", COLUMNS)
    assert a.column == "Цена розничная"
    assert a.filters and a.filters[0]["op"] == "gt"
    assert a.filters[0]["value"] == 1000


def test_filter_less_or_equal():
    a = parse("количество где Цена розничная не больше 500", COLUMNS)
    assert a.aggregate == "count"
    assert a.filters[0]["op"] == "lte"
    assert a.filters[0]["value"] == 500


def test_period_by_month():
    a = parse("сумма за ноябрь 2026", COLUMNS)
    assert a.filters[0]["col"] == "Дата продажи"
    assert a.filters[0]["values"] == ["2026-11-01", "2026-12-01"]


def test_no_aggregate_no_filters():
    a = parse("просто посмотреть таблицу", COLUMNS)
    assert a.aggregate is None
    assert a.filters == []


def test_column_found_in_question_without_keyword():
    a = parse("сколько было по Бренд", COLUMNS)
    assert a.aggregate == "count"
    assert a.column == "Бренд"