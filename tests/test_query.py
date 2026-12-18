"""Запросы: фильтры, сортировка, суммы, значения столбца."""
import pytest

from app import query
from app.store import Document


@pytest.fixture
def doc(sample_xlsx):
    return Document.open(sample_xlsx)


def values(table, column):
    return table.column(column).to_pylist()


def test_filter_in_values(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {"Бренд": {"op": "in", "v": ["Север"]}})
    assert table.num_rows == 3
    assert set(values(table, "Бренд")) == {"Север"}


def test_filter_includes_empty(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {"Бренд": {"op": "in", "v": ["", None]}})
    assert table.num_rows == 1
    assert values(table, "Товар") == ["Гель"]


def test_filter_between(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {"Цена": {"op": "between", "v": [500, 1500]}})
    assert table.num_rows == 2
    assert sorted(values(table, "Цена")) == [890.0, 1234.5]


def test_filter_contains(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {"Товар": {"op": "contains", "v": "крем"}})
    assert table.num_rows == 1


def test_filter_notempty(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {"Бренд": {"op": "notempty"}})
    assert table.num_rows == 4


def test_two_filters_and(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {
        "Бренд": {"op": "in", "v": ["Север"]},
        "Цена": {"op": "between", "v": [0, 2000]},
    })
    assert table.num_rows == 1


def test_global_search(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {}, q="гигиена")
    assert table.num_rows == 2


def test_sort_nulls_last(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {})
    asc = query.sort_table(table, "Цена", "asc")
    assert values(asc, "Цена")[0] == 450.0
    assert values(asc, "Цена")[-1] is None
    desc = query.sort_table(table, "Цена", "desc")
    assert values(desc, "Цена")[0] == 2190.25


def test_sums(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {})
    kinds = {name: sheet.kinds[i] for i, name in enumerate(sheet.column_names)}
    total = query.sums(table, kinds)
    assert total["Цена"] == pytest.approx(1234.5 + 890 + 2190.25 + 450)


def test_distinct_values(doc):
    sheet = doc.sheets[0]
    data = query.distinct_values(sheet, "Бренд")
    counts = {str(v["values"]): v["counts"] for v in data["values"]}
    assert counts["Север"] == 3
    assert data["total"] == 3


def test_multi_sort_by_two_keys(sample_xlsx):
    from app.store import Document

    doc = Document.open(sample_xlsx)
    s = doc.sheets[0]
    out = query.sort_table(s.table, None, "asc",
                           [{"col": "Категория", "dir": "asc"}, {"col": "Цена", "dir": "desc"}])
    cats = out.column("Категория").to_pylist()
    prices = out.column("Цена").to_pylist()
    assert cats[0] == "Гигиена"
    # внутри «Гигиена» цена по убыванию
    assert prices[0] >= (prices[1] or 0)


def test_sort_order_is_indices_not_a_copy(sample_xlsx):
    from app.store import Document

    doc = Document.open(sample_xlsx)
    s = doc.sheets[0]
    order = query.sort_order(s.table, "Цена", "desc")
    assert order is not None and len(order) == s.nrows
    assert order.nbytes <= s.nrows * 8            # индексы, а не копия таблицы
    assert query.sort_order(s.table, None, "asc") is None


def test_query_cache_evicts_by_memory_budget():
    cache = query.QueryCache(size=10, budget_bytes=10)
    cache.put("a", {"weight": 8})
    cache.put("b", {"weight": 8})
    assert cache.get("a") is None                 # вылетело по бюджету
    assert cache.get("b") is not None
    assert cache.used <= 10 or len(cache.order) == 1

def test_search_finds_numbers_in_numeric_columns(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {}, q="1234.5")
    assert table.num_rows == 1
    assert values(table, "Товар") == ["Крем"]


def test_search_finds_ru_dates(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {}, q="02.11.2026")
    assert table.num_rows == 1
    assert values(table, "Товар") == ["Тоник"]


def test_search_finds_iso_dates(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {}, q="2026-11-03")
    assert table.num_rows == 1


def test_search_short_date(doc):
    sheet = doc.sheets[0]
    table = query.apply_filters(sheet, {}, q="04.11")
    assert table.num_rows == 1
