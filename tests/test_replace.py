"""Корнер-кейсы поиска и замены: литералы, даты, формулы, числа, границы."""
from __future__ import annotations

import datetime as dt

import openpyxl
import pytest

from app.replace import as_number, replace_in_sheet
from app.store import Document


@pytest.fixture
def book(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Данные"
    ws.append(["Товар", "Цена", "Дата", "Текст"])
    rows = [
        ("Крем 100", 100, dt.date(2026, 11, 1), "акция 100 рублей"),
        ("Тоник", -5, dt.date(2026, 11, 2), "обычный"),
        ("Гель", 0, dt.date(2026, 11, 3), "ноль"),
        ("Пенка", 1234.5, dt.date(2026, 11, 4), "цена 1234,5"),
    ]
    for r in rows:
        ws.append(list(r))
    path = tmp_path / "book.xlsx"
    wb.save(path)
    return path


def _doc(book):
    return Document.open(book)


def test_replacement_is_literal_not_a_regex_template(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "100", r"\1$")
    assert res["changed"] >= 1
    assert doc.sheet("Данные").value(0, 0) == r"Крем \1$"


def test_dates_are_not_rewritten(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "2026", "2027")
    assert res["changed"] == 0
    assert res["dates"] >= 1
    assert doc.sheet("Данные").value(0, 2).startswith("2026-11-01")


def test_formula_cells_are_skipped(book):
    doc = _doc(book)
    doc.edit("Данные", 0, 3, "=B1*2")
    res = replace_in_sheet(doc, "Данные", "2", "9")
    sheet = doc.sheet("Данные")
    assert sheet.value(0, 3) != "=B9*9"          # формулу не переписали
    assert res["formulas"] >= 1 or sheet.patches.get((0, 3), ("v",))[0] == "f"


def test_find_equal_replace_reports_noop(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "100", "100")
    assert res["same"] is True and res["changed"] == 0


def test_numbers_compare_by_value_with_separators(book):
    doc = _doc(book)
    assert as_number("1 234,5") == pytest.approx(1234.5)
    res = replace_in_sheet(doc, "Данные", "1 234,5", "2000")
    assert res["changed"] == 1
    assert doc.sheet("Данные").value(3, 1) == 2000.0


def test_negative_number_can_be_replaced(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "-5", "7")
    assert res["changed"] == 1
    assert doc.sheet("Данные").value(1, 1) == 7.0


def test_number_without_numeric_replacement_is_skipped(book):
    """Числовые ячейки не портятся, если замена — текст; совпадения в тексте не мешают."""
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "0", "ноль")
    assert res["skipped"] >= 1
    assert doc.sheet("Данные").value(2, 1) == 0.0


def test_edits_made_by_user_are_found(book):
    doc = _doc(book)
    doc.edit("Данные", 2, 0, "Правка с иглой")
    res = replace_in_sheet(doc, "Данные", "иглой", "ниткой")
    assert res["changed"] >= 1
    assert "ниткой" in doc.sheet("Данные").value(2, 0)


def test_missing_text_gives_zero_changes(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "нет такого", "x")
    assert res == {"changed": 0, "skipped": 0, "formulas": 0, "dates": 0, "same": False, "dirty": False} or res["changed"] == 0


def test_undo_after_replace_restores_everything(book):
    doc = _doc(book)
    before = doc.sheet("Данные").value(0, 0)
    replace_in_sheet(doc, "Данные", "100", "777")
    assert doc.sheet("Данные").value(0, 0) != before
    res = doc.undo_last()
    assert res["count"] >= 2
    assert doc.sheet("Данные").value(0, 0) == before


def test_case_sensitivity(book):
    doc = _doc(book)
    strict = replace_in_sheet(doc, "Данные", "крем", "сыр", case=True)
    assert strict["changed"] == 0
    loose = replace_in_sheet(doc, "Данные", "крем", "сыр", case=False)
    assert loose["changed"] == 1
    assert doc.sheet("Данные").value(0, 0).startswith("сыр")


def test_empty_find_is_noop(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "", "x")
    assert res["changed"] == 0 and res["same"] is False
    assert not doc.is_dirty()


def test_text_can_be_deleted_by_empty_replacement(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "100", "")
    assert res["changed"] >= 1
    # хвостовой пробел срезается при правке ячейки — это поведение _coerce, не замена
    assert doc.sheet("Данные").value(0, 0) == "Крем"


def test_all_occurrences_in_one_cell_are_replaced(book):
    doc = _doc(book)
    doc.edit("Данные", 1, 3, "100 и ещё 100")
    replace_in_sheet(doc, "Данные", "100", "7")
    assert doc.sheet("Данные").value(1, 3) == "7 и ещё 7"


def test_numbers_match_exact_value_only(book):
    doc = _doc(book)
    res = replace_in_sheet(doc, "Данные", "1234", "9999")
    # 1234.5 — это не 1234: числовая ячейка не тронута
    assert doc.sheet("Данные").value(3, 1) == 1234.5
    # а в текстовой колонке «цена 1234,5» подстрока законно заменяется
    assert res["changed"] == 1


def test_numeric_looking_text_is_replaced_as_text(book):
    doc = _doc(book)
    doc.edit("Данные", 2, 3, "100")
    res = replace_in_sheet(doc, "Данные", "100", "200")
    assert res["changed"] >= 1
    assert doc.sheet("Данные").value(2, 3) == "200"


def test_column_of_nulls_does_not_break(book):
    doc = _doc(book)
    doc.edit("Данные", 0, 3, None)
    res = replace_in_sheet(doc, "Данные", "гель", "гель-2")
    assert res["changed"] == 1


def test_bulk_replace_asks_confirmation_before_touching_cells(book, monkeypatch):
    import app.replace as R

    monkeypatch.setattr(R, "CONFIRM_OVER", 1)
    doc = _doc(book)
    first = R.replace_in_sheet(doc, "Данные", "100", "777")
    assert first["changed"] == 0 and first["need_confirm"] >= 2
    assert not doc.is_dirty()
    forced = R.replace_in_sheet(doc, "Данные", "100", "777", force=True)
    assert forced["changed"] >= 2


def test_hard_limit_refuses_huge_replace(book, monkeypatch):
    import app.replace as R

    monkeypatch.setattr(R, "HARD_LIMIT", 1)
    doc = _doc(book)
    res = R.replace_in_sheet(doc, "Данные", "100", "777")
    assert res["too_many"] >= 2 and res["changed"] == 0
    assert not doc.is_dirty()
