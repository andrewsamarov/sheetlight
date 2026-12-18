"""Точечная правка xlsx: значения меняются, оформление остаётся."""
from __future__ import annotations

import datetime as dt
import zipfile

import openpyxl
import pytest
from openpyxl.styles import Alignment, Font, PatternFill

from app.xlsx_patch import save_patched

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


@pytest.fixture
def styled_xlsx(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Данные"
    ws["A1"] = "Товар"
    ws["B1"] = "Цена"
    ws["C1"] = "Дата"
    for r in range(2, 12):
        ws.cell(row=r, column=1, value=f"Товар {r}")
        ws.cell(row=r, column=2, value=100 * r)
        ws.cell(row=r, column=3, value=dt.date(2026, 11, r - 1))
        ws.cell(row=r, column=3).number_format = "yyyy-mm-dd"
    ws["A2"].font = Font(bold=True, color="FF0000")
    ws["A2"].fill = PatternFill("solid", fgColor="FFFF00")
    ws["B2"].number_format = "# ##0.00"
    ws["D2"] = "=B2*2"
    ws.column_dimensions["A"].width = 30
    ws.merge_cells("E1:F1")
    ws["E1"] = "объединено"
    ws["E1"].alignment = Alignment(horizontal="center")
    path = tmp_path / "styled.xlsx"
    wb.save(path)
    return path


def test_values_are_patched_and_styles_survive(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(1, 0): "Новый товар", (1, 1): 999.5}})

    wb = openpyxl.load_workbook(out)
    ws = wb["Данные"]
    assert ws["A2"].value == "Новый товар"
    assert ws["B2"].value == pytest.approx(999.5)
    # оформление на месте
    assert ws["A2"].font.bold is True
    assert ws["A2"].font.color.rgb in ("00FF0000", "FFFF0000")
    assert ws["A2"].fill.fgColor.rgb in ("00FFFF00", "FFFFFF00")
    assert ws["B2"].number_format == "# ##0.00"
    assert ws.column_dimensions["A"].width == 30
    assert "E1:F1" in [str(r) for r in ws.merged_cells.ranges]
    assert ws["E1"].value == "объединено"


def test_untouched_rows_keep_values(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(1, 0): "Правка"}})
    ws = openpyxl.load_workbook(out)["Данные"]
    assert ws["A5"].value == "Товар 5"
    assert ws["B5"].value == 500


def test_formula_written_with_cached_value(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(1, 3): ("formula", "=B2*3", 2998.5)}})

    ws_formula = openpyxl.load_workbook(out)["Данные"]
    assert ws_formula["D2"].value == "=B2*3"

    ws_values = openpyxl.load_workbook(out, data_only=True)["Данные"]
    assert ws_values["D2"].value == pytest.approx(2998.5)


def test_date_cell_stays_date(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(1, 2): "2027-01-15"}})
    ws = openpyxl.load_workbook(out, data_only=True)["Данные"]
    assert ws["C2"].value.date() == dt.date(2027, 1, 15)
    assert ws["C2"].number_format == "yyyy-mm-dd"


def test_strings_with_markup(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    tricky = 'ООО "Ромашка" & <партнёр>'
    save_patched(styled_xlsx, out, {"Данные": {(1, 0): tricky}})
    ws = openpyxl.load_workbook(out)["Данные"]
    assert ws["A2"].value == tricky


def test_new_cell_in_row_is_inserted(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(1, 7): "новый столбец"}})
    ws = openpyxl.load_workbook(out)["Данные"]
    assert ws["H2"].value == "новый столбец"


def test_clearing_value_removes_cell(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(1, 0): None}})
    ws = openpyxl.load_workbook(out)["Данные"]
    assert ws["A2"].value is None
    assert ws["A3"].value == "Товар 3"


def test_calc_pr_forced(styled_xlsx, tmp_path):
    out = tmp_path / "out.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(1, 1): 1.0}})
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/workbook.xml").decode()
    assert "fullCalcOnLoad" in xml


def test_large_workbook_is_fast(tmp_path):
    """100 тыс. строк: правка одного десятка ячеек должна быть быстрой."""
    import time

    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Данные")
    ws.append(["A", "B", "C"])
    for i in range(100_000):
        ws.append([i, f"строка {i}", i * 1.5])
    src = tmp_path / "big.xlsx"
    wb.save(src)

    out = tmp_path / "big_out.xlsx"
    changes = {"Данные": {(r + 1, 1): f"правка {r}" for r in range(0, 10)}}
    t = time.time()
    save_patched(src, out, changes)
    elapsed = time.time() - t
    assert elapsed < 5, f"слишком медленно: {elapsed:.1f}с"

    ws_out = openpyxl.load_workbook(out, read_only=True)["Данные"]
    rows = list(ws_out.iter_rows(min_row=2, max_row=3, values_only=True))
    assert rows[0][1] == "правка 0"

def test_number_formats_are_written_to_file(styled_xlsx, tmp_path):
    from app.xlsx_patch import save_patched

    out = tmp_path / "formatted.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(0, 1): 1500.0}},
                 formats_by_sheet={"Данные": {1: "money", 0: "int"}})
    wb = openpyxl.load_workbook(out)
    ws = wb["Данные"]
    assert "₽" in ws.cell(row=2, column=2).number_format
    assert ws.cell(row=2, column=1).number_format == "0"
    # оформление исходника не потеряно
    assert ws["A2"].font.bold is True
    assert ws.column_dimensions["A"].width == 30
    wb.close()

def test_header_can_be_renamed(styled_xlsx, tmp_path):
    out = tmp_path / "renamed.xlsx"
    save_patched(styled_xlsx, out, {"Данные": {(0, 0): "Наименование"}})
    ws = openpyxl.load_workbook(out)["Данные"]
    assert ws["A1"].value == "Наименование"
    assert ws["A2"].value == "Товар 2"
    assert ws["A2"].font.bold is True          # оформление соседних ячеек не тронуто