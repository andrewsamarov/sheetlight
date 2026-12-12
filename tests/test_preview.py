"""Предпросмотр: первые строки читаются без полного разбора книги."""
from __future__ import annotations

import datetime as dt

import openpyxl
import pytest

from app import preview
from app.store import Document


@pytest.fixture
def small_xlsx(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Данные"
    ws.append(["Товар", "Цена", "Дата"])
    for r in range(2, 32):
        ws.cell(row=r, column=1, value=f"Товар {r}")
        ws.cell(row=r, column=2, value=100 * r)
        ws.cell(row=r, column=3, value=dt.date(2026, 11, 1))
    ws["A2"].font = openpyxl.styles.Font(bold=True)
    ws["D2"] = "=B2*2"
    path = tmp_path / "small.xlsx"
    wb.save(path)
    return path


def test_first_rows_reads_header_and_values(small_xlsx):
    name, rows = preview.read_first_rows(small_xlsx, max_rows=5)
    assert name == "Данные"
    assert len(rows) == 5
    names, data = preview.to_grid(rows)
    assert names[:3] == ["Товар", "Цена", "Дата"]
    assert data[0][0] == "Товар 2"
    assert data[0][1] == 200.0


def test_preview_document_marks_itself(small_xlsx):
    doc = Document.open_preview(small_xlsx, max_rows=10)
    assert doc.preview is True
    meta = doc.meta()
    assert meta["preview"] is True
    assert meta["sheets"][0]["rows"] == 9  # 10 строк минус заголовок
    assert meta["sheets"][0]["cols"][0]["name"] == "Товар"


def test_full_open_is_not_preview(small_xlsx):
    doc = Document.open(small_xlsx)
    assert doc.preview is False
    assert doc.meta()["preview"] is False
