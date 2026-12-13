"""Общие фикстуры: маленькие синтетические файлы, изоляция кэша."""
from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl
import pytest

from app import store


@pytest.fixture(autouse=True)
def isolated_cache(tmp_path, monkeypatch):
    """Кэш parquet не должен попадать в репозиторий во время тестов."""
    cache = tmp_path / "cache"
    cache.mkdir(exist_ok=True)
    monkeypatch.setattr(store, "CACHE", cache)
    yield


@pytest.fixture
def sample_xlsx(tmp_path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Данные"
    ws.append(["Товар", "Категория", "Цена", "Дата", "Бренд"])
    rows = [
        ("Крем", "Уход", 1234.5, dt.date(2026, 11, 1), "Север"),
        ("Тоник", "Уход", 890.0, dt.date(2026, 11, 2), "Верста"),
        ("Сыворотка", "Уход", 2190.25, dt.date(2026, 11, 3), "Север"),
        ("Гель", "Гигиена", 450.0, dt.date(2026, 11, 4), ""),
        ("Пенка", "Гигиена", None, dt.date(2026, 11, 5), "Север"),
    ]
    for r in rows:
        ws.append(list(r))
    path = tmp_path / "sample.xlsx"
    wb.save(path)
    return path


@pytest.fixture
def title_row_xlsx(tmp_path) -> Path:
    """Как в отчётах с титульной строкой: шапка ниже первой строки."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Общая информация"
    ws.append(["Детальный отчёт по доходам"])
    path = tmp_path / "title.xlsx"

    ws2 = wb.create_sheet("Детальная информация")
    ws2.append(["Детальный отчёт по доходам"])
    ws2.append(["Артикул", "Название", "Итог, ₽"])
    for i in range(40):
        ws2.append([f"ART{i}", f"Товар {i}", 100.0 + i])
    wb.save(path)
    return path


@pytest.fixture
def sample_csv(tmp_path) -> Path:
    path = tmp_path / "sample.csv"
    path.write_text(
        "Товар;Цена;Дата\n"
        "Крем;1 234,50;2026-11-01\n"
        "Тоник;89,90;2026-11-02\n"
        '"Гель, синий";450.75;2026-11-03\n',
        encoding="utf-8",
    )
    return path
