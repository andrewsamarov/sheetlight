#!/usr/bin/env python3
"""Демо-файл для README и примеров: синтетика, ничего личного.

    python3 scripts/make_demo.py demo/demo.xlsx
"""
from __future__ import annotations

import datetime as dt
import random
import sys
from pathlib import Path

import xlsxwriter

PROJECTS = ["Портал", "Склад", "Отчёты", "Интеграция", "Обучение"]
TASKS = ["Анализ требований", "Прототип", "Вёрстка", "Тесты", "Ревью", "Документация"]
PEOPLE = ["Анна", "Борис", "Вера", "Глеб", "Дарья", "Егор"]
STAGES = ["План", "В работе", "Ревью", "Готово"]


def main(out: str) -> None:
    path = Path(out)
    path.parent.mkdir(parents=True, exist_ok=True)
    rnd = random.Random(7)
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Учёт часов")

    head = wb.add_format({"bold": True, "bg_color": "#F2F4F7", "border": 1, "align": "center"})
    money = wb.add_format({"num_format": "# ##0.00 ₽"})
    date_fmt = wb.add_format({"num_format": "dd.mm.yyyy"})

    columns = ["Проект", "Задача", "Исполнитель", "Этап", "Дата",
               "Часы", "Ставка, ₽", "Стоимость, ₽"]
    for c, name in enumerate(columns):
        ws.write(0, c, name, head)
    ws.set_column(0, 0, 14)
    ws.set_column(1, 1, 26)
    ws.set_column(2, 3, 16)
    ws.set_column(4, 4, 12)
    ws.set_column(5, 5, 8)
    ws.set_column(6, 7, 16)

    for r in range(1, 201):
        row = r + 1
        hours = rnd.choice([2, 4, 6, 8, 3, 5])
        rate = rnd.choice([2500, 3200, 4000, 4800, 6000])
        ws.write_string(r, 0, rnd.choice(PROJECTS))
        ws.write_string(r, 1, rnd.choice(TASKS))
        ws.write_string(r, 2, rnd.choice(PEOPLE))
        ws.write_string(r, 3, rnd.choice(STAGES))
        ws.write_datetime(r, 4, dt.datetime(2026, 11, 1) + dt.timedelta(days=r // 7), date_fmt)
        ws.write_number(r, 5, hours)
        ws.write_number(r, 6, rate, money)
        ws.write_formula(r, 7, f"=F{row}*G{row}", money, hours * rate)

    ws.freeze_panes(1, 0)
    wb.close()
    print(f"готово: {path} ({path.stat().st_size // 1024} КБ)")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "demo/demo.xlsx")
