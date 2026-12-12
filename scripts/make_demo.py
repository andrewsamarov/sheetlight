#!/usr/bin/env python3
"""Демо-файл для README и примеров: синтетические данные, без реальных выгрузок.

    python3 scripts/make_demo.py demo/demo.xlsx
"""
from __future__ import annotations

import datetime as dt
import random
import sys
from pathlib import Path

import xlsxwriter

CATS = ["Уход за лицом", "Уход за телом", "Волосы", "Макияж", "Гигиена"]
BRANDS = ["Север", "Лагуна", "Тайга", "Ветер", "Янтарь"]
WAREHOUSES = ["Коледино", "Электросталь", "Казань", "Краснодар"]
DOCS = ["Продажа", "Возврат"]


def main(out: str) -> None:
    path = Path(out)
    path.parent.mkdir(parents=True, exist_ok=True)
    rnd = random.Random(7)
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Продажи")

    head = wb.add_format({"bold": True, "bg_color": "#F2F4F7", "border": 1, "align": "center"})
    money = wb.add_format({"num_format": "# ##0.00 ₽"})
    date_fmt = wb.add_format({"num_format": "dd.mm.yyyy"})

    columns = ["Артикул", "Товар", "Категория", "Бренд", "Склад", "Документ",
               "Дата", "Количество", "Цена", "Сумма", "Комиссия", "К перечислению"]
    for c, name in enumerate(columns):
        ws.write(0, c, name, head)
    ws.set_column(0, 0, 12)
    ws.set_column(1, 1, 34)
    ws.set_column(2, 4, 18)
    ws.set_column(5, 5, 12)
    ws.set_column(6, 6, 12)
    ws.set_column(7, 11, 14)

    for r in range(1, 201):
        art = f"ART-{1000 + r}"
        name = f"Товар {r} для {rnd.choice(CATS).lower()}"
        qty = rnd.randint(1, 12)
        price = round(rnd.uniform(150, 4200), 2)
        row = r + 1
        ws.write_string(r, 0, art)
        ws.write_string(r, 1, name)
        ws.write_string(r, 2, rnd.choice(CATS))
        ws.write_string(r, 3, rnd.choice(BRANDS))
        ws.write_string(r, 4, rnd.choice(WAREHOUSES))
        ws.write_string(r, 5, rnd.choice(DOCS))
        ws.write_datetime(r, 6, dt.datetime(2026, 11, 1) + dt.timedelta(days=r // 7), date_fmt)
        ws.write_number(r, 7, qty)
        ws.write_number(r, 8, price, money)
        ws.write_formula(r, 9, f"=H{row}*I{row}", money, qty * price)
        ws.write_formula(r, 10, f"=ROUND(J{row}*0.18,2)", money, round(qty * price * 0.18, 2))
        ws.write_formula(r, 11, f"=J{row}-K{row}", money, round(qty * price * 0.82, 2))

    ws.freeze_panes(1, 0)
    wb.close()
    print(f"готово: {path} ({path.stat().st_size // 1024} КБ)")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "demo/demo.xlsx")
