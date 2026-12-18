"""Документ: чтение, правки, формулы, сохранение, эвристики."""
import openpyxl
import pytest

from app.store import Document, parse_user_value


def test_parse_user_value():
    assert parse_user_value("1 234,56") == 1234.56
    assert parse_user_value("36.53") == 36.53
    assert parse_user_value("36,53") == 36.53
    assert parse_user_value("-150") == -150
    assert parse_user_value("12.11.2026") == "2026-11-12"
    assert parse_user_value("текст") == "текст"
    assert parse_user_value("") is None


def test_open_columns_and_kinds(sample_xlsx):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    assert sheet.nrows == 5
    assert sheet.column_names == ["Товар", "Категория", "Цена", "Дата", "Бренд"]
    assert sheet.kinds == ["text", "text", "num", "date", "text"]
    assert sheet.value(0, 0) == "Крем"


def test_edit_number_in_locale(sample_xlsx):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    before = sheet.sums()[2]
    assert before is not None
    value = doc.edit(sheet.name, 0, 2, "1 234,56")
    assert value == 1234.56
    assert sheet.sums()[2] == pytest.approx(before - 1234.5 + 1234.56)


def test_formula_edit_and_recalc(sample_xlsx):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    value = doc.edit(sheet.name, 0, 2, "=SUM(C3:C4)")
    # ссылки в формулах — в координатах Excel: C3 и C4 — Тоник и Сыворотка
    assert value == pytest.approx(890.0 + 2190.25)
    # формула сохраняется как текст, а отображается значение
    assert sheet.formula_text(0, 2) == "=SUM(C3:C4)"
    assert sheet.value(0, 2) == pytest.approx(3080.25)


def test_formula_error_shows_code(sample_xlsx):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    doc.edit(sheet.name, 0, 0, "=C2/0")
    assert sheet.value(0, 0) == "#ДЕЛ0"


def test_undo_redo(sample_xlsx):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    original = sheet.value(0, 0)
    doc.edit(sheet.name, 0, 0, "Новое")
    assert sheet.value(0, 0) == "Новое"
    doc.undo_last()
    assert sheet.value(0, 0) == original
    doc.redo_last()
    assert sheet.value(0, 0) == "Новое"


def test_dirty_flag(sample_xlsx):
    doc = Document.open(sample_xlsx)
    assert doc.meta()["dirty"] is False
    doc.edit(doc.sheets[0].name, 0, 0, "x")
    assert doc.meta()["dirty"] is True
    doc.undo_last()
    assert doc.meta()["dirty"] is False


def test_save_roundtrip(sample_xlsx, tmp_path):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    doc.edit(sheet.name, 0, 0, "Крем обновлённый")
    doc.edit(sheet.name, 0, 2, "=C3+C4")
    out = tmp_path / "saved.xlsx"
    doc.save(out)
    assert out.exists()
    assert doc.meta()["dirty"] is False

    again = Document.open(out)
    s2 = again.sheets[0]
    assert s2.value(0, 0) == "Крем обновлённый"
    assert s2.value(0, 2) == pytest.approx(3080.25)
    assert again.meta()["dirty"] is False


def test_save_creates_backup(sample_xlsx, tmp_path):
    target = tmp_path / "with_backup.xlsx"
    doc = Document.open(sample_xlsx)
    doc.save(target)
    doc.edit(doc.sheets[0].name, 0, 0, "вторая правка")
    doc.save(target)
    assert target.with_suffix(".xlsx.bak").exists()


def test_header_rescue(title_row_xlsx):
    doc = Document.open(title_row_xlsx)
    data = doc.sheets[1]
    assert data.column_names[:3] == ["Артикул", "Название", "Итог, ₽"]
    assert data.nrows == 40
    assert data.kinds[2] == "num"
    assert data.value(0, 2) == pytest.approx(100.0)


def test_active_sheet_prefers_data(title_row_xlsx):
    doc = Document.open(title_row_xlsx)
    assert doc.sheets[doc.default_sheet_index()].name == "Детальная информация"


def test_csv_import(sample_csv):
    doc = Document.open(sample_csv)
    sheet = doc.sheets[0]
    assert sheet.column_names == ["Товар", "Цена", "Дата"]
    assert sheet.kinds == ["text", "num", "date"]
    assert sheet.value(0, 1) == pytest.approx(1234.5)
    assert sheet.value(2, 0) == "Гель, синий"
    assert sheet.value(0, 2) == "2026-11-01"


def test_empty_first_sheet_not_opened_when_small(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Титул"
    ws.append(["Отчёт"])
    ws2 = wb.create_sheet("Данные")
    ws2.append(["A", "B"])
    for i in range(5):
        ws2.append([i, i * 2])
    path = tmp_path / "small.xlsx"
    wb.save(path)
    doc = Document.open(path)
    # мало строк (<10) — остаёмся на первом листе
    assert doc.sheets[doc.default_sheet_index()].name == "Титул"

def test_edit_after_save_does_not_crash(sample_xlsx, tmp_path):
    """После сохранения таблица пересобрана из Arrow — правка должна работать."""
    doc = Document.open(sample_xlsx)
    doc.save(tmp_path / "after_save.xlsx")
    doc.edit(doc.sheets[0].name, 0, 0, "правка после сохранения")
    assert doc.sheets[0].value(0, 0) == "правка после сохранения"
    assert doc.is_dirty() is True


def test_insert_and_delete_rows_shift_data(sample_xlsx):
    from app.store import Document

    doc = Document.open(sample_xlsx)
    s = doc.sheets[0]
    doc.edit(s.name, 0, 0, "правка")
    doc.insert_rows(s.name, 0, 2)
    assert doc.sheets[0].nrows == 7
    assert doc.sheets[0].raw(2, 0) == "правка"      # правка уехала вниз на 2
    doc.delete_rows(s.name, 0, 2)
    assert doc.sheets[0].nrows == 5
    assert doc.sheets[0].raw(0, 0) == "правка"
    assert doc.structural is True


def test_delete_rows_drops_patch_inside_range(sample_xlsx):
    from app.store import Document

    doc = Document.open(sample_xlsx)
    s = doc.sheets[0]
    doc.edit(s.name, 1, 0, "удалится")
    doc.delete_rows(s.name, 1, 1)
    assert doc.sheets[0].raw(1, 0) == "Сыворотка"


def test_insert_and_delete_columns(sample_xlsx):
    from app.store import Document

    doc = Document.open(sample_xlsx)
    s = doc.sheets[0]
    doc.insert_columns(s.name, 1, 1)
    names = doc.sheets[0].column_names
    assert names[1] == "Столбец 2"
    assert names[2] == "Категория"
    doc.delete_columns(s.name, 1, 1)
    assert doc.sheets[0].column_names[1] == "Категория"


def test_structural_save_rewrites_values(sample_xlsx, tmp_path):
    from app.store import Document

    doc = Document.open(sample_xlsx)
    s = doc.sheets[0]
    doc.insert_rows(s.name, 0, 1)
    doc.edit(s.name, 1, 0, "после вставки")
    out = tmp_path / "rewritten.xlsx"
    doc.save(target=out, backup=False)
    import openpyxl

    wb = openpyxl.load_workbook(out)
    ws = wb["Данные"]
    assert ws.cell(row=3, column=1).value == "после вставки"
    assert ws.cell(row=4, column=1).value == "Тоник"
    wb.close()


def test_grouped_undo_restores_whole_operation(sample_xlsx):
    from app.store import Document

    doc = Document.open(sample_xlsx)
    s = doc.sheets[0]
    doc.begin_group()
    for r in range(3):
        doc.edit(s.name, r, 0, f"правка {r}")
    res = doc.undo_last()
    assert res["count"] == 3
    assert doc.sheets[0].raw(0, 0) == "Крем"
    assert doc.sheets[0].raw(2, 0) == "Сыворотка"
    doc.redo_last()
    assert doc.sheets[0].raw(0, 0) == "правка 0"


def test_state_and_cache_live_outside_app_dir():
    from app import paths

    app = paths.app_dir()
    state = paths.state_dir()
    cache = paths.cache_dir()
    assert state.is_dir() and cache.is_dir()
    assert app not in state.parents and state != app
    assert cache.parent == state


def test_formula_new_functions_roundtrip(sample_xlsx, tmp_path):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    value = doc.edit(sheet.name, 0, 3, '=SUMIF(B2:B6,"Уход",C2:C6)')
    assert value == pytest.approx(1234.5 + 890.0 + 2190.25)
    assert doc.edit(sheet.name, 1, 3, '=COUNTIF(C2:C6,">1000")') == 2
    assert doc.edit(sheet.name, 2, 3, '=IFERROR(C2/0,"делитель ноль")') == "делитель ноль"
    out = tmp_path / "out.xlsx"
    doc.save(out)
    wb = openpyxl.load_workbook(out)
    ws = wb.active
    assert ws["D2"].value == '=SUMIF(B2:B6,"Уход",C2:C6)'
    assert ws["D3"].value == '=COUNTIF(C2:C6,">1000")'
    assert ws["D4"].value == '=IFERROR(C2/0,"делитель ноль")'


def test_saved_formula_points_to_the_same_cells(sample_xlsx, tmp_path):
    """Приложение и Excel должны считать одно и то же: строка 1 в интерфейсе — это строка 2 файла."""
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    value = doc.edit(sheet.name, 0, 2, "=SUM(C3:C4)")
    out = tmp_path / "same.xlsx"
    doc.save(out)
    ws = openpyxl.load_workbook(out).active
    assert ws["C2"].value == "=SUM(C3:C4)"
    assert value == pytest.approx(ws["C3"].value + ws["C4"].value)


@pytest.mark.parametrize("value,expected", [
    ("=SUM(A1)", "'=SUM(A1)"),
    ("+7", "'+7"),
    ("@cmd", "'@cmd"),
    ("-abc", "'-abc"),
    ("-5", "-5"),
    ("-5,5", "-5,5"),
    ("обычный текст", "обычный текст"),
    ("", ""),
])
def test_csv_safe(value, expected):
    from app.store import csv_safe

    assert csv_safe(value) == expected


def test_export_csv_neutralises_formulas(sample_xlsx, tmp_path):
    doc = Document.open(sample_xlsx)
    sheet = doc.sheets[0]
    # текст, который Excel принял бы за формулу: значение, а не формула приложения
    sheet.patches[(0, 0)] = ("v", '=HYPERLINK("http://x")')
    out = tmp_path / "safe.csv"
    doc.export_csv(out)
    text = out.read_text(encoding="utf-8-sig")
    assert "'=HYPERLINK" in text


def test_zip_bomb_is_refused(tmp_path, monkeypatch):
    import zipfile

    from app import store

    bomb = tmp_path / "bomb.xlsx"
    with zipfile.ZipFile(bomb, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/worksheets/sheet1.xml", b"0" * (4 * 1024 * 1024))
    monkeypatch.setattr(store, "ZIP_MAX_RATIO", 10)
    monkeypatch.setattr(store, "ZIP_RATIO_MIN_PACKED", 1024)
    with pytest.raises(ValueError, match="бомбу|ГБ"):
        Document.open(bomb)


def test_normal_file_passes_zip_guard(sample_xlsx):
    from app.store import zip_guard

    zip_guard(sample_xlsx)          # не должно бросить

def test_rename_column_and_save(sample_xlsx, tmp_path):
    doc = Document.open(sample_xlsx)
    name = doc.rename_column("Данные", 2, "Стоимость")
    assert name == "Стоимость"
    assert doc.sheets[0].column_names[2] == "Стоимость"
    assert doc.meta()["dirty"] is True

    out = tmp_path / "renamed.xlsx"
    doc.save(out)
    assert doc.is_dirty() is False

    again = Document.open(out)
    assert again.sheets[0].column_names[2] == "Стоимость"


def test_rename_column_unique(sample_xlsx):
    doc = Document.open(sample_xlsx)
    name = doc.rename_column("Данные", 2, "Товар")
    assert name == "Товар (2)"
