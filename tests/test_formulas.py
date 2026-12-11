"""Движок формул: разбор, вычисление, ошибки."""
import pytest

from app import formulas


class Ctx(formulas.Ctx):
    cells = {(0, 0): 10, (1, 0): 20, (2, 0): 30, (0, 1): "текст", (3, 1): None}

    def get(self, sheet, row, col):
        return self.cells.get((row, col))

    def range(self, sheet, r1, c1, r2, c2):
        return [[self.cells.get((r, c)) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]


@pytest.fixture
def ctx():
    return Ctx()


@pytest.mark.parametrize("expr,expected", [
    ("=1+2*3", 7),
    ("=A1+A2", 30),
    ("=SUM(A1:A3)", 60),
    ("=SUM(A1:A3)/COUNT(A1:A3)", 20),
    ("=ROUND(AVERAGE(A1:A3),1)", 20.0),
    ("=IF(A1>5,1,0)", 1),
    ("=IF(A1<5,1,0)", 0),
    ("=MAX(A1:A3)-MIN(A1:A3)", 20),
    ('=A1&" руб"', "10 руб"),
    ("=-A1", -10),
    ("=A1%", 0.1),
    ("=2^3", 8),
    ("=SUM(1,5)", 6),          # запятая внутри вызова — разделитель аргументов
    ("=1,5+2", 3.5),           # вне вызова — десятичная запятая
    ("=A1<>A2", True),
    ("=COUNTA(B1:B2)", 1),
    ("=COUNT(B1:B2)", 0),
])
def test_evaluate(ctx, expr, expected):
    got = formulas.evaluate(formulas.parse_formula(expr), ctx)
    if isinstance(expected, bool):
        assert got is expected
    elif isinstance(expected, str):
        assert got == expected
    else:
        assert abs(float(got) - expected) < 1e-9


@pytest.mark.parametrize("bad", ["=1+", "=СУММ(A1)", "=SUM(", "=A1+*2", "=UNKNOWN(1)"])
def test_syntax_errors(ctx, bad):
    with pytest.raises(formulas.FormulaError):
        formulas.evaluate(formulas.parse_formula(bad), ctx)


def test_division_by_zero(ctx):
    with pytest.raises(formulas.FormulaError) as exc:
        formulas.evaluate(formulas.parse_formula("=A1/0"), ctx)
    assert exc.value.code == "#ДЕЛ0"


def test_col_letters_roundtrip():
    assert formulas.col_to_idx("A") == 0
    assert formulas.col_to_idx("AH") == 33
    assert formulas.idx_to_col(27) == "AB"
    assert formulas.idx_to_col(formulas.col_to_idx("XFD")) == "XFD"
