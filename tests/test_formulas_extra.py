"""Расширенный набор функций: математика, текст, условия, поиск, ошибки."""
import pytest

from app import formulas


class Ctx(formulas.Ctx):
    cells = {
        (0, 0): 10, (1, 0): 20, (2, 0): 30, (3, 0): None, (4, 0): 40,
        (0, 1): "Крем", (1, 1): "Тоник", (2, 1): "Крем для лица", (3, 1): "Гель", (4, 1): None,
        (0, 3): 1, (1, 3): 2, (2, 3): 3, (3, 3): 4,
        (0, 4): "один", (1, 4): "два", (2, 4): "три", (3, 4): "четыре",
    }

    def get(self, sheet, row, col):
        return self.cells.get((row, col))

    def range(self, sheet, r1, c1, r2, c2):
        return [[self.cells.get((r, c)) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]


@pytest.fixture
def ctx():
    return Ctx()


def run(ctx, expr):
    return formulas.evaluate(formulas.parse_formula(expr), ctx)


@pytest.mark.parametrize("expr,expected", [
    ("=ROUNDUP(2.1)", 3.0),
    ("=ROUNDUP(-2.1)", -2.0),
    ("=ROUNDDOWN(2.9)", 2.0),
    ("=ROUNDDOWN(-2.9)", -3.0),
    ("=ROUNDUP(1.234,2)", 1.24),
    ("=INT(2.9)", 2.0),
    ("=INT(-2.1)", -3.0),
    ("=MOD(7,3)", 1.0),
    ("=MOD(-7,3)", 2.0),
    ("=POWER(2,10)", 1024.0),
    ("=SQRT(16)", 4.0),
    ("=SIGN(-5)", -1.0),
    ("=PRODUCT(A1:A3)", 6000.0),
    ("=CEILING(7,5)", 10.0),
    ("=FLOOR(7,5)", 5.0),
])
def test_math(ctx, expr, expected):
    assert run(ctx, expr) == pytest.approx(expected)


def test_sqrt_negative_is_error(ctx):
    with pytest.raises(formulas.FormulaError) as exc:
        run(ctx, "=SQRT(-1)")
    assert exc.value.code == "#ЧИСЛО"


@pytest.mark.parametrize("expr,expected", [
    ("=LEN(\"Крем\")", 4.0),
    ("=LEFT(\"Крем для лица\",4)", "Крем"),
    ("=RIGHT(\"Крем для лица\",4)", "лица"),
    ("=MID(\"abcdef\",2,3)", "bcd"),
    ("=TRIM(\"  a   b  \")", "a b"),
    ("=UPPER(\"крем\")", "КРЕМ"),
    ("=LOWER(\"КРЕМ\")", "крем"),
    ("=CONCAT(\"a\",\"-\",B1)", "a-Крем"),
    ("=CONCATENATE(A1,\" руб\")", "10 руб"),
    ("=SUBSTITUTE(\"Крем для лица\",\" \",\"_\")", "Крем_для_лица"),
    ("=SUBSTITUTE(\"а-а-а\",\"а\",\"б\",2)", "а-б-а"),
    ("=FIND(\"для\",\"Крем для лица\")", 6.0),
    ("=VALUE(\"1 234,5\")", 1234.5),
])
def test_text(ctx, expr, expected):
    got = run(ctx, expr)
    if isinstance(expected, str):
        assert got == expected
    else:
        assert got == pytest.approx(expected)


def test_find_missing_is_error(ctx):
    with pytest.raises(formulas.FormulaError) as exc:
        run(ctx, "=FIND(\"нет\",\"Крем\")")
    assert exc.value.code == "#ЗНАЧ"


@pytest.mark.parametrize("expr,expected", [
    ("=COUNTIF(A1:A5,\">15\")", 3.0),
    ("=COUNTIF(A1:A5,20)", 1.0),
    ("=SUMIF(A1:A5,\">15\")", 90.0),
    ("=COUNTIF(B1:B5,\"Крем*\")", 2.0),
    ("=SUMIF(B1:B5,\"Крем*\",A1:A5)", 40.0),
    ("=AVERAGEIF(B1:B5,\"Крем*\",A1:A5)", 20.0),
    ("=COUNTIF(B1:B5,\"<>Гель\")", 3.0),
])
def test_conditions(ctx, expr, expected):
    assert run(ctx, expr) == pytest.approx(expected)


@pytest.mark.parametrize("expr,expected", [
    ("=VLOOKUP(3,D1:E4,2)", "три"),
    ("=VLOOKUP(1,D1:E4,2)", "один"),
    ("=VLOOKUP(2.5,D1:E4,2,TRUE)", "два"),
])
def test_vlookup(ctx, expr, expected):
    assert run(ctx, expr) == expected


def test_vlookup_not_found(ctx):
    with pytest.raises(formulas.FormulaError) as exc:
        run(ctx, "=VLOOKUP(9,D1:E4,2)")
    assert exc.value.code == "#Н/Д"


def test_iferror_is_lazy(ctx):
    assert run(ctx, '=IFERROR(A1/0,"нет")') == "нет"
    assert run(ctx, "=IFERROR(A1/2,0)") == 5.0


@pytest.mark.parametrize("expr,expected", [
    ("=ISBLANK(A4)", True),
    ("=ISNUMBER(A1)", True),
    ("=ISNUMBER(B1)", False),
    ("=ISTEXT(B1)", True),
    ("=ISTEXT(A1)", False),
])
def test_type_checks(ctx, expr, expected):
    assert run(ctx, expr) is expected
