"""Минимальный, но честный движок формул: разбор и вычисление.

Поддержка: числа, строки, TRUE/FALSE, ссылки A1/$A$1, диапазоны A1:C10, ссылки на
другой лист ('Лист 1'!A1), операторы + - * / ^ % & и сравнения.

Функции (42): SUM AVERAGE COUNT COUNTA MIN MAX ABS PRODUCT ROUND ROUNDUP ROUNDDOWN
INT MOD POWER SQRT SIGN CEILING FLOOR IF IFERROR AND OR NOT COUNTIF SUMIF AVERAGEIF
VLOOKUP LEN LEFT RIGHT MID TRIM UPPER LOWER CONCAT CONCATENATE SUBSTITUTE FIND VALUE
ISBLANK ISNUMBER ISTEXT.
"""
from __future__ import annotations

import math
import re
from collections.abc import Callable, Iterable


class FormulaError(Exception):
    def __init__(self, code: str, detail: str = ""):
        super().__init__(code + (f": {detail}" if detail else ""))
        self.code = code
        self.detail = detail


# ---------------------------------------------------------------- лексер
TOKEN_RE = re.compile(r"""
    (?P<space>\s+)
  | (?P<number>\d+(?:[.,]\d+)?(?:[eE][+-]?\d+)?)
  | (?P<string>"(?:[^"]|"")*")
  | (?P<sheetq>'[^']*'!)
  | (?P<ref>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)
  | (?P<name>[A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё_0-9]*!?)
  | (?P<op><=|>=|<>|[-+*/^%&=<>(),])
""", re.VERBOSE)


def tokenize(text: str) -> list[tuple[str, str | None]]:
    pos: int = 0
    out: list[tuple[str, str | None]] = []
    text = text.strip()
    if text.startswith("="):
        text = text[1:]
    while pos < len(text):
        m = TOKEN_RE.match(text, pos)
        if not m:
            raise FormulaError("#СИНТАКСИС", f"неожиданный символ «{text[pos]}»")
        pos = m.end()
        kind, val = m.lastgroup, m.group()
        if kind == "space":
            continue
        if kind == "number":
            out.append(("num", val))
        elif kind == "string":
            out.append(("str", val[1:-1].replace('""', '"')))
        elif kind == "sheetq":
            out.append(("sheet", val[1:-2]))
        elif kind == "ref":
            out.append(("ref", val))
        elif kind == "name":
            if val.endswith("!"):
                out.append(("sheet", val[:-1]))
            else:
                out.append(("name", val))
        else:
            out.append(("op", val))
    out.append(("eof", None))
    return out


# ---------------------------------------------------------------- парсер
PREC = {"&": 1, "=": 2, "<>": 2, "<": 2, ">": 2, "<=": 2, ">=": 2,
        "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}


class Parser:
    def __init__(self, tokens):
        self.t = tokens
        self.i = 0
        self.depth = 0

    def peek(self):
        return self.t[min(self.i, len(self.t) - 1)]

    def take(self):
        tok = self.t[self.i]
        self.i += 1
        return tok

    def expect(self, val):
        tok = self.take()
        if tok[1] != val:
            raise FormulaError("#СИНТАКСИС", f"ожидалось «{val}», получено «{tok[1]}»")
        return tok

    def parse(self):
        node = self.expr(0)
        if self.peek()[0] != "eof":
            raise FormulaError("#СИНТАКСИС", "лишние символы в конце формулы")
        return node

    def expr(self, min_prec: int):
        left = self.unary()
        while True:
            kind, val = self.peek()
            if kind != "op" or val not in PREC:
                break
            prec = PREC[val]
            if prec < min_prec:
                break
            self.take()
            right = self.expr(prec + (0 if val == "^" else 1))
            left = ("bin", val, left, right)
        return left

    def unary(self):
        kind, val = self.peek()
        if kind == "op" and val in ("-", "+"):
            self.take()
            return ("neg", self.unary()) if val == "-" else self.unary()
        return self.postfix()

    def postfix(self):
        node = self.primary()
        while self.peek() == ("op", "%"):
            self.take()
            node = ("pct", node)
        return node

    def primary(self):
        kind, val = self.take()
        if kind == "num":
            if self.depth > 0 and "," in val:
                head, tail = val.split(",", 1)
                self.t.insert(self.i, ("op", ","))
                self.t.insert(self.i + 1, ("num", tail))
                val = head
            return ("lit", float(val.replace(",", ".")))
        if kind == "str":
            return ("lit", val)
        if kind == "sheet":
            if self.peek()[0] != "ref":
                raise FormulaError("#СИНТАКСИС", "после имени листа ожидалась ссылка")
            return ("ref", self.take()[1], val)
        if kind == "ref":
            return ("ref", val, None)
        if kind == "name":
            if val.upper() in ("TRUE", "FALSE", "ИСТИНА", "ЛОЖЬ"):
                return ("lit", val.upper() in ("TRUE", "ИСТИНА"))
            if self.peek() == ("op", "("):
                return self.call(val)
            raise FormulaError("#ИМЯ", f"неизвестное имя {val}")
        if kind == "op" and val == "(":
            node = self.expr(0)
            self.expect(")")
            return node
        raise FormulaError("#СИНТАКСИС", f"неожиданный токен «{val}»")

    def call(self, name: str):
        self.expect("(")
        args = []
        self.depth += 1
        try:
            if self.peek() != ("op", ")"):
                args.append(self.expr(0))
                while self.peek() == ("op", ","):
                    self.take()
                    args.append(self.expr(0))
        finally:
            self.depth -= 1
        self.expect(")")
        key = name.upper()
        if key == "IFERROR":
            if len(args) != 2:
                raise FormulaError("#ЗНАЧ", "IFERROR: нужно два аргумента")
            return ("call", key, args)
        if key not in FUNCS:
            raise FormulaError("#ИМЯ", f"неизвестная функция {name}")
        lo, hi = FUNCS[key][1], FUNCS[key][2]
        if not (lo <= len(args) <= hi):
            raise FormulaError("#ЗНАЧ", f"{name}: неверное число аргументов")
        return ("call", key, args)


# ---------------------------------------------------------------- функции
def _num(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("\u00a0", "").replace(" ", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        raise FormulaError("#ЗНАЧ", f"«{v}» не число") from None


def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "ИСТИНА" if v else "ЛОЖЬ"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _flat(args) -> Iterable:
    for a in args:
        if isinstance(a, (list, tuple)):
            yield from _flat(a)
        else:
            yield a


def fn_sum(args):
    return sum(_num(v) for v in _flat(args))


def fn_average(args):
    vals = [_num(v) for v in _flat(args) if v not in (None, "")]
    if not vals:
        raise FormulaError("#ДЕЛ0", "нет чисел")
    return sum(vals) / len(vals)


def fn_count(args):
    n = 0
    for v in _flat(args):
        if v is None or v == "":
            continue
        try:
            _num(v)
            n += 1
        except FormulaError:
            pass
    return n


def fn_counta(args):
    return sum(1 for v in _flat(args) if v is not None and v != "")


def fn_min(args):
    vals = [_num(v) for v in _flat(args) if v not in (None, "")]
    return min(vals) if vals else 0


def fn_max(args):
    vals = [_num(v) for v in _flat(args) if v not in (None, "")]
    return max(vals) if vals else 0


def fn_round(args):
    digits = int(_num(args[1])) if len(args) > 1 else 0
    x = _num(args[0])
    q = 10 ** digits
    return float(int(x * q + (0.5 if x >= 0 else -0.5))) / q


def fn_abs(args):
    return abs(_num(args[0]))


def fn_if(args):
    cond = args[0]
    truth = cond not in (None, "", 0, False)
    return args[1] if truth else (args[2] if len(args) > 2 else False)


def fn_and(args):
    return all(a not in (None, "", 0, False) for a in _flat(args))


def fn_or(args):
    return any(a not in (None, "", 0, False) for a in _flat(args))


def fn_not(args):
    return args[0] in (None, "", 0, False)



def fn_roundup(args):
    return _round_dir(args, up=True)


def fn_rounddown(args):
    return _round_dir(args, up=False)


def _round_dir(args, up: bool):
    x = _num(args[0])
    digits = int(_num(args[1])) if len(args) > 1 else 0
    q = 10 ** digits
    scaled = x * q
    v = math.ceil(scaled) if up else math.floor(scaled)
    return v / q


def fn_int(args):
    return float(math.floor(_num(args[0])))


def fn_mod(args):
    a, b = _num(args[0]), _num(args[1])
    if b == 0:
        raise FormulaError("#ДЕЛ0", "деление на ноль")
    return a - b * math.floor(a / b)


def fn_power(args):
    return _num(args[0]) ** _num(args[1])


def fn_sqrt(args):
    x = _num(args[0])
    if x < 0:
        raise FormulaError("#ЧИСЛО", "корень из отрицательного")
    return math.sqrt(x)


def fn_sign(args):
    x = _num(args[0])
    return 0.0 if x == 0 else (1.0 if x > 0 else -1.0)


def fn_product(args):
    vals = [_num(v) for v in _flat(args) if v not in (None, "")]
    out = 1.0
    for v in vals:
        out *= v
    return out


def fn_ceiling(args):
    x = _num(args[0])
    sig = abs(_num(args[1])) if len(args) > 1 else 1.0
    if sig == 0:
        return 0.0
    return math.ceil(x / sig) * sig


def fn_floor(args):
    x = _num(args[0])
    sig = abs(_num(args[1])) if len(args) > 1 else 1.0
    if sig == 0:
        return 0.0
    return math.floor(x / sig) * sig


# ---------------------------------------------------------------- текст
def fn_len(args):
    return float(len(_text(args[0])))


def fn_left(args):
    n = int(_num(args[1])) if len(args) > 1 else 1
    return _text(args[0])[:max(0, n)]


def fn_right(args):
    n = int(_num(args[1])) if len(args) > 1 else 1
    s = _text(args[0])
    return s[-n:] if n > 0 else ""


def fn_mid(args):
    s = _text(args[0])
    start = int(_num(args[1]))
    length = int(_num(args[2]))
    if start < 1 or length < 0:
        raise FormulaError("#ЗНАЧ", "MID: неверная позиция")
    return s[start - 1:start - 1 + length]


def fn_trim(args):
    return re.sub(r"\s+", " ", _text(args[0])).strip()


def fn_upper(args):
    return _text(args[0]).upper()


def fn_lower(args):
    return _text(args[0]).lower()


def fn_concat(args):
    return "".join(_text(v) for v in _flat(args))


def fn_substitute(args):
    text = _text(args[0])
    old = _text(args[1])
    new = _text(args[2])
    if not old:
        return text
    if len(args) > 3:
        nth = int(_num(args[3]))
        if nth <= 0:
            raise FormulaError("#ЗНАЧ", "SUBSTITUTE: номер вхождения от 1")
        parts = text.split(old)
        if nth >= len(parts):
            return text
        return old.join(parts[:nth]) + new + old.join(parts[nth:])
    return text.replace(old, new)


def fn_find(args):
    needle, hay = _text(args[0]), _text(args[1])
    start = int(_num(args[2])) if len(args) > 2 else 1
    pos = hay.find(needle, start - 1)
    if pos < 0:
        raise FormulaError("#ЗНАЧ", "FIND: не найдено")
    return float(pos + 1)


def fn_value(args):
    return _num(args[0])


# ---------------------------------------------------------------- условия
def _criterion(crit):
    """Возвращает функцию проверки значения по критерию Excel."""
    if isinstance(crit, bool):
        return lambda v: v is crit
    if isinstance(crit, (int, float)):
        return lambda v: not isinstance(v, bool) and _safe_num(v) == float(crit)
    s = str(crit if crit is not None else "").strip()
    m = re.match(r"^(<=|>=|<>|=|<|>)(.*)$", s)
    op, rest = (m.group(1), m.group(2).strip()) if m else ("=", s)
    num = _safe_num(rest)
    if num is not None and rest != "":
        def numeric(v):
            x = _safe_num(v)
            return False if x is None else _compare(op if op != "=" else "=", x, num)
        return numeric
    if "*" in rest or "?" in rest:
        pattern = "^" + re.escape(rest).replace(r"\*", ".*").replace(r"\?", ".") + "$"
        rx = re.compile(pattern, re.IGNORECASE)
        return lambda v: bool(rx.match(_text(v)))
    if op == "=":
        return lambda v: _text(v).lower() == rest.lower()
    if op == "<>":
        return lambda v: v not in (None, "") and _text(v).lower() != rest.lower()
    return lambda v: _compare(op, _text(v).lower(), rest.lower())


def _safe_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("\u00a0", "").replace(" ", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _pairs(crit_range, value_range):
    rows = crit_range if isinstance(crit_range, list) else [[crit_range]]
    vals = value_range if isinstance(value_range, list) else [[value_range]]
    flat_c = [v for row in rows for v in (row if isinstance(row, list) else [row])]
    flat_v = [v for row in vals for v in (row if isinstance(row, list) else [row])]
    return flat_c, flat_v


def fn_countif(args):
    crit = _criterion(args[1])
    flat, _ = _pairs(args[0], args[0])
    return float(sum(1 for v in flat if crit(v)))


def fn_sumif(args):
    crit = _criterion(args[1])
    flat, vals = _pairs(args[0], args[2] if len(args) > 2 else args[0])
    total = 0.0
    for i, v in enumerate(flat):
        if crit(v) and i < len(vals):
            total += _num(vals[i])
    return total


def fn_averageif(args):
    crit = _criterion(args[1])
    flat, vals = _pairs(args[0], args[2] if len(args) > 2 else args[0])
    picked = [_num(vals[i]) for i, v in enumerate(flat) if crit(v) and i < len(vals) and vals[i] not in (None, "")]
    if not picked:
        raise FormulaError("#ДЕЛ0", "AVERAGEIF: нет подходящих значений")
    return sum(picked) / len(picked)


def fn_vlookup(args):
    needle = args[0]
    table = args[1] if isinstance(args[1], list) else [[args[1]]]
    col = int(_num(args[2]))
    approximate = bool(args[3]) if len(args) > 3 else False
    if col < 1:
        raise FormulaError("#ЗНАЧ", "VLOOKUP: номер столбца от 1")
    found = None
    best = None
    for row in table:
        if not isinstance(row, list):
            row = [row]
        if not row:
            continue
        first = row[0]
        if not approximate and _compare("=", first, needle):
            found = row
            break
        if approximate and _safe_num(first) is not None and _safe_num(needle) is not None:
            if _safe_num(first) <= _safe_num(needle):
                if best is None or _safe_num(first) >= _safe_num(best[0]):
                    best = row
    found = found or (best if approximate else None)
    if found is None:
        raise FormulaError("#Н/Д", "VLOOKUP: значение не найдено")
    if col > len(found):
        raise FormulaError("#ССЫЛКА", "VLOOKUP: столбец за пределами диапазона")
    return found[col - 1]


def fn_isblank(args):
    return args[0] in (None, "")


def fn_isnumber(args):
    return _safe_num(args[0]) is not None and not isinstance(args[0], bool)


def fn_istext(args):
    return isinstance(args[0], str) and _safe_num(args[0]) is None


FUNCS: dict[str, tuple[Callable, int, int]] = {
    "SUM": (fn_sum, 1, 255),
    "AVERAGE": (fn_average, 1, 255),
    "COUNT": (fn_count, 1, 255),
    "COUNTA": (fn_counta, 1, 255),
    "MIN": (fn_min, 1, 255),
    "MAX": (fn_max, 1, 255),
    "ROUND": (fn_round, 1, 2),
    "ABS": (fn_abs, 1, 1),
    "IF": (fn_if, 2, 3),
    "AND": (fn_and, 1, 255),
    "OR": (fn_or, 1, 255),
    "NOT": (fn_not, 1, 1),
    "ROUNDUP": (fn_roundup, 1, 2),
    "ROUNDDOWN": (fn_rounddown, 1, 2),
    "INT": (fn_int, 1, 1),
    "MOD": (fn_mod, 2, 2),
    "POWER": (fn_power, 2, 2),
    "SQRT": (fn_sqrt, 1, 1),
    "SIGN": (fn_sign, 1, 1),
    "PRODUCT": (fn_product, 1, 255),
    "CEILING": (fn_ceiling, 1, 2),
    "FLOOR": (fn_floor, 1, 2),
    "LEN": (fn_len, 1, 1),
    "LEFT": (fn_left, 1, 2),
    "RIGHT": (fn_right, 1, 2),
    "MID": (fn_mid, 3, 3),
    "TRIM": (fn_trim, 1, 1),
    "UPPER": (fn_upper, 1, 1),
    "LOWER": (fn_lower, 1, 1),
    "CONCAT": (fn_concat, 1, 255),
    "CONCATENATE": (fn_concat, 1, 255),
    "SUBSTITUTE": (fn_substitute, 3, 4),
    "FIND": (fn_find, 2, 3),
    "VALUE": (fn_value, 1, 1),
    "COUNTIF": (fn_countif, 2, 2),
    "SUMIF": (fn_sumif, 2, 3),
    "AVERAGEIF": (fn_averageif, 2, 3),
    "VLOOKUP": (fn_vlookup, 3, 4),
    "ISBLANK": (fn_isblank, 1, 1),
    "ISNUMBER": (fn_isnumber, 1, 1),
    "ISTEXT": (fn_istext, 1, 1),
}


# ---------------------------------------------------------------- ссылки
REF_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")
RANGE_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)$")


def col_to_idx(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def idx_to_col(i: int) -> str:
    s, i = "", i + 1
    while i:
        i, rem = divmod(i - 1, 26)
        s = chr(65 + rem) + s
    return s


class Ctx:
    def get(self, sheet: str | None, row: int, col: int):
        raise NotImplementedError

    def range(self, sheet: str | None, r1: int, c1: int, r2: int, c2: int) -> list:
        raise NotImplementedError


def _compare(op: str, a, b) -> bool:
    if isinstance(a, str) or isinstance(b, str):
        sa, sb = ("" if a is None else str(a)), ("" if b is None else str(b))
        try:
            a, b = float(sa.replace(",", ".")), float(sb.replace(",", "."))
        except ValueError:
            a, b = sa.lower(), sb.lower()
    if op == "=":
        return a == b
    if op == "<>":
        return a != b
    if a is None or b is None:
        return False
    return {"<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[op]


def evaluate(node, ctx: Ctx):
    kind = node[0]
    if kind == "lit":
        return node[1]
    if kind == "ref":
        ref, sheet = node[1], node[2]
        m = RANGE_RE.match(ref)
        if m:
            c1, r1 = col_to_idx(m.group(1)), int(m.group(2))
            c2, r2 = col_to_idx(m.group(3)), int(m.group(4))
            if r1 > r2:
                r1, r2 = r2, r1
            if c1 > c2:
                c1, c2 = c2, c1
            return ctx.range(sheet, r1 - 1, c1, r2 - 1, c2)
        m = REF_RE.match(ref)
        if m is None:
            raise FormulaError("#ССЫЛКА", f"не разобрать ссылку {ref}")
        return ctx.get(sheet, int(m.group(2)) - 1, col_to_idx(m.group(1)))
    if kind == "neg":
        return -_num(evaluate(node[1], ctx))
    if kind == "pct":
        return _num(evaluate(node[1], ctx)) / 100.0
    if kind == "bin":
        op = node[1]
        if op == "&":
            a, b = evaluate(node[2], ctx), evaluate(node[3], ctx)
            return f"{_text(a)}{_text(b)}"
        if op in ("=", "<>", "<", ">", "<=", ">="):
            return _compare(op, evaluate(node[2], ctx), evaluate(node[3], ctx))
        a, b = _num(evaluate(node[2], ctx)), _num(evaluate(node[3], ctx))
        if op == "+":
            return a + b
        if op == "-":
            return a - b
        if op == "*":
            return a * b
        if op == "/":
            if b == 0:
                raise FormulaError("#ДЕЛ0", "деление на ноль")
            return a / b
        return a ** b
    if kind == "call":
        name, args = node[1], node[2]
        if name == "IFERROR":
            try:
                value = evaluate(args[0], ctx)
            except FormulaError:
                return evaluate(args[1], ctx)
            return value if value is not None else evaluate(args[1], ctx)
        return FUNCS[name][0]([evaluate(a, ctx) for a in args])
    raise FormulaError("#СИНТАКСИС", f"неизвестный узел {kind}")


def parse_formula(text: str):
    if not isinstance(text, str) or not text.startswith("="):
        raise FormulaError("#СИНТАКСИС", "формула должна начинаться с «=»")
    return Parser(tokenize(text)).parse()


# --------------------------------------------------------------- тесты
def _test():
    class T(Ctx):
        cells = {(0, 0): 10, (1, 0): 20, (2, 0): 30, (0, 1): "текст"}

        def get(self, sheet, row, col):
            return self.cells.get((row, col))

        def range(self, sheet, r1, c1, r2, c2):
            return [[self.cells.get((r, c)) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]

    ctx = T()
    cases = [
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
        ("=SUM(A1:A3)+COUNT(B1:B2)", 60),
        ("=SUM(1,5)", 6),
        ("=1,5+2", 3.5),
        ("=A1<>A2", True),
    ]
    ok = True
    for f, want in cases:
        try:
            got = evaluate(parse_formula(f), ctx)
            good = abs(got - want) < 1e-9 if isinstance(want, (int, float)) and not isinstance(want, bool) else got == want
            if not good:
                print("FAIL", f, "→", got, "≠", want)
                ok = False
        except FormulaError as e:
            print("ERR", f, e)
            ok = False
    for bad in ("=1+", "=СУММ(A1)", "=A1/0", "=SUM(", "=A1+*2"):
        try:
            evaluate(parse_formula(bad), ctx)
            print("NO ERROR for", bad)
            ok = False
        except FormulaError:
            pass
    print("formulas ok" if ok else "formulas FAILED")


if __name__ == "__main__":
    _test()