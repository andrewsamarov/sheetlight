"""HTTP-сервер приложения: API + статика + вызов Hermes."""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import pyarrow as pa
import pyarrow.compute as pc
import pyarrow.parquet as pq

from . import query
from .paths import state_dir
from .store import Document, csv_safe

ROOT = Path(__file__).resolve().parent.parent
WEB = ROOT / "app" / "web"
class _Server(ThreadingHTTPServer):
    """Без обратного DNS: getfqdn в бандле может зависнуть на mDNS."""

    daemon_threads = True

    def server_bind(self):
        import socketserver

        socketserver.TCPServer.server_bind(self)
        host, port = self.server_address[:2]
        self.server_name = str(host)
        self.server_port = port


def make_server(port: int) -> _Server:
    return _Server(("127.0.0.1", port), Handler)


LOCAL_HOSTS = {"127.0.0.1", "localhost", "::1", "[::1]"}
MAX_JSON_BODY = 64 * 1024 * 1024      # правки приходят JSON-ом, но не безграничным
MAX_UPLOAD = 512 * 1024 * 1024     # больше не читаем в память одним куском
ALLOWED_UPLOAD = (".xlsx", ".xlsm", ".xls", ".csv")


def host_allowed(header: str | None) -> bool:
    """Только свои адреса.

    Без этой проверки страница с чужого домена, который резолвится в 127.0.0.1
    (DNS rebinding), получает полный доступ к открытой таблице: чтение, правки,
    сохранение в любой путь. Host приходит от браузера и подделать его из JS нельзя.
    """
    if not header:
        return False
    host = header.strip()
    if host.startswith("["):                    # [::1]:8767
        return host.split("]")[0].lstrip("[").lower() == "::1"
    host = host.rsplit(":", 1)[0] if ":" in host else host
    return host.lower() in LOCAL_HOSTS


def safe_upload_name(raw: str) -> str:
    """Имя файла из запроса: без каталогов, без ведущих точек, только таблицы."""
    name = Path(str(raw or "")).name
    name = re.sub(r"[^\w.\-() ]+", "_", name).lstrip(".")[-120:].strip()
    if not name:
        name = "upload.xlsx"
    if not name.lower().endswith(ALLOWED_UPLOAD):
        name += ".xlsx"
    return name


LOCK = threading.RLock()
STATE: dict = {"doc": None, "cache": query.QueryCache(10), "loading": False, "error": None, "gen": 0}


def doc() -> Document:
    d = STATE.get("doc")
    if d is None:
        raise RuntimeError("файл не открыт")
    return d


def busy() -> bool:
    return bool(STATE.get("loading"))


def _restore(previous) -> None:
    """Неудачное открытие не должно оставлять приложение без документа."""
    if previous is not None:
        with LOCK:
            STATE["doc"] = previous


def _load_full(path: str, gen: int, previous=None) -> None:
    """Полный разбор в фоне: пока он идёт, UI работает с предпросмотром."""
    try:
        loaded = Document.open(path)
    except Exception as e:  # noqa: BLE001
        with LOCK:
            if STATE.get("gen") == gen:
                STATE["loading"] = False
                STATE["error"] = f"{type(e).__name__}: {e}"
                if previous is not None:
                    STATE["doc"] = previous
        return
    with LOCK:
        if STATE.get("gen") != gen:   # файл успели открыть другой — этот результат не нужен
            return
        STATE["doc"] = loaded
        STATE["cache"] = query.QueryCache(10)
        STATE["loading"] = False
        STATE["error"] = None


def open_document(path: str) -> dict:
    with LOCK:
        previous = STATE.get("doc")
        STATE["cache"] = query.QueryCache(10)
        STATE["error"] = None
        STATE["doc"] = None
        STATE["loading"] = True
        STATE["gen"] = int(STATE.get("gen", 0)) + 1
        gen = STATE["gen"]
    try:
        preview = Document.open_preview(path)
    except Exception:  # noqa: BLE001 — предпросмотр не обязателен
        preview = None
    if preview is None:
        try:
            loaded = Document.open(path)
        except Exception as e:  # noqa: BLE001
            with LOCK:
                STATE["doc"] = previous
                STATE["loading"] = False
                STATE["error"] = f"{type(e).__name__}: {e}"
            raise
        with LOCK:
            STATE["doc"] = loaded
            STATE["loading"] = False
        return loaded.meta()
    with LOCK:
        STATE["doc"] = preview
    threading.Thread(target=_load_full, args=(str(path), gen, previous), daemon=True).start()
    return preview.meta()


def _kinds(d: Document, sheet_name: str) -> dict[str, str]:
    s = d.sheet(sheet_name)
    return {s.column_names[i]: s.kinds[i] for i in range(s.ncols)}


def _view(sheet_name, filters, sort_col, direction, q, sorts=None):
    key = STATE["cache"].key(sheet_name, filters, sort_col, direction, q, sorts)
    hit = STATE["cache"].get(key)
    if hit is not None:
        return hit
    s = doc().sheet(sheet_name)
    table = query.apply_filters(s, filters, q)
    order = query.sort_order(table, sort_col, direction, sorts)
    weight = 0 if table is s.table else int(table.nbytes)
    if order is not None:
        weight += int(order.nbytes)
    result = {"table": table, "order": order, "weight": weight,
              "sums": query.sums(table, _kinds(doc(), sheet_name)), "total": table.num_rows}
    STATE["cache"].put(key, result)
    return result


# ------------------------------------------------------------ Hermes
PROMPT = """Ты — помощник внутри локального табличного приложения. Ответь на вопрос по данным.

Файл: {path}
Лист: «{sheet}» — {rows} строк, {ncols} столбцов.
Столбцы: {schema}
Текущие фильтры приложения: {filters}
Применённый поиск: {q}

Данные для расчёта лежат в файле {parquet} (формат parquet, значения уже с учётом правок пользователя).
Считай на python (pyarrow/pandas) через терминал, не выдумывай числа.

Ответь ОДНИМ JSON-объектом, без markdown и пояснений вне JSON:
{{"answer": "короткая формулировка результата по-русски",
  "value": <число или строка или null>,
  "rows": <сколько строк участвовало или null>,
  "filters": [{{"col": "имя столбца", "op": "in", "values": ["значение1", "значение2"]}},
              {{"col": "имя столбца", "op": "between", "values": [lo, hi]}}],
  "note": "одна строка, если нужно уточнение"}}

filters — только те условия, которые ты применил, чтобы получить ответ (их покажут пользователю как фильтры таблицы).
"""


def _snapshot(d: Document, sheet_name: str) -> str:
    s = d.sheet(sheet_name)
    table = pa.Table.from_arrays([s.col(c) for c in range(s.ncols)], names=s.column_names)
    tmp = Path(tempfile.mkdtemp(prefix="wt-ask-"))
    pq.write_table(table, tmp / "data.parquet", compression="zstd")
    return str(tmp / "data.parquet")


def _extract_json(text: str):
    start = text.find("{")
    while start != -1:
        depth = 0
        in_str = False
        esc = False
        for i in range(start, len(text)):
            ch = text[i]
            if in_str:
                if esc:
                    esc = False
                elif ch == "\\":
                    esc = True
                elif ch == '"':
                    in_str = False
                continue
            if ch == '"':
                in_str = True
            elif ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    try:
                        return json.loads(text[start:i + 1])
                    except json.JSONDecodeError:
                        break
        start = text.find("{", start + 1)
    return None


HERMES_CANDIDATES = [
    Path.home() / ".hermes" / "hermes-agent" / ".hermes" / "bin" / "hermes",
    Path("/opt/homebrew/bin/hermes"),
    Path("/usr/local/bin/hermes"),
    Path.home() / ".local" / "bin" / "hermes",
    Path.home() / "bin" / "hermes",
]


def hermes_bin() -> str | None:
    """Ищем hermes CLI: приложение из Finder видит только /usr/bin:/bin."""
    cached = STATE.get("hermes_bin")
    if cached and Path(cached).exists():
        return cached
    found = shutil.which("hermes")
    if not found:
        for c in HERMES_CANDIDATES:
            if c.exists():
                found = str(c)
                break
    if found:
        STATE["hermes_bin"] = found
    return found


def hermes_env(binary: str) -> dict:
    env = dict(os.environ)
    extra = [str(Path(binary).parent), "/opt/homebrew/bin", "/usr/local/bin",
             str(Path.home() / ".local" / "bin"), "/usr/bin", "/bin"]
    path = env.get("PATH", "")
    env["PATH"] = ":".join([p for p in extra if p] + [path])
    return env


def ask_hermes(question: str, sheet_name: str, filters: dict, q: str) -> dict:
    d = doc()
    s = d.sheet(sheet_name)
    schema = ", ".join(f"{s.column_names[i]} ({s.kinds[i]})" for i in range(s.ncols))
    parquet = _snapshot(d, sheet_name)
    prompt = PROMPT.format(path=d.path, sheet=s.name, rows=s.nrows, ncols=s.ncols, schema=schema,
                           filters=json.dumps(filters, ensure_ascii=False), q=q or "нет",
                           parquet=parquet)
    prompt += "\nВопрос пользователя: " + question.strip()
    binary = hermes_bin()
    if not binary:
        return {"error": "Hermes CLI не найден — укажите путь в настройках или установите hermes"}
    t0 = time.time()
    try:
        out = subprocess.run(
            [binary, "chat", "--oneshot", "-Q", "--max-turns", "10", "--run-budget", "150",
             "--in", str(Path(parquet).parent), "-q", prompt],
            capture_output=True, text=True, timeout=200, env=hermes_env(binary),
        )
    except FileNotFoundError:
        return {"error": f"Hermes CLI не запустился: {binary}"}
    except subprocess.TimeoutExpired:
        return {"error": "Hermes не ответил за 200 секунд"}
    text = (out.stdout or "") + "\n" + (out.stderr or "")
    payload = _extract_json(text)
    if payload is None:
        return {"error": "не удалось разобрать ответ Hermes", "raw": text[-2000:]}
    payload["elapsed"] = round(time.time() - t0, 1)
    payload["filters"] = [f for f in payload.get("filters") or [] if isinstance(f, dict) and f.get("col")]
    return payload


# ------------------------------------------------------------ HTTP
class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.0"
    server_version = "TableApp/1.0"

    def log_message(self, *args):
        pass

    # --- утилиты
    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False, default=str).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def _file(self, path: Path, ctype: str):
        try:
            data = path.read_bytes()
        except OSError:
            return self._json({"error": "not found"}, 404)
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        if ctype.startswith("text/html"):
            self.send_header("Content-Security-Policy",
                             "default-src 'self'; img-src 'self' data:; "
                             "style-src 'self' 'unsafe-inline'; script-src 'self'; "
                             "connect-src 'self'; frame-ancestors 'none'")
        self.end_headers()
        self.wfile.write(data)

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if not n:
            return {}
        if n > MAX_JSON_BODY:
            raise ValueError(f"тело запроса больше {MAX_JSON_BODY // 2**20} МБ")
        return json.loads(self.rfile.read(n) or b"{}")

    def _reject_foreign_host(self) -> bool:
        if host_allowed(self.headers.get("Host")):
            return False
        self._json({"error": "чужой Host — запрос отклонён"}, 403)
        return True

    # --- GET
    def do_GET(self):
        if self._reject_foreign_host():
            return
        u = urlparse(self.path)
        qs = parse_qs(u.query)
        try:
            if u.path in ("/", "/index.html"):
                return self._file(WEB / "index.html", "text/html; charset=utf-8")
            if u.path in ("/app.js", "/style.css"):
                ctype = "application/javascript; charset=utf-8" if u.path.endswith(".js") else "text/css; charset=utf-8"
                return self._file(WEB / u.path.lstrip("/"), ctype)
            if u.path == "/api/meta":
                with LOCK:
                    return self._json(doc().meta())
            if u.path == "/api/progress":
                with LOCK:
                    return self._json({"loading": busy(), "error": STATE.get("error"),
                                       "ready": (not busy()) and STATE.get("doc") is not None})
            if u.path == "/api/rows":
                sheet_name = qs.get("sheet", [None])[0]
                offset = int(qs.get("offset", ["0"])[0])
                limit = min(1000, int(qs.get("limit", ["100"])[0]))
                sort_col = qs.get("sort", [""])[0] or None
                direction = qs.get("dir", ["asc"])[0]
                filters = json.loads(qs.get("f", ["{}"])[0] or "{}")
                q = qs.get("q", [""])[0]
                sorts_raw = qs.get("sorts", [""])[0]
                sorts = json.loads(sorts_raw) if sorts_raw else None
                with LOCK:
                    res = _view(sheet_name, filters, sort_col, direction, q, sorts)
                    order = res.get("order")
                    t = res["table"].take(order.slice(offset, limit)) if order is not None \
                        else res["table"].slice(offset, limit)
                    names = t.column_names
                    cols = {n: t.column(n).to_pylist() for n in names}
                    rows = [[cols[n][i] for n in names] for i in range(t.num_rows)]
                    s = doc().sheet(sheet_name)
                    fx = {}
                    for (r, c), p in s.patches.items():
                        if p[0] == "f" and offset <= r < offset + limit:
                            fx[f"{r - offset},{c}"] = p[1]
                    return self._json({"total": res["total"], "offset": offset, "rows": rows,
                                       "sums": res["sums"], "fx": fx, "kind": {n: s.kinds[i] for i, n in enumerate(s.column_names)},
                                       "dirty": doc().is_dirty()})
            if u.path == "/api/hermes":
                binary = hermes_bin()
                if not binary:
                    return self._json({"ok": False, "error": "hermes не найден"})
                try:
                    out = subprocess.run([binary, "--version"], capture_output=True, text=True,
                                         timeout=10, env=hermes_env(binary))
                    ver = (out.stdout or out.stderr).strip().splitlines()[0] if (out.stdout or out.stderr) else ""
                    return self._json({"ok": True, "path": binary, "version": ver})
                except Exception as e:  # noqa: BLE001
                    return self._json({"ok": False, "path": binary, "error": str(e)})
            if u.path == "/api/distinct":
                sheet_name = qs.get("sheet", [None])[0]
                col = qs.get("col", [""])[0]
                with LOCK:
                    return self._json(query.distinct_values(doc().sheet(sheet_name), col))
            if u.path == "/api/export":
                sheet_name = qs.get("sheet", [None])[0]
                fmt = qs.get("format", ["csv"])[0]
                filters = json.loads(qs.get("f", ["{}"])[0] or "{}")
                q = qs.get("q", [""])[0]
                sort_col = qs.get("sort", [""])[0] or None
                direction = qs.get("dir", ["asc"])[0]
                with LOCK:
                    res = _view(sheet_name, filters, sort_col, direction, q)
                    delim = ";" if fmt == "csv" else "\t"
                    import csv as _csv
                    import io
                    buf = io.StringIO()
                    w = _csv.writer(buf, delimiter=delim, lineterminator="\n")
                    src = res["table"] if res.get("order") is None else res["table"].take(res["order"])
                    w.writerow(src.column_names)
                    for row in src.to_pylist():
                        cells = [row.get(n) if isinstance(row, dict) else None for n in src.column_names]
                        w.writerow(["" if v is None else csv_safe(v) for v in cells])
                    data = ("\ufeff" + buf.getvalue()).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/csv; charset=utf-8")
                self.send_header("Content-Disposition", 'attachment; filename="export.csv"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
                return
            return self._json({"error": "not found"}, 404)
        except Exception as e:  # noqa: BLE001
            return self._json({"error": f"{type(e).__name__}: {e}"}, 500)

    # --- POST
    def do_POST(self):
        if self._reject_foreign_host():
            return
        u = urlparse(self.path)
        if u.path == "/api/open-upload":
            name = safe_upload_name(parse_qs(u.query).get("name", ["upload.xlsx"])[0])
            n = int(self.headers.get("Content-Length") or 0)
            if n <= 0 or n > MAX_UPLOAD:
                return self._json({"error": f"размер файла должен быть от 1 байта до {MAX_UPLOAD // 2**20} МБ"}, 413)
            data = self.rfile.read(n)
            if len(data) != n:
                return self._json({"error": "файл получен не полностью"}, 400)
            up = Path(tempfile.gettempdir()) / "wbtable-uploads"
            up.mkdir(parents=True, exist_ok=True)
            try:
                up.chmod(0o700)
            except OSError:
                pass
            dest = up / name
            dest.write_bytes(data)
            try:
                dest.chmod(0o600)
            except OSError:
                pass
            try:
                return self._json(open_document(str(dest)))
            except Exception as e:  # noqa: BLE001
                return self._json({"error": f"{type(e).__name__}: {e}"}, 500)
        try:
            body = self._body()
        except Exception as e:  # noqa: BLE001
            return self._json({"error": f"плохой JSON: {e}"}, 400)
        try:
            if busy() and u.path in ("/api/edit", "/api/edit-batch", "/api/undo", "/api/redo",
                                     "/api/save", "/api/ask-lite", "/api/ask", "/api/export"):
                return self._json({"error": "файл ещё загружается", "busy": True}, 409)
            if u.path == "/api/edit":
                with LOCK:
                    val = doc().edit(body["sheet"], int(body["row"]), int(body["col"]), body.get("value"))
                    STATE["cache"].clear()
                    return self._json({"value": val, "kind": doc().sheet(body["sheet"]).kinds[int(body["col"])],
                                       "dirty": doc().is_dirty()})
            if u.path == "/api/rename":
                with LOCK:
                    name = doc().rename_column(body["sheet"], int(body["col"]), body.get("name", ""))
                    STATE["cache"].clear()
                    sheet = doc().sheet(body["sheet"])
                    return self._json({"name": name, "dirty": doc().is_dirty(),
                                       "cols": sheet.column_names})
            if u.path == "/api/edit-batch":
                with LOCK:
                    doc().begin_group()
                    n = doc().edit_many(body["sheet"], int(body["row"]), int(body["col"]), body.get("rows") or [])
                    STATE["cache"].clear()
                    return self._json({"applied": n, "dirty": doc().is_dirty()})
            if u.path == "/api/replace":
                with LOCK:
                    from .replace import replace_in_sheet

                    result = replace_in_sheet(doc(), body["sheet"], body.get("find", ""),
                                              body.get("replace", ""), bool(body.get("case")),
                                              bool(body.get("force")))
                    STATE["cache"].clear()
                    result["dirty"] = doc().is_dirty()
                    return self._json(result)
            if u.path in ("/api/insert-rows", "/api/delete-rows", "/api/insert-cols", "/api/delete-cols"):
                with LOCK:
                    sheet_name = body["sheet"]
                    at = int(body.get("at", 0))
                    count = int(body.get("count", 1))
                    if u.path == "/api/insert-rows":
                        n = doc().insert_rows(sheet_name, at, count)
                    elif u.path == "/api/delete-rows":
                        n = doc().delete_rows(sheet_name, at, count)
                    elif u.path == "/api/insert-cols":
                        n = doc().insert_columns(sheet_name, at, count)
                    else:
                        n = doc().delete_columns(sheet_name, at, count)
                    STATE["cache"] = query.QueryCache(10)
                    s = doc().sheet(sheet_name)
                    return self._json({"changed": n, "rows": s.nrows, "cols": s.ncols,
                                       "dirty": doc().is_dirty(), "structural": doc().structural})
            if u.path == "/api/undo":
                with LOCK:
                    r = doc().undo_last()
                    STATE["cache"].clear()
                    return self._json({"changed": r, "dirty": doc().is_dirty()})
            if u.path == "/api/redo":
                with LOCK:
                    r = doc().redo_last()
                    STATE["cache"].clear()
                    return self._json({"changed": r, "dirty": doc().is_dirty()})
            if u.path == "/api/save":
                with LOCK:
                    target = body.get("path")
                    out = doc().save(target, formats=body.get("formats") or {})
                    STATE["cache"] = query.QueryCache(10)
                    return self._json({"saved": str(out), "dirty": doc().is_dirty()})
            if u.path == "/api/open":
                meta = open_document(body["path"])
                try:
                    flag = state_dir() / "reload"
                    flag.write_text(str(time.time()))
                except OSError:
                    pass
                return self._json(meta)
            if u.path == "/api/ask-lite":
                with LOCK:
                    s = doc().sheet(body.get("sheet"))
                    cols = [{"name": s.column_names[i], "kind": s.kinds[i]} for i in range(s.ncols)]
                    from . import nlq
                    ask = nlq.parse(body.get("question", ""), cols)
                    filters = {}
                    for f in ask.filters:
                        if f["op"] in ("in", "between"):
                            filters[f["col"]] = {"op": f["op"], "v": f.get("values")}
                        else:
                            filters[f["col"]] = {"op": f["op"], "v": f.get("value")}
                    table = query.apply_filters(s, filters, body.get("q", ""))
                    value = None
                    if ask.aggregate == "count":
                        value = table.num_rows
                    elif ask.aggregate and ask.column and ask.column in table.column_names:
                        kind = s.kinds[s.col_index(ask.column)]
                        if kind == "num":
                            col = pc.cast(table.column(ask.column), pa.float64())
                            fn = {"sum": pc.sum, "avg": pc.mean, "max": pc.max, "min": pc.min}[ask.aggregate]
                            value = fn(col).as_py()
                        else:
                            ask.notes.append(f"«{ask.column}» — не числовой столбец")
                    return self._json({"mode": "rules", "ask": ask.to_dict(), "value": value,
                                       "rows": table.num_rows, "filters": ask.filters,
                                       "column": ask.column})
            if u.path == "/api/ask":
                with LOCK:
                    payload = ask_hermes(body.get("question", ""), body["sheet"],
                                         body.get("filters") or {}, body.get("q") or "")
                return self._json(payload)
            return self._json({"error": "not found"}, 404)
        except Exception as e:  # noqa: BLE001
            return self._json({"error": f"{type(e).__name__}: {e}"}, 500)


def _cell(v):
    return "" if v is None else str(v)


FIRST_OPEN_TIMEOUT = 90      # macOS может держать запрос доступа к папке сколько угодно


def _first_open(path: str) -> None:
    """Первый файл грузим после старта HTTP: окно не должно ждать разрешений macOS."""
    box: dict[str, str] = {}

    def work() -> None:
        try:
            open_document(path)
        except Exception as e:  # noqa: BLE001
            box["error"] = f"{type(e).__name__}: {e}"

    worker = threading.Thread(target=work, daemon=True)
    worker.start()
    worker.join(FIRST_OPEN_TIMEOUT)
    if worker.is_alive():
        with LOCK:
            STATE["loading"] = False
            STATE["error"] = ("macOS ждёт разрешение на доступ к папке — "
                              "разрешите его в системном диалоге и откройте файл снова")
        return
    if box.get("error"):
        with LOCK:
            STATE["loading"] = False
            STATE["error"] = box["error"]


def serve(path: str | None = None, port: int = 8767, open_browser: bool = False):
    srv = make_server(port)
    url = f"http://127.0.0.1:{port}/"
    # Сначала поднимаем HTTP и показываем пустую таблицу, потом читаем файл:
    # если macOS ждёт разрешение на папку, интерфейс всё равно откроется.
    with LOCK:
        STATE["doc"] = Document.empty()
        STATE["loading"] = bool(path)
        STATE["error"] = None
    if path:
        threading.Thread(target=_first_open, args=(str(path),), daemon=True).start()
    try:
        print(f"serving {url}")
    except UnicodeEncodeError:      # консоль без UTF-8
        print(f"serving {url}")
    if open_browser:
        import webbrowser
        webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    p = sys.argv[1] if len(sys.argv) > 1 else ""
    serve(p, int(sys.argv[2]) if len(sys.argv) > 2 else 8767, open_browser="--open" in sys.argv)