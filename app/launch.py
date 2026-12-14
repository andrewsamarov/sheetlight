#!/usr/bin/env python3
"""Sheetlight: локальный сервер + нативное окно (pywebview).

  python3 -m app.launch [файл.xlsx]
"""
from __future__ import annotations

import json
import os
import socket
import sys
import threading
import time
from pathlib import Path

from .paths import app_dir, state_dir

ROOT = app_dir()
STATE_DIR = state_dir()
LAST = STATE_DIR / "last.json"
PORT_FILE = STATE_DIR / "port"
RELOAD_FLAG = STATE_DIR / "reload"


def free_port(start: int = 8767) -> int:
    for p in range(start, start + 40):
        with socket.socket() as s:
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    raise RuntimeError("нет свободного порта")


def wait_http(port: int, timeout: float = 20.0) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.5):
                return True
        except OSError:
            time.sleep(0.15)
    return False


def remember(path: Path):
    try:
        LAST.write_text(json.dumps({"path": str(path)}))
    except OSError:
        pass


def last_path() -> Path | None:
    try:
        p = Path(json.loads(LAST.read_text())["path"])
        return p if p.exists() else None
    except Exception:
        return None


WINDOW = None
URL = None
HANDLER = None
OPEN_DELEGATE = None
PENDING: list[str] = []
READY = threading.Event()


def _event_paths(event):
    """Пути файлов из Apple Event 'odoc'."""
    from urllib.parse import unquote

    out: list[str] = []
    try:
        desc = event.paramDescriptorForKeyword_(0x2D2D2D2D)  # '----'
    except Exception:
        return out
    if desc is None:
        return out
    try:
        count = desc.numberOfItems()
    except Exception:
        return out
    for i in range(1, count + 1):
        try:
            item = desc.descriptorAtIndex_(i)
            url = item.coerceToDescriptorType_(0x6675726C)  # 'furl'
            raw = bytes(url.data()).decode("utf-8", "replace")
            if raw.startswith("file://"):
                out.append(unquote(raw[7:]))
        except Exception:
            continue
    return out


def _event_log(message: str) -> None:
    """Диагностика Apple Events: в бандле print не видно."""
    try:
        from .paths import state_dir

        with open(state_dir() / "events.log", "a", encoding="utf-8") as f:
            f.write(message + "\n")
    except OSError:
        pass


def install_open_delegate(on_open) -> bool:
    """macOS отдаёт открытые файлы делегату приложения, а не нашему Apple Event.

    pywebview ставит свой делегат уже после старта окна, поэтому подменяем его
    на подкласс с методом application:openFiles: и делаем это из главного потока.
    """
    global OPEN_DELEGATE
    try:
        import AppKit
        from PyObjCTools import AppHelper
        from webview.platforms.cocoa import BrowserView

        class _Delegate(BrowserView.AppDelegate):          # type: ignore[misc]
            def application_openFiles_(self, app, files):
                try:
                    paths = [str(f) for f in files]
                    _event_log(f"openFiles: {paths}")
                    for path in paths:
                        try:
                            on_open(path)
                        except Exception as e:  # noqa: BLE001
                            _event_log(f"не открылось: {e}")
                finally:
                    app.replyToOpenOrPrint_(AppKit.NSApplicationDelegateReplySuccess)

        def patch() -> None:
            global OPEN_DELEGATE
            delegate = _Delegate.alloc().init()
            AppKit.NSApplication.sharedApplication().setDelegate_(delegate)
            OPEN_DELEGATE = delegate
            _event_log("делегат открытия установлен")

        AppHelper.callAfter(patch)
        return True
    except Exception as e:  # noqa: BLE001
        _event_log(f"делегат открытия недоступен: {e}")
        return False


def install_open_events(on_open) -> bool:
    """Ловим «Открыть с помощью» и двойной клик по файлу (Apple Event odoc)."""
    global HANDLER
    try:
        from AppKit import NSAppleEventManager, NSApplication
        from Foundation import NSObject

        class _OpenHandler(NSObject):
            def handleOpenEvent_withReplyEvent_(self, event, reply):
                # ответ обязателен: без него macOS считает, что приложение
                # не умеет открывать такие файлы, и показывает ошибку формата
                try:
                    paths = _event_paths(event)
                    _event_log(f"odoc: {paths}")
                    for path in paths:
                        try:
                            on_open(path)
                        except Exception as e:  # noqa: BLE001
                            print("не удалось открыть по событию:", e)
                finally:
                    try:
                        reply.sendReply()
                    except Exception:  # noqa: BLE001
                        pass

        NSApplication.sharedApplication()
        HANDLER = _OpenHandler.alloc().init()
        mgr = NSAppleEventManager.sharedAppleEventManager()
        mgr.setEventHandler_andSelector_forEventClass_andEventID_(
            HANDLER, b"handleOpenEvent:withReplyEvent:", 0x61657674, 0x6F646F63  # 'aevt', 'odoc'
        )
        _event_log("обработчик установлен")
        return True
    except Exception as e:  # noqa: BLE001
        _event_log(f"Apple Events недоступны: {e}")
        return False


def on_open_request(path: str):
    """Вызывается из Apple Event: до готовности окна складываем в очередь."""
    if not READY.is_set():
        PENDING.append(path)
        print("odoc в очередь:", path)
        return
    open_file_now(path)


def open_file_now(path):
    """Открыть файл в уже работающем приложении."""
    from . import server

    p = Path(path).expanduser()
    if not p.exists():
        print("файла нет:", p)
        return
    try:
        server.open_document(str(p))
    except Exception as e:  # noqa: BLE001
        print("не открылось:", e)
        return
    remember(p)
    if WINDOW is not None and URL:
        try:
            WINDOW.load_url(URL)
        except Exception:
            pass


PROTECTED = ("Desktop", "Documents", "Downloads", "Library/Mobile Documents")


def protected_dir(path: Path) -> bool:
    """Папки, к которым macOS не пускает без запроса разрешения."""
    try:
        target = Path(path).expanduser().resolve()
    except OSError:
        return False
    for sub in PROTECTED:
        try:
            if target.is_relative_to((Path.home() / sub).resolve()):
                return True
        except (OSError, ValueError):
            continue
    return target.is_relative_to(Path("/Volumes"))


def app_version() -> str:
    """Версия из метаданных пакета, иначе из app.__version__ (так работает в бандле)."""
    from importlib.metadata import PackageNotFoundError, version

    for dist in ("sheetlight", "tablesheet"):
        try:
            return version(dist)
        except PackageNotFoundError:
            continue
        except Exception:  # noqa: BLE001
            break
    from . import __version__

    return __version__


def selftest() -> int:
    """Проверка запуска без окна: сервер, метаданные, строки. Для CI и сборок."""
    import json
    import tempfile
    import urllib.parse
    import urllib.request

    import xlsxwriter

    from . import server

    tmp = Path(tempfile.mkdtemp()) / "selftest.xlsx"
    wb = xlsxwriter.Workbook(str(tmp))
    ws = wb.add_worksheet("Данные")
    ws.write_row(0, 0, ["Товар", "Цена"])
    for i in range(1, 6):
        ws.write_row(i, 0, [f"Товар {i}", i * 10])
    wb.close()

    port = free_port()

    def _serve() -> None:
        try:
            server.serve(str(tmp), port, False)
        except Exception:  # noqa: BLE001
            import traceback

            try:
                traceback.print_exc()
            except UnicodeEncodeError:
                pass

    threading.Thread(target=_serve, daemon=True).start()
    if not wait_http(port):
        print(f"selftest: сервер не поднялся на порту {port}")
        return 1
    # ждём не «первую картинку», а полный разбор: в предпросмотре шапка ещё строка
    deadline = time.time() + 30
    while time.time() < deadline:
        try:
            st = json.load(urllib.request.urlopen(f"http://127.0.0.1:{port}/api/progress",  # nosec B310
                                                  timeout=5))
        except Exception:  # noqa: BLE001
            st = {}
        if st.get("ready"):
            break
        if st.get("error"):
            print(f"selftest: ошибка загрузки {st['error']}")
            return 1
        time.sleep(0.1)
    else:
        print("selftest: полная загрузка не завершилась за 30 секунд")
        return 1
    base = f"http://127.0.0.1:{port}"
    if not base.startswith("http://127.0.0.1:"):      # только свой loopback
        return 1
    meta = json.load(urllib.request.urlopen(base + "/api/meta", timeout=15))  # nosec B310 — свой loopback
    sheet = urllib.parse.quote(meta["sheets"][0]["name"])
    rows = json.load(urllib.request.urlopen(
        f"{base}/api/rows?sheet={sheet}&offset=0&limit=5", timeout=15))  # nosec B310
    ok = meta["sheets"][0]["rows"] == 5 and len(rows["rows"]) == 5
    print(f"selftest: {'ok' if ok else 'FAIL'} {meta['name']} строк={meta['sheets'][0]['rows']}")
    return 0 if ok else 1


def utf8_streams() -> None:
    """Консоль Windows по умолчанию cp1252: русский текст в print падает."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", errors="replace")
        except (ValueError, OSError):
            pass


def main():
    global WINDOW, URL

    utf8_streams()

    if "--version" in sys.argv:
        print(app_version())
        return
    if "--selftest" in sys.argv:
        code = selftest()
        for stream in (sys.stdout, sys.stderr):
            try:
                stream.flush()
            except (AttributeError, ValueError, OSError):
                pass
        # os._exit, а не SystemExit: фоновые потоки не должны держать процесс
        os._exit(code)

    # Apple Events ставим максимально рано: иначе двойной клик по файлу
    # приходит до готовности приложения и теряется. На других ОС не нужно.
    if sys.platform == "darwin":
        install_open_events(on_open_request)

    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    path: Path | None
    if args:
        # файл передали явно (двойной клик, CLI) — открываем, даже если папка защищённая
        path = Path(args[0]).expanduser().resolve()
    else:
        path = last_path()
        # прошлый файл из «Рабочего стола», «Документов» или «Загрузок» сами не открываем:
        # иначе macOS на каждом запуске спрашивает доступ к этим папкам
        if path is not None and sys.platform == "darwin" and protected_dir(path):
            path = None
    if path is not None and not path.exists():
        path = None
    if path is not None:
        remember(path)

    from . import server

    port = free_port()
    th = threading.Thread(target=server.serve, args=(None if path is None else str(path), port, False),
                          daemon=True)
    th.start()
    if not wait_http(port):
        print("сервер не поднялся")
        return
    url = f"http://127.0.0.1:{port}/"
    URL = url

    try:
        PORT_FILE.write_text(str(port))
        RELOAD_FLAG.unlink(missing_ok=True)
    except OSError:
        pass

    def watch_reload():
        while True:
            try:
                if RELOAD_FLAG.exists():
                    RELOAD_FLAG.unlink(missing_ok=True)
                    if WINDOW is not None and URL:
                        WINDOW.load_url(URL)
            except Exception:
                pass
            time.sleep(0.6)

    threading.Thread(target=watch_reload, daemon=True).start()

    def drain():
        READY.wait()
        time.sleep(1.2)
        while PENDING:
            p = PENDING.pop(0)
            open_file_now(p)

    threading.Thread(target=drain, daemon=True).start()

    try:
        import webview

        WINDOW = webview.create_window("Sheetlight", url, width=1380, height=880, min_size=(960, 600))
        READY.set()
        if sys.platform == "darwin":
            def _wire() -> None:
                install_open_delegate(on_open_request)

            webview.start(func=_wire)
        else:
            webview.start()
        try:
            PORT_FILE.unlink(missing_ok=True)
        except OSError:
            pass
    except Exception as e:  # noqa: BLE001
        print("нативное окно недоступно, открываю в браузере:", e)
        import webbrowser
        webbrowser.open(url)
        READY.set()
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()