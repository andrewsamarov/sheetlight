#!/usr/bin/env python3
"""Запуск приложения: локальный сервер + нативное окно (pywebview).

  python3 -m app.launch [файл.xlsx]
"""
from __future__ import annotations

import json
import socket
import sys
import threading
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
STATE_DIR = Path.home() / "Library" / "Application Support" / "wbtable"
STATE_DIR.mkdir(parents=True, exist_ok=True)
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
PENDING: list[str] = []
READY = threading.Event()


def _event_paths(event):
    """Пути файлов из Apple Event 'odoc'."""
    from urllib.parse import unquote

    out = []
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


def install_open_events(on_open) -> bool:
    """Ловим «Открыть с помощью» и двойной клик по файлу (Apple Event odoc)."""
    global HANDLER
    try:
        from AppKit import NSAppleEventManager, NSApplication
        from Foundation import NSObject

        class _OpenHandler(NSObject):
            def handleOpenEvent_withReplyEvent_(self, event, reply):
                paths = _event_paths(event)
                print("odoc:", paths)
                for path in paths:
                    try:
                        on_open(path)
                    except Exception as e:  # noqa: BLE001
                        print("не удалось открыть по событию:", e)

        NSApplication.sharedApplication()
        HANDLER = _OpenHandler.alloc().init()
        mgr = NSAppleEventManager.sharedAppleEventManager()
        mgr.setEventHandler_andSelector_forEventClass_andEventID_(
            HANDLER, b"handleOpenEvent:withReplyEvent:", 0x61657674, 0x6F646F63  # 'aevt', 'odoc'
        )
        print("Apple Events: обработчик установлен")
        return True
    except Exception as e:  # noqa: BLE001
        print("Apple Events недоступны:", e)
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


def pick_file() -> Path | None:
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        name = filedialog.askopenfilename(
            title="Открыть таблицу",
            filetypes=[("Таблицы", "*.xlsx *.xlsm *.xls *.csv"), ("Все файлы", "*.*")],
        )
        root.destroy()
        return Path(name) if name else None
    except Exception:
        return None


def main():
    global WINDOW, URL

    # Apple Events ставим максимально рано: иначе двойной клик по файлу
    # приходит до готовности приложения и теряется.
    install_open_events(on_open_request)

    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    path = Path(args[0]).expanduser().resolve() if args else last_path()
    if path is None or not path.exists():
        path = pick_file()
        if path is None:
            print("файл не выбран — выходим")
            return
    remember(path)

    from . import server

    port = free_port()
    th = threading.Thread(target=server.serve, args=(str(path), port, False), daemon=True)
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

        WINDOW = webview.create_window("Table", url, width=1380, height=880, min_size=(960, 600))
        READY.set()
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