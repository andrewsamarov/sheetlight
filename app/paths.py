"""Пути состояния приложения: одинаково работают в бандле и на Windows."""
from __future__ import annotations

import os
import sys
from pathlib import Path


def app_dir() -> Path:
    """Каталог, где лежат данные приложения (app/web, LICENSE) — внутри бандла."""
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    return Path(__file__).resolve().parent.parent


def state_dir() -> Path:
    """Пользовательское состояние: последний файл, порт, кэш parquet."""
    if sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    elif os.name == "nt":
        base = Path(os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming")
    else:
        base = Path(os.environ.get("XDG_STATE_HOME") or Path.home() / ".local" / "state")
    path = base / "sheetlight"
    path.mkdir(parents=True, exist_ok=True)
    try:
        path.chmod(0o700)          # состояние только для владельца
    except OSError:
        pass
    return path


def cache_dir() -> Path:
    path = state_dir() / "cache"
    path.mkdir(parents=True, exist_ok=True)
    return path
