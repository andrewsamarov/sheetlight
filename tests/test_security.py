"""Безопасность локального приложения: имена файлов, привязка, состояние, код."""
from __future__ import annotations

import os
import re
import stat
from pathlib import Path

import pytest

from app import paths, server


def test_upload_name_cannot_escape_directory():
    assert server.safe_upload_name("../../evil.xlsx") == "evil.xlsx"
    assert server.safe_upload_name("/etc/passwd.xlsx") == "passwd.xlsx"
    assert "/" not in server.safe_upload_name("a/b/c.csv")
    assert ".." not in Path(server.safe_upload_name("..%2F..%2Fx.xlsx")).parts[0][:2]


def test_upload_name_keeps_only_spreadsheets():
    assert server.safe_upload_name("image.png") == "image.png.xlsx"
    assert server.safe_upload_name("отчёт.CSV") == "отчёт.CSV"
    assert server.safe_upload_name("") == "upload.xlsx"
    assert len(server.safe_upload_name("x" * 400 + ".xlsx")) <= 121


def test_upload_limit_is_bounded():
    assert 0 < server.MAX_UPLOAD <= 1024 * 1024 * 1024


def test_server_listens_on_loopback_only():
    srv = server.make_server(0)
    try:
        host, _port = srv.server_address[:2]
        assert host == "127.0.0.1"
        # обратный DNS не выполняется: server_name задан адресом
        assert srv.server_name == "127.0.0.1"
    finally:
        srv.server_close()


def test_state_dir_is_private():
    if os.name == "nt":
        pytest.skip("на Windows права POSIX не применяются, каталог уже в %APPDATA%")
    state = paths.state_dir()
    mode = stat.S_IMODE(state.stat().st_mode)
    assert mode & 0o077 == 0, oct(mode)


@pytest.mark.parametrize("pattern", [r"shell\s*=\s*True", r"\beval\(", r"\bexec\(", r"pickle\."])
def test_no_dangerous_calls_in_app(pattern):
    root = Path(__file__).resolve().parent.parent / "app"
    for path in root.rglob("*.py"):
        text = path.read_text(encoding="utf-8", errors="replace")
        assert not re.search(pattern, text), f"{pattern} найден в {path.name}"


@pytest.mark.parametrize("header,expected", [
    ("127.0.0.1:8767", True),
    ("localhost:8767", True),
    ("127.0.0.1", True),
    ("[::1]:8767", True),
    ("evil.example:8767", False),
    ("127.0.0.1.evil.example:8767", False),
    ("", False),
    (None, False),
])
def test_host_allowed(header, expected):
    assert server.host_allowed(header) is expected


def test_version_is_not_a_placeholder():
    from app.launch import app_version

    v = app_version()
    assert v != "0.0.0-dev"
    assert v.count(".") == 2


def test_protected_dir_flags_macos_folders():
    from app.launch import protected_dir

    home = Path.home()
    assert protected_dir(home / "Desktop" / "отчёт.xlsx")
    assert protected_dir(home / "Documents" / "план.xlsx")
    assert not protected_dir(home / "projects" / "файл.xlsx")
