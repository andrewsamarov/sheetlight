# -*- mode: python ; coding: utf-8 -*-
"""Сборка Sheetlight одной командой (macOS .app / Windows .exe).

    python -m PyInstaller packaging/wbtable.spec --noconfirm

macOS: dist/Table.app, Windows: dist/Table/Table.exe (onedir — быстрее стартует,
чем onefile, и не распаковывается на диск при каждом запуске).
"""
import sys
from pathlib import Path

ROOT = Path(SPECPATH).resolve().parent          # noqa: F821 — SPECPATH даёт PyInstaller
NAME = "Sheetlight"

sys.path.insert(0, str(ROOT))
from app import __version__ as VERSION  # noqa: E402

hidden = ["app.paths"]
if sys.platform == "darwin":
    hidden += ["webview.platforms.cocoa"]
elif sys.platform == "win32":
    hidden += ["webview.platforms.edgechromium", "webview.platforms.winforms"]

a = Analysis(
    [str(ROOT / "packaging" / "entry.py")],
    pathex=[str(ROOT)],
    binaries=[],
    datas=[
        (str(ROOT / "app" / "web"), "app/web"),
        (str(ROOT / "LICENSE"), "."),
        (str(ROOT / "NOTICE"), "."),
    ],
    hiddenimports=hidden,
    hookspath=[],
    runtime_hooks=[],
    excludes=["tkinter", "matplotlib", "pytest", "PyQt5", "PySide6"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name=NAME,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name=NAME)

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name=f"{NAME}.app",
        icon=None,
        bundle_identifier="dev.sheetlight.app",
        info_plist={
            "CFBundleName": NAME,
            "CFBundleDisplayName": NAME,
            "CFBundleShortVersionString": VERSION,
            "NSHighResolutionCapable": True,
            "NSRequiresAquaSystemAppearance": False,
            "NSDesktopFolderUsageDescription": "Sheetlight открывает таблицы, которые вы выбрали, где бы они ни лежали.",
            "NSDocumentsFolderUsageDescription": "Sheetlight открывает таблицы из папки «Документы» по вашему выбору.",
            "NSDownloadsFolderUsageDescription": "Sheetlight открывает таблицы из папки «Загрузки» по вашему выбору.",
            "NSRemovableVolumesUsageDescription": "Sheetlight открывает таблицы с внешних дисков по вашему выбору.",
            # Без этого macOS не считает приложение обработчиком таблиц и отвечает
            # «не удалось открыть файлы в формате Office Open XML spreadsheet».
            "CFBundleDocumentTypes": [
                {
                    "CFBundleTypeName": "Spreadsheet",
                    "CFBundleTypeRole": "Editor",
                    "LSHandlerRank": "Alternate",
                    "LSItemContentTypes": [
                        "org.openxmlformats.spreadsheetml.sheet",
                        "org.openxmlformats.spreadsheetml.sheet.macroEnabled.12",
                        "org.openxmlformats.spreadsheetml.template",
                        "com.microsoft.excel.xls",
                        "public.comma-separated-values-text",
                        "public.tab-separated-values-text",
                    ],
                    "CFBundleTypeExtensions": [
                        "xlsx", "xlsm", "xltx", "xls", "csv", "tsv",
                    ],
                },
            ],
        },
    )
