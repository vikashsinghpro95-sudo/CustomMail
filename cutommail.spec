# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for CutomMail (Windows and macOS)."""

from __future__ import annotations

import sys
from pathlib import Path

block_cipher = None
project_root = Path(SPECPATH).resolve()

hidden_imports = [
    "platformdirs",
    "openpyxl",
    "premailer",
    "cssutils",
    "cssselect",
    "encutils",
    "chardet",
    "lxml",
    "lxml.etree",
    "lxml.html",
    "webview",
    "bottle",
]

if sys.platform == "win32":
    hidden_imports.extend(
        [
            "win32com",
            "win32com.client",
            "win32com.client.dynamic",
            "pythoncom",
            "pywintypes",
            "win32api",
            "win32con",
            "win32timezone",
            "winreg",
            "clr",
            "clr_loader",
            "pythonnet",
            "proxy_tools",
            "webview.platforms.winforms",
            "webview.platforms.edgechromium",
            "webview.platforms.win32",
        ]
    )

datas = [
    (str(project_root / "ui"), "ui"),
    (str(project_root / "sample_recipients.xlsx"), "."),
]

a = Analysis(
    [str(project_root / "main.py")],
    pathex=[str(project_root)],
    binaries=[],
    datas=datas,
    hiddenimports=hidden_imports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter",
        "matplotlib",
        "pandas",
        "numpy",
        "PyQt5",
        "PyQt6",
        "PySide2",
        "PySide6",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

if sys.platform == "darwin":
    mac_icon = project_root / "ui" / "cutommail.icns"
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="CutomMail",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.zipfiles,
        a.datas,
        strip=False,
        upx=False,
        name="CutomMail",
    )
    app = BUNDLE(
        coll,
        name="CutomMail.app",
        icon=str(mac_icon) if mac_icon.exists() else None,
        bundle_identifier="com.cutommail.desktop",
        info_plist={
            "CFBundleShortVersionString": "0.2.0",
            "NSAppleEventsUsageDescription": (
                "CutomMail uses AppleScript to compose and send emails via Microsoft Outlook (Legacy Outlook)."
            ),
            "NSHighResolutionCapable": True,
        },
    )
else:
    win_icon = project_root / "ui" / "cutommail.ico"
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="CutomMail",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
        icon=str(win_icon) if win_icon.exists() else None,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.zipfiles,
        a.datas,
        strip=False,
        upx=False,
        upx_exclude=[],
        name="CutomMail",
    )
