# -*- mode: python ; coding: utf-8 -*-
import sys

hidden_imports = [
    "pymupdf",
    "pptx",
    "PyQt6",
    "PyQt6.QtCore",
    "PyQt6.QtGui",
    "PyQt6.QtWidgets",
]
if sys.platform == "win32":
    hidden_imports += ["win32com.client", "pythoncom", "pywintypes"]

a = Analysis(
    ["triscreen_presenter.py"],
    pathex=[],
    binaries=[],
    datas=[
        ("app_icon.ico", "."),
        ("app_icon.png", "."),
    ],
    hiddenimports=hidden_imports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="TriScreen_Presenter",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    icon="app_icon.ico",
)
