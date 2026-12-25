# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller recipe — one folder, no console window, own icon.

Used by ``python packaging/build.py``, which generates the version resource
first, so the EXE properties match ``mkr.__version__``.  Building by hand:

    python -m PyInstaller --noconfirm --clean packaging/ClaraEasyExcel.spec

Why one folder (``--onedir``) instead of a single file: PySide6 unpacks ~200 MB
of Qt DLLs, and a one-file EXE would do that on every start (3–5 s of "nothing
happens" plus a temp-folder cleanup on exit).  The installer ships the folder.
"""
from pathlib import Path

PROJECT = Path(SPECPATH).resolve().parent  # repo root (spec lives in packaging/)

ICON = PROJECT / "mkr" / "assets" / "clara.ico"
VERSION_RESOURCE = PROJECT / "build" / "version_info.txt"

datas = [
    # 43 formula + 31 VBA example workbooks, opened by the Example ▾ button.
    (str(PROJECT / "mkr" / "examples" / "files"), "mkr/examples/files"),
    # Window icon (also embedded in the EXE below, but Qt loads it at runtime).
    (str(PROJECT / "mkr" / "assets" / "clara.ico"), "mkr/assets"),
    # Payment QR codes shown in the VIP activation window.
    (str(PROJECT / "mkr" / "assets" / "qr_wechat.png"), "mkr/assets"),
    (str(PROJECT / "mkr" / "assets" / "qr_alipay.jpg"), "mkr/assets"),
]

# Not imported by the shipped code paths — dropping them keeps the folder small.
excludes = [
    "tkinter",
    "unittest",
    "pydoc",
    "pytest",
    "ruff",
    "PIL",
    "openpyxl",
    "numpy",
    "pandas",
    "matplotlib",
    "IPython",
    "setuptools",
    "pip",
]

a = Analysis(
    [str(PROJECT / "entry.py")],
    pathex=[str(PROJECT)],
    binaries=[],
    datas=datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="ClaraEasyExcel",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ICON),
    version=str(VERSION_RESOURCE) if VERSION_RESOURCE.is_file() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="ClaraEasyExcel",
)
