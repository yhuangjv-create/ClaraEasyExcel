"""Build the Windows installer: icon → PyInstaller folder → Inno Setup EXE.

    python packaging/build.py                # everything
    python packaging/build.py --skip-setup   # only the folder in dist\\ClaraEasyExcel

Outputs
    dist\\ClaraEasyExcel\\ClaraEasyExcel.exe             portable, runnable as is
    dist\\installer\\ClaraEasyExcel-<version>-setup.exe  the installer users get

The installer is per-user by default (no UAC prompt, installed under
%LOCALAPPDATA%\\Programs); "install for all users" is still offered in the
privilege dialog.  Target machines: Windows 10/11 + Microsoft Office.
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PACKAGING = ROOT / "packaging"
DIST = ROOT / "dist"
WORK = ROOT / "build"

sys.path.insert(0, str(ROOT))
from mkr import __version__  # noqa: E402

ISCC_CANDIDATES = [
    Path(r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe"),
    Path(r"C:\Program Files\Inno Setup 6\ISCC.exe"),
    Path.home() / "AppData/Local/Programs/Inno Setup 6/ISCC.exe",
]


def _version_tuple(version: str) -> tuple[int, int, int, int]:
    parts = [int(p) for p in version.split(".") if p.isdigit()][:3]
    while len(parts) < 3:
        parts.append(0)
    return (*parts, 0)


def write_version_resource() -> Path:
    """Windows file properties (right-click → Properties → Details)."""
    a, b, c, d = _version_tuple(__version__)
    target = WORK / "version_info.txt"
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(
        f"""VSVersionInfo(
  ffi=FixedFileInfo(
    filevers=({a}, {b}, {c}, {d}),
    prodvers=({a}, {b}, {c}, {d}),
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo([
      StringTable('080404B0', [
        StringStruct('CompanyName', 'ClaraEasyExcel'),
        StringStruct('FileDescription', 'ClaraEasyExcel - Excel 公式与 VBA 助手'),
        StringStruct('FileVersion', '{__version__}'),
        StringStruct('InternalName', 'ClaraEasyExcel'),
        StringStruct('LegalCopyright', 'Copyright (c) 2026 yhuangjv-create. All rights reserved.'),
        StringStruct('OriginalFilename', 'ClaraEasyExcel.exe'),
        StringStruct('ProductName', 'ClaraEasyExcel'),
        StringStruct('ProductVersion', '{__version__}')
      ])
    ]),
    VarFileInfo([VarStruct('Translation', [2052, 1200])])
  ]
)
""",
        encoding="utf-8",
    )
    return target


def build_icon() -> Path:
    icon = ROOT / "mkr" / "assets" / "clara.ico"
    if not icon.is_file():
        subprocess.run([sys.executable, str(ROOT / "tools" / "make_icon.py")], check=True)
    return icon


def build_app() -> Path:
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--distpath",
        str(DIST),
        "--workpath",
        str(WORK),
        str(PACKAGING / "ClaraEasyExcel.spec"),
    ]
    subprocess.run(cmd, cwd=ROOT, check=True)
    exe = DIST / "ClaraEasyExcel" / "ClaraEasyExcel.exe"
    if not exe.is_file():
        raise SystemExit(f"PyInstaller did not produce {exe}")
    return exe


def find_iscc() -> Path | None:
    for path in ISCC_CANDIDATES:
        if path.is_file():
            return path
    found = shutil.which("ISCC")
    return Path(found) if found else None


def build_installer() -> Path:
    iscc = find_iscc()
    if iscc is None:
        raise SystemExit(
            "Inno Setup not found. Install it (winget install JRSoftware.InnoSetup) "
            "or use --skip-setup and ship dist\\ClaraEasyExcel as a folder."
        )
    cmd = [
        str(iscc),
        f"/DAppVersion={__version__}",
        f"/O{DIST / 'installer'}",
        str(PACKAGING / "installer.iss"),
    ]
    subprocess.run(cmd, cwd=ROOT, check=True)
    setup = DIST / "installer" / f"ClaraEasyExcel-{__version__}-setup.exe"
    if not setup.is_file():
        raise SystemExit(f"Inno Setup did not produce {setup}")
    return setup


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--skip-setup", action="store_true", help="stop after the app folder")
    args = parser.parse_args()

    build_icon()
    resource = write_version_resource()
    print(f"[build] version {__version__} -> {resource}")
    exe = build_app()
    size = sum(f.stat().st_size for f in exe.parent.rglob("*") if f.is_file())
    print(f"[build] app folder: {exe.parent} ({size / 1048576:.0f} MB)")
    if args.skip_setup:
        return 0
    setup = build_installer()
    print(f"[build] installer: {setup} ({setup.stat().st_size / 1048576:.0f} MB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
