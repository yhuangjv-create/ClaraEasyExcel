"""The Windows packaging recipe must stay in sync with the app.

Nothing here builds an EXE (slow, needs Inno Setup); these checks catch the
mistakes that make a release silently wrong: a missing icon, assets the spec
forgets to ship, a version that drifts between the app and the installer.
"""
from __future__ import annotations

import importlib.util
import re
import struct
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PACKAGING = ROOT / "packaging"


def _load_build_module():
    spec = importlib.util.spec_from_file_location("packaging_build", PACKAGING / "build.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _ico_sizes(path: Path) -> list[tuple[int, int]]:
    data = path.read_bytes()
    reserved, kind, count = struct.unpack("<HHH", data[:6])
    assert reserved == 0 and kind == 1, "not an .ico file"
    sizes = []
    for index in range(count):
        entry = data[6 + index * 16: 6 + (index + 1) * 16]
        width = entry[0] or 256
        height = entry[1] or 256
        sizes.append((width, height))
    return sizes


def test_application_icon_ships_every_windows_size():
    sizes = _ico_sizes(ROOT / "mkr" / "assets" / "clara.ico")

    # Explorer asks for 16/32/48/256; the taskbar and Alt-Tab use the rest.
    for wanted in (16, 32, 48, 64, 256):
        assert (wanted, wanted) in sizes
    assert len(sizes) >= 5


def test_spec_ships_the_bundled_examples_and_the_icon():
    spec = (PACKAGING / "ClaraEasyExcel.spec").read_text(encoding="utf-8")

    assert "mkr/examples/files" in spec
    assert "mkr/assets" in spec
    assert 'name="ClaraEasyExcel"' in spec
    assert "console=False" in spec


def test_installer_is_per_user_and_needs_windows_10():
    iss = (PACKAGING / "installer.iss").read_text(encoding="utf-8")

    assert "PrivilegesRequired=lowest" in iss
    assert "MinVersion=10.0" in iss
    assert "OutputBaseFilename={#AppName}-{#AppVersion}-setup" in iss
    assert "{#AppSrc}\\*" in iss


def test_installer_ships_the_chinese_wizard_translation():
    isl = PACKAGING / "ChineseSimplified.isl"

    raw = isl.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf"), "Inno Setup needs a UTF-8 BOM here"
    assert "LanguageName=简体中文" in raw.decode("utf-8-sig")
    assert "ChineseSimplified.isl" in (PACKAGING / "installer.iss").read_text(encoding="utf-8")


def test_version_resource_follows_the_package_version():
    from mkr import __version__

    build = _load_build_module()

    assert build._version_tuple(__version__)[:3] == tuple(
        int(part) for part in __version__.split(".")[:3]
    )
    assert build._version_tuple("1.2") == (1, 2, 0, 0)


def test_pyproject_version_matches_the_package():
    from mkr import __version__

    pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    match = re.search(r'^version\s*=\s*"([^"]+)"', pyproject, re.MULTILINE)

    assert match and match.group(1) == __version__
