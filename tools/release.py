"""Cut a release: build the installer, hash it, publish to the release repo.

    python tools\\release.py                      build + write the release notes
    python tools\\release.py --skip-build          reuse dist\\installer\\*.exe
    python tools\\release.py --publish --notes "修好了合并问题"

The SHA-256 line is not optional: the in-app updater refuses any release that
does not publish one, so this script always writes it into the notes.
Publishing needs the GitHub CLI (``gh auth login`` once).
"""
from __future__ import annotations

import argparse
import hashlib
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from mkr import __version__  # noqa: E402
from mkr.updater import REPO  # noqa: E402

INSTALLER_DIR = ROOT / "dist" / "installer"
BUILD_SCRIPT = ROOT / "packaging" / "build.py"


def sha256_of(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def find_installer(version: str) -> Path:
    expected = INSTALLER_DIR / f"ClaraEasyExcel-{version}-setup.exe"
    if expected.is_file():
        return expected
    candidates = sorted(INSTALLER_DIR.glob("ClaraEasyExcel-*-setup.exe"), key=lambda p: p.stat().st_mtime)
    if not candidates:
        raise SystemExit(f"没找到安装包：先运行 python packaging\\build.py（{INSTALLER_DIR}）")
    return candidates[-1]


def build() -> None:
    print("正在打包…")
    result = subprocess.run([sys.executable, str(BUILD_SCRIPT)], cwd=str(ROOT), check=False)
    if result.returncode != 0:
        raise SystemExit("打包失败，先看上面的输出")


def write_notes(version: str, installer: Path, digest: str, notes: str) -> Path:
    body = (
        f"## v{version}\n\n"
        f"{notes.strip() or '见 CHANGELOG / see CHANGELOG'}\n\n"
        f"安装包 / installer: `{installer.name}`\n\n"
        f"SHA256: {digest}\n"
    )
    path = INSTALLER_DIR / f"release-v{version}.md"
    path.write_text(body, encoding="utf-8")
    return path


def publish(version: str, installer: Path, notes_file: Path) -> int:
    if shutil.which("gh") is None:
        print("没有找到 GitHub CLI（gh）。手动上传也可以：把安装包和下面的说明贴到发布页。")
        return 1
    command = [
        "gh",
        "release",
        "create",
        f"v{version}",
        str(installer),
        "-R",
        REPO,
        "-t",
        f"v{version}",
        "-F",
        str(notes_file),
    ]
    print("正在发布：", " ".join(command))
    return subprocess.run(command, check=False).returncode


def main(argv: list[str]) -> int:
    # CI consoles on Windows default to a legacy code page; never die on Chinese output.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass

    parser = argparse.ArgumentParser(description="打包并发布新版本")
    parser.add_argument("--skip-build", action="store_true", help="不重新打包，直接用现有安装包")
    parser.add_argument("--notes", default="", help="本次更新说明（会写进发布说明）")
    parser.add_argument("--publish", action="store_true", help="用 gh 直接发布到 GitHub Release")
    args = parser.parse_args(argv[1:])

    if not args.skip_build:
        build()
    installer = find_installer(__version__)
    digest = sha256_of(installer)
    notes_file = write_notes(__version__, installer, digest, args.notes)

    print(f"版本：v{__version__}")
    print(f"安装包：{installer}（{installer.stat().st_size / 1048576:.1f} MB）")
    print(f"SHA256：{digest}")
    print(f"发布说明：{notes_file}")
    if args.publish:
        return publish(__version__, installer, notes_file)
    print("\n下一步：python tools\\release.py --skip-build --publish --notes \"……\"")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
