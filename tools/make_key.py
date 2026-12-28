"""Issue an Ed25519 VIP activation code — author-only tool.

Usage
-----
    python tools\\make_key.py 3F7A-91C2-0B54-DE18    # issue a code
    python tools\\make_key.py --genkey                # new key pair

The buyer pays 9.9 元, then sends the machine code shown in the activation
window.  The code printed here unlocks exactly that PC and nothing else.

The private key lives in ``tools/vip_private_key.txt`` (or the hex in the
``CEE_VIP_KEY`` environment variable) and is **never** shipped: the app only
carries the public key in ``mkr/license.py``, so a reversed EXE cannot mint
codes.  Back the private key up — losing it means publishing a new version
with a new key pair.
"""
from __future__ import annotations

import base64
import os
import sys
import textwrap
from pathlib import Path

ROOT = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent.parent
)
if not getattr(sys, "frozen", False) and str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from mkr import ed25519  # noqa: E402
from mkr.license import (  # noqa: E402
    PUBLIC_KEY_HEX,
    license_message,
    normalize_machine_code,
)

FROZEN = bool(getattr(sys, "frozen", False))
KEY_ENV = "CEE_VIP_KEY"
KEY_NAME = "vip_private_key.txt"
# First hit wins: next to the EXE (or the project root), then tools/, then %APPDATA%.
KEY_CANDIDATES = (
    ROOT / KEY_NAME,
    ROOT / "tools" / KEY_NAME,
    Path(os.environ.get("APPDATA", "")) / "ClaraEasyExcel" / KEY_NAME,
)
KEY_FILE = KEY_CANDIDATES[0]  # where --genkey writes
OUT_DIR = ROOT / "licences"  # generated .lic files
BANNER = "ClaraEasyExcel 开码器 · 作者专用（内含私钥，切勿外发）"


def _token_from(path: Path) -> str:
    """First non-comment line of a key file (the 64-char hex seed)."""
    try:
        lines = path.read_text(encoding="utf-8").splitlines()
    except OSError:
        return ""
    tokens = [ln.strip() for ln in lines if ln.strip() and not ln.strip().startswith("#")]
    return tokens[0] if tokens else ""


def _bundled_key() -> Path | None:
    """The key baked into the single-file EXE by --add-data, if there is one."""
    base = getattr(sys, "_MEIPASS", "")
    if not base:
        return None
    path = Path(base) / KEY_NAME
    return path if path.is_file() else None


def load_seed() -> bytes:
    """32-byte signing seed from the environment, a key file, or the bundled key."""
    raw = os.environ.get(KEY_ENV, "").strip()
    if not raw:
        for path in (*KEY_CANDIDATES, _bundled_key()):
            if path is not None and path.is_file():
                raw = _token_from(path)
                if raw:
                    break
    if not raw:
        searched = "\n".join(f"  - {p}" for p in KEY_CANDIDATES)
        raise SystemExit(
            f"找不到私钥，已查找：\n{searched}\n"
            f"把 {KEY_NAME} 放到本程序旁边，或把私钥十六进制放进环境变量 {KEY_ENV}。"
        )
    try:
        seed = bytes.fromhex(raw)
    except ValueError:
        raise SystemExit("私钥格式不对：应为 64 位十六进制（32 字节）") from None
    if len(seed) != 32:
        raise SystemExit("私钥长度不对：应为 32 字节")
    return seed


def issue_code(machine: str, seed: bytes) -> str:
    """The activation token for one machine (base32 of the 64-byte signature)."""
    signature = ed25519.sign(seed, license_message(machine))
    return base64.b32encode(signature).decode("ascii").rstrip("=")


def wrap_code(code: str) -> str:
    return "\n".join(textwrap.wrap(code, 60))


def write_licence_file(machine: str, code: str, folder: Path = OUT_DIR) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"ClaraEasyExcel-VIP-{machine.replace('-', '')}.lic"
    path.write_text(
        "ClaraEasyExcel VIP 授权文件 / licence file\n"
        f"机器码 machine: {machine}\n"
        f"激活码 code: {wrap_code(code)}\n",
        encoding="utf-8",
    )
    return path


def generate_keypair(force: bool) -> int:
    if KEY_FILE.exists() and not force:
        print(f"{KEY_FILE} 已存在，未覆盖（要重新生成请加 --force，旧激活码会全部失效）")
        return 1
    seed = os.urandom(32)
    KEY_FILE.parent.mkdir(parents=True, exist_ok=True)
    KEY_FILE.write_text(
        "# ClaraEasyExcel VIP 私钥：泄露 = 任何人都能生成有效激活码。\n"
        "# 请备份到安全位置，不要提交到 Git（.gitignore 已排除本文件）。\n"
        "# 丢失后只能换一对新密钥并重新发布程序。\n" + seed.hex() + "\n",
        encoding="utf-8",
    )
    public = ed25519.public_key(seed).hex()
    print(f"私钥已写入：{KEY_FILE}")
    print(f"新公钥：{public}")
    print("请把 mkr/license.py 里的 PUBLIC_KEY 换成上面这串十六进制，然后重新打包。")
    return 0


def _run(argv: list[str]) -> int:
    print(BANNER)
    print()
    if "--genkey" in argv[1:]:
        return generate_keypair(force="--force" in argv[1:])

    raw = " ".join(a for a in argv[1:] if not a.startswith("--")).strip()
    if not raw:
        raw = input("请粘贴用户发来的机器码，然后回车：").strip()
    machine = normalize_machine_code(raw)
    if not machine:
        print("机器码格式不对：应为 16 位十六进制（4 组），例如 3F7A-91C2-0B54-DE18")
        return 2

    seed = load_seed()
    if ed25519.public_key(seed).hex() != PUBLIC_KEY_HEX:
        print(
            "注意：这把私钥和程序内置的公钥不匹配，用户端会提示「激活码不正确」。\n"
            f"  私钥对应公钥：{ed25519.public_key(seed).hex()}\n"
            f"  程序内置公钥：{PUBLIC_KEY_HEX}"
        )
        return 3

    code = issue_code(machine, seed)
    path = write_licence_file(machine, code)
    print(f"机器码：{machine}")
    print("激活码：")
    print(wrap_code(code))
    print(f"\n授权文件已生成：{path}（可直接发给用户，让他在激活窗口点「导入文件」）")
    return 0


def main(argv: list[str]) -> int:
    """Console entry point; the frozen EXE holds the window open for reading."""
    try:
        code = _run(argv)
    except SystemExit as exc:  # load_seed reports problems by raising
        if isinstance(exc.code, str):
            print(exc.code)
        code = 1
    if FROZEN:
        try:
            input("\n按回车键关闭窗口…")
        except (EOFError, KeyboardInterrupt):
            pass
    return code


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
