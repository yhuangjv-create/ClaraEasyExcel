"""Silently turn on "Trust access to the VBA project object model".

Writing a module through COM fails until this Trust Center toggle is ticked:

    文件 → 选项 → 信任中心 → 信任中心设置 → 宏设置 → 信任对 VBA 工程对象模型的访问
    ("Programmatic access to Visual Basic Project is not trusted")

A brand-new user has it off, so "Run now" would dead-end in a settings hunt we
can spare them: the toggle is a per-user registry value.

    HKCU\\Software\\Microsoft\\Office\\<version>\\Excel\\Security
        AccessVBOM   REG_DWORD  1

Two behaviours of Excel drive the caller's order of operations:

  * the value is read **once, at start-up** — an instance that is already
    running keeps refusing VBProject access (measured on Excel 16);
  * a running Excel writes its cached copy **back on Quit**, so a value we set
    while it is open is reverted to 0 when it closes (also measured).

Hence: quit Excel → write the value → start Excel again.  See
``ExcelComBridge.prepare_vba_access``.
"""
from __future__ import annotations

from typing import Any

OFFICE_ROOT = r"Software\Microsoft\Office"
ACCESS_VBOM = "AccessVBOM"


class RegistryAccess:
    """The tiny slice of winreg this module needs (injectable for tests)."""

    def __init__(self) -> None:
        import winreg

        self.winreg = winreg

    def subkeys(self, path: str) -> list[str]:
        winreg = self.winreg
        found: list[str] = []
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
                index = 0
                while True:
                    try:
                        found.append(str(winreg.EnumKey(key, index)))
                    except OSError:
                        break
                    index += 1
        except OSError:
            return []
        return found

    def has_key(self, path: str) -> bool:
        winreg = self.winreg
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path):
                return True
        except OSError:
            return False

    def read_dword(self, path: str, name: str) -> int | None:
        winreg = self.winreg
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
                value, kind = winreg.QueryValueEx(key, name)
        except OSError:
            return None
        if kind != winreg.REG_DWORD:
            return None
        return int(value)

    def write_dword(self, path: str, name: str, value: int) -> None:
        winreg = self.winreg
        with winreg.CreateKeyEx(
            winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_SET_VALUE
        ) as key:
            winreg.SetValueEx(key, name, 0, winreg.REG_DWORD, int(value))


def security_path(version: str) -> str:
    """Registry path holding the Trust Center macro settings of one Office."""
    return f"{OFFICE_ROOT}\\{version}\\Excel\\Security"


def excel_versions(registry: Any = None) -> list[str]:
    """Every installed Office version that also has an Excel key.

    Office keeps one key per version (11.0 … 16.0) and older ones usually
    linger after an upgrade, so we write the value to all of them instead of
    guessing which one the user's Excel belongs to.
    """
    reg = registry if registry is not None else RegistryAccess()
    office = OFFICE_ROOT
    try:
        names = reg.subkeys(office)
    except OSError:
        return []
    return [name for name in names if reg.has_key(f"{office}\\{name}\\Excel")]


def access_vbom_state(registry: Any = None) -> dict[str, int | None]:
    """Current AccessVBOM value per installed Excel version (None = absent)."""
    reg = registry if registry is not None else RegistryAccess()
    return {
        version: reg.read_dword(security_path(version), ACCESS_VBOM)
        for version in excel_versions(reg)
    }


def enable_access_vbom(registry: Any = None) -> dict:
    """Set AccessVBOM=1 for every installed Excel.  Never raises.

    Returns ``{"ok", "changed", "versions", "error"}``; ``changed`` tells the
    caller whether anything had to be written (so the UI can mention it once).
    """
    try:
        reg = registry if registry is not None else RegistryAccess()
    except Exception:  # winreg missing (non-Windows) or blocked by policy
        return {
            "ok": False,
            "changed": False,
            "versions": [],
            "error": "registry_unavailable",
        }
    versions = excel_versions(reg)
    if not versions:
        return {"ok": False, "changed": False, "versions": [], "error": "no_office"}
    changed = False
    for version in versions:
        path = security_path(version)
        if reg.read_dword(path, ACCESS_VBOM) == 1:
            continue
        try:
            reg.write_dword(path, ACCESS_VBOM, 1)
        except OSError:
            continue
        if reg.read_dword(path, ACCESS_VBOM) == 1:
            changed = True
    enabled = [
        version
        for version in versions
        if reg.read_dword(security_path(version), ACCESS_VBOM) == 1
    ]
    if not enabled:
        # Locked by an administrator policy: only the manual Trust Center path
        # is left, so do not report success.
        return {
            "ok": False,
            "changed": False,
            "versions": versions,
            "error": "registry_denied",
        }
    return {"ok": True, "changed": changed, "versions": enabled, "error": ""}
