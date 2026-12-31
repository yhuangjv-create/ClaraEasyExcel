"""Self-update from a public GitHub Releases page — no server of our own.

Flow: read the "latest release" JSON → compare tags → download the installer
asset → check its SHA-256 → hand over to a detached PowerShell that waits for
this process to exit, runs the installer silently into *this* folder and reopens
the app.  If the silent run fails (antivirus, policy, a declined UAC prompt) the
same helper shows the normal install wizard instead of giving up.

Only the *public* release repository is contacted, and only over HTTPS.  The
SHA-256 published with the release is mandatory: a release without it is never
installed automatically, so a hijacked connection cannot push an EXE.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.request
from dataclasses import dataclass
from pathlib import Path

from mkr import __version__

REPO = "yhuangjv-create/ClaraEasyExcel-releases"
API_URL = f"https://api.github.com/repos/{REPO}/releases/latest"
# The list page, not ``/releases/latest``: the latter needs a server-side 302 and
# proxies/accelerators often swallow it, which looked like "the link never opens".
RELEASES_PAGE = f"https://github.com/{REPO}/releases"
# Fallback for machines that cannot reach GitHub at all (many customers need an
# accelerator for it): the same installer is mirrored on Baidu Netdisk.
BAIDU_PAGE = "https://pan.baidu.com/s/1fY5zMaptp1pmiwxUpSfpmQ?pwd=9999"
BAIDU_CODE = "9999"

ASSET_PREFIX = "claraeasyexcel-"
ASSET_SUFFIX = "-setup.exe"
_USER_AGENT = f"ClaraEasyExcel-Updater/{__version__}"
_TIMEOUT = 10
_CHUNK = 64 * 1024
_SHA_RE = re.compile(r"sha256[^0-9a-f]{0,3}([0-9a-f]{64})", re.IGNORECASE)


class UpdateError(Exception):
    """Anything that stops an update: network, bad payload, bad checksum."""


@dataclass(frozen=True)
class Release:
    version: str
    tag: str
    notes: str
    asset_name: str
    asset_url: str
    size: int
    sha256: str  # "" when the release forgot to publish one


def current_version() -> str:
    return __version__


def updates_supported() -> bool:
    """Auto-update needs a frozen Windows build (it replaces the EXE)."""
    return bool(getattr(sys, "frozen", False)) and os.name == "nt"


# A local HTTPS interceptor (GitHub accelerator, antivirus web shield, company
# proxy) or a wrong system clock makes the TLS handshake reject the certificate.
# The failure arrives as a URLError message, so it is matched on its text.
_CERT_MARKERS = ("CERTIFICATE_VERIFY_FAILED", "certificate verify failed")


def is_cert_error(error: object) -> bool:
    """True when the update server's certificate could not be verified."""
    text = str(error)
    return any(marker in text for marker in _CERT_MARKERS)


def version_tuple(text: str) -> tuple[int, ...]:
    """'v1.27.1' → (1, 27, 1); 'nope' → ()."""
    numbers: list[int] = []
    for part in str(text).strip().lstrip("vV").replace("-", ".").split("."):
        digits = ""
        for ch in part:
            if not ch.isdigit():
                break
            digits += ch
        if not digits:
            break
        numbers.append(int(digits))
    return tuple(numbers)


def is_newer(remote: str, current: str | None = None) -> bool:
    """True when `remote` is a later version than `current` (default: this build)."""
    newer = version_tuple(remote)
    older = version_tuple(current if current is not None else __version__)
    if not newer or not older:
        return False
    width = max(len(newer), len(older))
    return newer + (0,) * (width - len(newer)) > older + (0,) * (width - len(older))


def _checksum(asset: dict, notes: str) -> str:
    """SHA-256 from the asset digest, else from a 'SHA256: …' line in the notes."""
    digest = str(asset.get("digest") or "")
    if digest.lower().startswith("sha256:"):
        candidate = digest.split(":", 1)[1].strip().lower()
        if len(candidate) == 64:
            return candidate
    found = _SHA_RE.search(notes)
    return found.group(1).lower() if found else ""


def parse_release(payload: dict) -> Release | None:
    """The installer release described by GitHub's JSON, or None if unusable."""
    if not isinstance(payload, dict):
        return None
    tag = str(payload.get("tag_name") or payload.get("name") or "")
    numbers = version_tuple(tag)
    if not numbers:
        return None
    notes = str(payload.get("body") or "")
    for asset in payload.get("assets") or []:
        name = str(asset.get("name") or "")
        lowered = name.lower()
        if not (lowered.startswith(ASSET_PREFIX) and lowered.endswith(ASSET_SUFFIX)):
            continue
        url = str(asset.get("browser_download_url") or "")
        if not url:
            continue
        try:
            size = int(asset.get("size") or 0)
        except (TypeError, ValueError):
            size = 0
        return Release(
            version=".".join(str(n) for n in numbers),
            tag=tag,
            notes=notes,
            asset_name=name,
            asset_url=url,
            size=size,
            sha256=_checksum(asset, notes),
        )
    return None


def fetch_latest(timeout: float = _TIMEOUT) -> Release:
    """Ask GitHub for the newest release; raises UpdateError on any problem."""
    request = urllib.request.Request(
        API_URL,
        headers={"User-Agent": _USER_AGENT, "Accept": "application/vnd.github+json"},
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except Exception as exc:  # network, DNS, TLS, JSON — all the same to the caller
        raise UpdateError(str(exc) or exc.__class__.__name__) from exc
    release = parse_release(payload)
    if release is None:
        raise UpdateError("release has no installer asset")
    return release


def download(
    url: str,
    dest: Path,
    expected_sha256: str = "",
    *,
    progress=None,
    timeout: float = _TIMEOUT,
) -> Path:
    """Save `url` to `dest`, refusing anything that fails the checksum."""
    dest = Path(dest)
    digest = hashlib.sha256()
    done = 0
    request = urllib.request.Request(url, headers={"User-Agent": _USER_AGENT})
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            try:
                total = int(response.headers.get("Content-Length") or 0)
            except (TypeError, ValueError):
                total = 0
            dest.parent.mkdir(parents=True, exist_ok=True)
            with open(dest, "wb") as handle:
                while True:
                    chunk = response.read(_CHUNK)
                    if not chunk:
                        break
                    handle.write(chunk)
                    digest.update(chunk)
                    done += len(chunk)
                    if progress is not None:
                        progress(done, total)
    except Exception as exc:
        dest.unlink(missing_ok=True)
        raise UpdateError(str(exc) or exc.__class__.__name__) from exc

    if expected_sha256 and digest.hexdigest() != expected_sha256.lower():
        dest.unlink(missing_ok=True)
        raise UpdateError("checksum mismatch")
    return dest


HELPER_NAME = "install-update.ps1"
LOG_NAME = "update.log"


def update_dir() -> Path:
    """Where installers are kept: ``%LOCALAPPDATA%\\ClaraEasyExcel\\update``.

    Not %TEMP%: the customer has to be able to find the file by hand when the
    silent install is blocked (antivirus, policy), and Temp gets cleaned.
    """
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA")
    root = Path(base) if base else Path.home() / ".claraeasyexcel"
    return root / "ClaraEasyExcel" / "update"


def _ps_quote(value: Path | str) -> str:
    """A single-quoted PowerShell literal; embedded quotes are doubled."""
    return "'" + str(value).replace("'", "''") + "'"


def _dir_writable(folder: Path) -> bool:
    """Can this process replace files in ``folder`` without elevation?

    ``%LOCALAPPDATA%\\Programs`` (a per-user install) says yes; ``Program Files``
    (an "all users" install) says no.  That answer decides whether the installer
    needs the UAC prompt — and a silent setup that needs elevation but never gets
    it is exactly what silently does nothing on a customer machine.
    """
    probe = folder / f".write-test-{os.getpid()}"
    try:
        probe.write_bytes(b"")
        probe.unlink()
    except OSError:
        return False
    return True


def _installer_arguments(target: Path, log_path: Path, elevated: bool, silent: bool) -> str:
    """A PowerShell array literal with the switch list for one install attempt.

    Two switches carry the weight:

    * ``/CURRENTUSER`` (or ``/ALLUSERS`` when the app sits where only an
      administrator can write).  Inno asks "install for all users or just me?"
      with a dialog that is *also shown for a silent install*, so a helper that
      does not answer the question up front hangs forever on a hidden dialog —
      the app has already closed by then, so the customer just sees nothing.
    * ``/DIR``: without it a silent upgrade of an "all users" installation
      quietly installs a *second*, per-user copy into ``%LOCALAPPDATA%\\Programs``
      and leaves the old version running, which looks like "the update did
      nothing".
    """
    switches = ['/NORESTART', '/CLOSEAPPLICATIONS', '/RESTARTAPPLICATIONS']
    if silent:
        switches[:0] = ['/SILENT', '/SUPPRESSMSGBOXES']
    switches.append('/ALLUSERS' if elevated else '/CURRENTUSER')
    args = ",\n  ".join(f"'{s}'" for s in switches)
    return (
        "(\n  "
        + args
        + ',\n  (\'/DIR="\' + '
        + _ps_quote(target.parent)
        + ' + \'"\'),\n  (\'/LOG="\' + '
        + _ps_quote(log_path)
        + ' + \'"\')\n)'
    )


def _helper_script(installer: Path, target: Path, log_path: Path, pid: int, elevated: bool = False) -> str:
    """The deferred half of an update: wait for us, install, relaunch, log it."""
    silent = _installer_arguments(target, log_path, elevated, silent=True)
    wizard = _installer_arguments(target, log_path, elevated, silent=False)
    verb = " -Verb RunAs" if elevated else ""
    return (
        "$ErrorActionPreference = 'Continue'\n"
        f"$log = {_ps_quote(log_path)}\n"
        "function Write-Log($m) {\n"
        "  try { Add-Content -LiteralPath $log "
        "-Value (((Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ' + $m)) } catch {}\n"
        "}\n"
        f"$installer = {_ps_quote(installer)}\n"
        f"$target = {_ps_quote(target)}\n"
        "Write-Log 'update helper started'\n"
        f"try {{ $p = Get-Process -Id {pid} -ErrorAction SilentlyContinue; "
        "if ($p) { $p.WaitForExit() } } "
        "catch { Write-Log ('wait failed: ' + $_) }\n"
        "Write-Log 'app exited, running the installer'\n"
        "$ok = $false\n"
        "$canceled = $false\n"
        "try {\n"
        f"  $proc = Start-Process -FilePath $installer -ArgumentList {silent}{verb} -Wait -PassThru\n"
        "  Write-Log ('silent installer exit code: ' + $proc.ExitCode)\n"
        "  $ok = ($proc.ExitCode -eq 0)\n"
        "} catch {\n"
        "  Write-Log ('silent installer failed: ' + $_)\n"
        "  $canceled = ($_ -match 'cancel|取消')\n"
        "}\n"
        # A helper the customer can see beats a hidden window that does nothing.
        "if (-not $ok -and -not $canceled) {\n"
        "  Write-Log 'silent install failed, showing the install wizard'\n"
        "  try {\n"
        f"    $proc = Start-Process -FilePath $installer -ArgumentList {wizard}{verb} -Wait -PassThru\n"
        "    Write-Log ('wizard exit code: ' + $proc.ExitCode)\n"
        "    $ok = ($proc.ExitCode -eq 0)\n"
        "  } catch { Write-Log ('wizard failed: ' + $_) }\n"
        "}\n"
        "try {\n"
        "  if (Test-Path -LiteralPath $target) {\n"
        "    Write-Log ('installed version: ' + (Get-Item -LiteralPath $target).VersionInfo.FileVersion)\n"
        "    Start-Process -FilePath $target\n"
        "    Write-Log 'relaunched'\n"
        "  } else { Write-Log ('target missing: ' + $target) }\n"
        "} catch { Write-Log ('relaunch failed: ' + $_) }\n"
        "Write-Log ('update helper finished, ok=' + $ok)\n"
    )


def _powershell() -> str:
    """The PowerShell bundled with Windows; PATH is not guaranteed on a customer PC."""
    windir = os.environ.get("SystemRoot") or os.environ.get("WINDIR") or r"C:\Windows"
    exe = Path(windir) / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    return str(exe) if exe.is_file() else "powershell"


def install_and_restart(installer: Path) -> bool:
    """Hand the EXE to a detached shell: wait for us to exit, install, relaunch.

    The work goes into a script *file* next to the installer instead of a long
    ``-Command`` string, so paths with spaces survive intact, and every step is
    appended to ``update.log`` — a silent installer that dies leaves evidence
    instead of vanishing with the progress bar.
    """
    if os.name != "nt":
        return False
    installer = Path(installer)
    if not installer.is_file():
        return False
    target = Path(sys.executable)
    folder = installer.parent
    script_path = folder / HELPER_NAME
    elevated = not _dir_writable(target.parent)
    try:
        folder.mkdir(parents=True, exist_ok=True)
        # utf-8-sig: Windows PowerShell 5 reads a BOM-less file as ANSI
        script_path.write_text(
            _helper_script(installer, target, folder / LOG_NAME, os.getpid(), elevated),
            encoding="utf-8-sig",
        )
    except OSError:
        return False
    # CREATE_NO_WINDOW gives the helper its own invisible console, and the new
    # process group keeps it alive after we quit.  DETACHED_PROCESS must *not* be
    # added: on Windows 10/11 that makes PowerShell 5 exit immediately with code 0
    # without ever running the script — the Popen succeeds, the install never
    # happens and there is not even a log to show for it.
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    try:
        helper = subprocess.Popen(  # noqa: S603 - fixed, self-built command line
            [
                _powershell(),
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-WindowStyle",
                "Hidden",
                "-File",
                str(script_path),
            ],
            close_fds=True,
            creationflags=flags,
        )
    except OSError:
        return False
    # The helper's first act is to wait for *us* to exit, so an early exit means
    # it never got going.  Saying so beats pretending the update is under way:
    # the caller then shows the download folder instead of closing the app.
    try:
        helper.wait(timeout=2.0)
    except subprocess.TimeoutExpired:
        return True
    return False
