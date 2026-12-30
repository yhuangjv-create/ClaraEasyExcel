"""Self-update: version maths, release parsing and checksum enforcement.

No network here — the payload shapes are GitHub's documented JSON, and the
download test serves a local file:// URL.
"""
from __future__ import annotations

import hashlib
import subprocess

import pytest

from mkr import updater
from mkr.updater import UpdateError, is_newer, parse_release, version_tuple


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("v1.27.1", (1, 27, 1)),
        ("1.27.1", (1, 27, 1)),
        ("V2.0", (2, 0)),
        ("1.28.0-rc1", (1, 28, 0)),
        ("garbage", ()),
        ("", ()),
    ],
)
def test_version_tuple(text, expected):
    assert version_tuple(text) == expected


@pytest.mark.parametrize(
    ("remote", "current", "expected"),
    [
        ("1.27.1", "1.27.0", True),
        ("v1.28.0", "1.27.9", True),
        ("1.27", "1.27.0", False),
        ("1.27.0", "1.27.0", False),
        ("1.26.9", "1.27.0", False),
        ("1.27.0.1", "1.27.0", True),
        ("garbage", "1.27.0", False),
    ],
)
def test_is_newer(remote, current, expected):
    assert is_newer(remote, current) is expected


def _payload_asset(name="ClaraEasyExcel-1.28.0-setup.exe", **extra):
    asset = {
        "name": name,
        "size": 35_000_000,
        "browser_download_url": f"https://example.invalid/{name}",
        **extra,
    }
    return asset


def test_parse_release_reads_github_digest():
    payload = {
        "tag_name": "v1.28.0",
        "body": "修了几个 bug",
        "assets": [_payload_asset(digest="sha256:" + "a" * 64)],
    }

    release = parse_release(payload)

    assert release is not None
    assert release.version == "1.28.0"
    assert release.notes == "修了几个 bug"
    assert release.sha256 == "a" * 64
    assert release.size == 35_000_000
    assert release.asset_name == "ClaraEasyExcel-1.28.0-setup.exe"


def test_parse_release_reads_checksum_from_notes():
    payload = {
        "tag_name": "v1.28.0",
        "body": "SHA256: " + "B" * 64,
        "assets": [_payload_asset()],
    }

    release = parse_release(payload)

    assert release is not None
    assert release.sha256 == "b" * 64


def test_parse_release_without_checksum_still_parses():
    release = parse_release({"tag_name": "v1.28.0", "body": "", "assets": [_payload_asset()]})

    assert release is not None and release.sha256 == ""


def test_parse_release_ignores_non_installer_assets():
    payload = {
        "tag_name": "v1.28.0",
        "assets": [
            _payload_asset(name="source.zip"),
            _payload_asset(name="ClaraEasyExcel-1.28.0-setup.exe"),
        ],
    }

    release = parse_release(payload)

    assert release is not None
    assert release.asset_name == "ClaraEasyExcel-1.28.0-setup.exe"


@pytest.mark.parametrize(
    "payload",
    [
        {},
        {"tag_name": "v1.28.0", "assets": []},
        {"tag_name": "not-a-version", "assets": [_payload_asset()]},
        {"tag_name": "v1.28.0", "assets": [_payload_asset(name="ClaraEasyExcel.zip")]},
    ],
)
def test_parse_release_rejects_unusable_payloads(payload):
    assert parse_release(payload) is None


def test_download_verifies_the_checksum(tmp_path):
    payload = b"installer bytes" * 5000
    source = tmp_path / "setup.exe"
    source.write_bytes(payload)
    digest = hashlib.sha256(payload).hexdigest()
    seen: list[tuple[int, int]] = []

    dest = updater.download(
        source.as_uri(),
        tmp_path / "out" / "setup.exe",
        digest,
        progress=lambda done, total: seen.append((done, total)),
    )

    assert dest.read_bytes() == payload
    assert seen and seen[-1][0] == len(payload)


def test_download_rejects_a_bad_checksum_and_keeps_nothing(tmp_path):
    source = tmp_path / "setup.exe"
    source.write_bytes(b"payload")
    dest = tmp_path / "setup.exe"

    with pytest.raises(UpdateError):
        updater.download(source.as_uri(), dest, "0" * 64)

    assert not dest.exists()


def test_download_without_checksum_is_allowed_for_manual_use(tmp_path):
    source = tmp_path / "setup.exe"
    source.write_bytes(b"payload")

    dest = updater.download(source.as_uri(), tmp_path / "copy.exe")

    assert dest.read_bytes() == b"payload"


def test_updates_need_a_frozen_build():
    # Pytest runs from source, so the shipped gate must report "unsupported".
    assert updater.updates_supported() is False


def test_offline_links_point_at_real_hosts():
    # Shown to customers who cannot reach GitHub at all.
    assert updater.BAIDU_PAGE.startswith("https://pan.baidu.com/s/")
    assert updater.BAIDU_CODE in updater.BAIDU_PAGE
    assert updater.RELEASES_PAGE.startswith("https://github.com/")


def test_update_dir_is_a_findable_appdata_folder(tmp_path, monkeypatch):
    # %TEMP% gets cleaned and customers cannot find the file to install by hand.
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    assert updater.update_dir() == tmp_path / "ClaraEasyExcel" / "update"


def test_helper_script_waits_installs_and_relaunches(tmp_path):
    installer = tmp_path / "My App-1.2.3-setup.exe"  # a space must survive quoting
    target = tmp_path / "ClaraEasyExcel.exe"
    log = tmp_path / "update.log"
    script = updater._helper_script(installer, target, log, 4242)

    assert "Get-Process -Id 4242" in script
    assert "WaitForExit" in script
    assert f"$installer = '{installer}'" in script
    assert "'/SILENT'" in script
    assert f"$target = '{target}'" in script
    assert f"$log = '{log}'" in script
    assert "Write-Log" in script


def test_helper_script_installs_into_the_folder_we_already_live_in(tmp_path):
    # Without /DIR a silent upgrade of an all-users install quietly adds a second,
    # per-user copy and leaves the old version running: "the update did nothing".
    target = tmp_path / "Program Files" / "ClaraEasyExcel" / "ClaraEasyExcel.exe"
    log = tmp_path / "update dir" / "update.log"
    script = updater._helper_script(tmp_path / "setup.exe", target, log, 1)

    assert f"'/DIR=\"' + '{target.parent}' + '\"'" in script
    assert f"'/LOG=\"' + '{log}' + '\"'" in script


def test_helper_script_asks_for_elevation_only_when_the_folder_is_protected(tmp_path):
    target = tmp_path / "ClaraEasyExcel.exe"
    script = tmp_path / "update.log"
    plain = updater._helper_script(tmp_path / "setup.exe", target, script, 1, elevated=False)
    admin = updater._helper_script(tmp_path / "setup.exe", target, script, 1, elevated=True)

    assert "RunAs" not in plain
    assert "'/CURRENTUSER'" in plain
    assert "/ALLUSERS" not in plain
    assert "-Verb RunAs" in admin
    assert "'/ALLUSERS'" in admin
    assert "/CURRENTUSER" not in admin


@pytest.mark.parametrize("elevated", [False, True])
def test_helper_always_answers_the_install_mode_question(tmp_path, elevated):
    # Inno shows "install for all users / just me" even when /SILENT is used; an
    # unanswered question is a hidden dialog, i.e. an upgrade that never happens.
    script = updater._helper_script(
        tmp_path / "setup.exe", tmp_path / "app.exe", tmp_path / "u.log", 1, elevated=elevated
    )
    silent_run = script.split("silent installer exit code")[0]
    assert "/CURRENTUSER" in silent_run or "/ALLUSERS" in silent_run


def test_helper_script_falls_back_to_the_visible_wizard(tmp_path):
    # A blocked silent install must not leave the customer with a closed window
    # and no explanation: the same helper opens the normal wizard instead.
    script = updater._helper_script(tmp_path / "setup.exe", tmp_path / "app.exe", tmp_path / "u.log", 1)

    assert script.count("Start-Process -FilePath $installer") == 2
    wizard = script.split("showing the install wizard")[1]
    assert "'/SILENT'" not in wizard
    assert "/CLOSEAPPLICATIONS" in wizard


def test_dir_writable_reports_what_the_installer_will_face(tmp_path, monkeypatch):
    assert updater._dir_writable(tmp_path) is True
    assert list(tmp_path.iterdir()) == []  # the probe file never lingers

    def denied(self, _data):
        raise PermissionError("access denied")

    monkeypatch.setattr(updater.Path, "write_bytes", denied)
    assert updater._dir_writable(tmp_path) is False


def test_powershell_is_named_explicitly(tmp_path):
    # PATH is not guaranteed on a customer PC, so the absolute path is preferred.
    assert updater._powershell().lower().endswith("powershell.exe")


def test_install_and_restart_refuses_a_missing_installer(tmp_path):
    # A vanished download must fail loudly instead of closing the app.
    assert updater.install_and_restart(tmp_path / "gone-setup.exe") is False


def test_install_and_restart_never_starts_the_helper_detached(tmp_path, monkeypatch):
    # DETACHED_PROCESS makes PowerShell 5 exit at once, code 0, script never run:
    # the update "succeeds", installs nothing and leaves no log behind.
    installer = tmp_path / "setup.exe"
    installer.write_bytes(b"MZ")
    seen = {}

    class SlowProc:
        def wait(self, timeout=None):
            raise subprocess.TimeoutExpired("powershell", timeout)

    def fake_popen(cmd, **kwargs):
        seen["cmd"] = cmd
        seen["flags"] = kwargs.get("creationflags", 0)
        return SlowProc()

    monkeypatch.setattr(updater.subprocess, "Popen", fake_popen)
    assert updater.install_and_restart(installer) is True
    assert not seen["flags"] & getattr(subprocess, "DETACHED_PROCESS", 0)
    assert seen["flags"] & getattr(subprocess, "CREATE_NO_WINDOW", 0)
    assert seen["cmd"][-1].endswith(updater.HELPER_NAME)
    assert (tmp_path / updater.HELPER_NAME).is_file()


def test_install_and_restart_reports_a_helper_that_dies_at_once(tmp_path, monkeypatch):
    # The helper waits for us first, so an immediate exit means "nothing will
    # happen": the app must stay open and offer the download folder instead.
    installer = tmp_path / "setup.exe"
    installer.write_bytes(b"MZ")

    class DeadProc:
        def wait(self, timeout=None):
            return 1

    monkeypatch.setattr(updater.subprocess, "Popen", lambda cmd, **kwargs: DeadProc())
    assert updater.install_and_restart(installer) is False


@pytest.mark.parametrize(
    "error, expected",
    [
        (
            "<urlopen error [SSL: CERTIFICATE_VERIFY_FAILED] certificate verify failed: "
            "certificate has expired (_ssl.c:1006)>",
            True,
        ),
        ("certificate verify failed: self-signed certificate", True),
        ("<urlopen error [Errno 11001] getaddrinfo failed>", False),
        ("<urlopen error _ssl.c:990: The handshake operation timed out>", False),
        ("checksum mismatch", False),
        ("", False),
    ],
)
def test_certificate_failures_are_recognised(error, expected):
    # The settings window swaps in a "check your clock / turn off the HTTPS
    # interceptor" hint only for this class of failure.
    assert updater.is_cert_error(error) is expected
