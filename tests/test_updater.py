"""Self-update: version maths, release parsing and checksum enforcement.

No network here — the payload shapes are GitHub's documented JSON, and the
download test serves a local file:// URL.
"""
from __future__ import annotations

import hashlib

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
    assert f"-FilePath '{installer}'" in script
    assert "'/SILENT'" in script
    assert f"-FilePath '{target}'" in script
    assert f"$log = '{log}'" in script
    assert "Write-Log" in script


def test_install_and_restart_refuses_a_missing_installer(tmp_path):
    # A vanished download must fail loudly instead of closing the app.
    assert updater.install_and_restart(tmp_path / "gone-setup.exe") is False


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
