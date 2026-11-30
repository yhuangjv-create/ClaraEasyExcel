"""Regression: the sidecar must never launch Excel by itself (v1.3.12).

Cold start used to spawn a blank Excel.  `connect()` retried for 8 s and then
called `Dispatch` as soon as no Excel window existed yet — so when the app
started a moment before the user's own Excel appeared, it created an empty
workbook of its own.  `connect()` now only reports the state; the window keeps
re-attaching in the background.
"""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

from mkr import excel_bridge


@pytest.fixture
def bridge(monkeypatch):
    if excel_bridge.win32com is None:
        pytest.skip("pywin32 not installed")
    instance = excel_bridge.ExcelComBridge()
    monkeypatch.setattr(instance, "co_init", lambda: None)
    monkeypatch.setattr(excel_bridge.time, "sleep", lambda _seconds: None)
    monkeypatch.setattr(instance, "_try_attach", lambda: False)

    spawned: list[str] = []
    monkeypatch.setattr(
        excel_bridge.win32com.client,
        "Dispatch",
        lambda prog_id: spawned.append(prog_id),
        raising=False,
    )
    instance.spawned = spawned
    return instance


def test_connect_never_starts_excel(bridge, monkeypatch):
    monkeypatch.setattr(bridge, "_excel_hwnds", lambda: [])

    result = bridge.connect()

    assert result == {"ok": False, "error": "excel_not_running"}
    assert bridge.spawned == []


def test_connect_reports_busy_when_a_window_exists(bridge, monkeypatch):
    monkeypatch.setattr(bridge, "_excel_hwnds", lambda: [123])

    result = bridge.connect()

    assert result == {"ok": False, "error": "excel_busy"}
    assert bridge.spawned == []
