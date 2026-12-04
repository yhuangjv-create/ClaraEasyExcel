"""Bridge guards that must reject bad input without touching Excel."""

from mkr.excel_bridge import ExcelComBridge


def test_invalid_module_names_are_rejected_before_com():
    bridge = ExcelComBridge()

    bad_name = bridge.insert_vba_module("Bad Name", "Option Explicit")
    no_prefix = bridge.insert_vba_module("Other_Module", "Option Explicit")
    assert bad_name["error"] == "invalid_module_name"
    assert no_prefix["error"] == "invalid_module_name"
    assert bridge.insert_vba_module("Clara_Test", "")["error"] == "empty_code"
    assert bridge.run_vba_macro("MergeSheets")["error"] == "invalid_module_name"
    assert bridge.trial_run_vba_module("Bad", "Option Explicit")["error"] == "invalid_module_name"


def test_vba_status_reports_disconnected_instead_of_spawning(monkeypatch):
    # A fresh bridge auto-attaches to any Excel the user has open, so isolate
    # the no-Excel case instead of relying on the desktop state.
    monkeypatch.setattr(ExcelComBridge, "_try_attach", lambda self: False)
    bridge = ExcelComBridge()

    result = bridge.vba_status()

    assert result["ok"] is False

    # A fresh bridge is never attached, even if Excel happens to be running.
    fresh = ExcelComBridge()
    assert fresh.open_vba_trust_center()["error"] == "excel_not_connected"
    assert fresh.prompt_save_as_macro()["error"] == "excel_not_connected"
