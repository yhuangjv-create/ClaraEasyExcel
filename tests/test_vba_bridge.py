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
    assert bridge.run_vba_module_live("Bad", "Option Explicit")["error"] == "invalid_module_name"
    assert bridge.run_vba_module_live("Clara_Test", "")["error"] == "empty_code"
    assert bridge.undo_vba_run("", "")["error"] == "backup_missing"
    assert bridge.undo_vba_run(r"C:\tmp\missing_undo.xlsm", r"C:\tmp\Book.xlsm")["error"] == "backup_missing"


def test_run_vba_macro_uses_module_qualified_name(monkeypatch):
    # Excel 16 sometimes reports "macro not available" for a bare name in
    # automation instances, so the bridge qualifies it with the module name.
    calls = []

    class FakeExcel:
        def Run(self, name):
            calls.append(name)

    bridge = ExcelComBridge()
    bridge._excel = FakeExcel()
    monkeypatch.setattr(ExcelComBridge, "_with_protection", lambda self, work: work())

    result = bridge.run_vba_macro("Clara_Test")

    assert result == {"ok": True, "data": "Clara_Test"}
    assert calls == ["Clara_Test.Clara_Test"]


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
