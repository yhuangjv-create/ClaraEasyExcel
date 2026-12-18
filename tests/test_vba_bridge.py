"""Bridge guards that must reject bad input without touching Excel."""

from mkr import excel_bridge
from mkr.excel_bridge import ExcelComBridge


def test_macro_soft_error_is_read_from_the_status_bar():
    class FakeApp:
        StatusBar = "ClaraEasyExcel|ERROR|下标越界"

    assert excel_bridge._macro_error(FakeApp()) == "下标越界"
    FakeApp.StatusBar = "ClaraEasyExcel: 12 row(s) calculated"
    assert excel_bridge._macro_error(FakeApp()) == ""
    FakeApp.StatusBar = False
    assert excel_bridge._macro_error(FakeApp()) == ""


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
    assert bridge.run_vba_module_standalone("Bad", "Option Explicit")["error"] == "invalid_module_name"
    assert bridge.run_vba_module_standalone("Clara_Test", "")["error"] == "empty_code"
    assert bridge.undo_vba_run("", "")["error"] == "backup_missing"
    assert bridge.undo_vba_run(r"C:\tmp\missing_undo.xlsm", r"C:\tmp\Book.xlsm")["error"] == "backup_missing"


def test_standalone_run_hosts_the_macro_in_a_scratch_workbook(monkeypatch):
    """Folder macros must run without (and without altering) a user workbook."""
    events = []
    code = "Option Explicit\nPublic Sub Clara_Test()\nEnd Sub"

    class Workbooks:
        def Add(self):
            events.append("add")
            return self._book

        _book = None

    class FakeBook:
        def Close(self, SaveChanges=False):
            events.append(("close", SaveChanges))

    class FakeApp:
        def __init__(self):
            self.Workbooks = Workbooks()
            self.Workbooks._book = FakeBook()
            self.security_values = []
            self._security = 3

        @property
        def AutomationSecurity(self):
            return self._security

        @AutomationSecurity.setter
        def AutomationSecurity(self, value):
            self._security = value
            self.security_values.append(value)

        def Run(self, name):
            events.append(("run", name))

    app = FakeApp()
    bridge = ExcelComBridge()
    monkeypatch.setattr(bridge, "co_init", lambda: None)
    monkeypatch.setattr(bridge, "_excel_for_standalone", lambda: (app, True))
    monkeypatch.setattr(
        excel_bridge, "_vba_insert_raw", lambda book, name, body: events.append("insert")
    )

    result = bridge.run_vba_module_standalone("Clara_Test", code)

    assert result["ok"] is True
    assert result["data"]["started_excel"] is True
    assert events == ["add", "insert", ("run", "Clara_Test.Clara_Test"), ("close", False)]
    # Workbook_Open macros in the folder's files must never fire.
    assert app.security_values == [1, 3]


def test_standalone_never_spawns_a_second_excel_when_a_window_is_unreachable(monkeypatch):
    bridge = ExcelComBridge()
    monkeypatch.setattr(bridge, "_excel_hwnds", lambda: [123])
    monkeypatch.setattr(bridge, "_try_attach", lambda: False)

    assert bridge._excel_for_standalone() == (None, False)
    assert bridge.run_vba_module_standalone("Clara_Test", "Option Explicit")["error"] == "excel_busy"


def test_quit_standalone_excel_only_closes_an_instance_the_bridge_started():
    class Workbooks:
        Count = 0

    class FakeApp:
        def __init__(self):
            self.Workbooks = Workbooks()
            self.quit_called = False

        def Quit(self):
            self.quit_called = True

    bridge = ExcelComBridge()
    app = FakeApp()

    # Attached to the user's Excel: never quit it.
    bridge._excel = app
    bridge._started_standalone = False
    bridge.quit_standalone_excel()
    assert app.quit_called is False
    assert bridge._excel is app

    # Started for this run: close it so no empty window is left behind.
    bridge._started_standalone = True
    bridge.quit_standalone_excel()
    assert app.quit_called is True
    assert bridge._excel is None


def test_quit_standalone_excel_keeps_excel_with_open_workbooks():
    class Workbooks:
        Count = 1

    class FakeApp:
        def __init__(self):
            self.Workbooks = Workbooks()
            self.quit_called = False

        def Quit(self):
            self.quit_called = True

    bridge = ExcelComBridge()
    app = FakeApp()
    bridge._excel = app
    bridge._started_standalone = True
    bridge.quit_standalone_excel()
    assert app.quit_called is False  # still holding a workbook
    assert bridge._started_standalone is False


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
