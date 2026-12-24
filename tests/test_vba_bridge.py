"""Bridge guards that must reject bad input without touching Excel."""

import os

from mkr import excel_bridge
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
    monkeypatch.setattr(
        excel_bridge.vbom,
        "enable_access_vbom",
        lambda *a, **k: {"ok": True, "changed": False, "versions": [], "error": ""},
    )
    monkeypatch.setattr(
        bridge, "_excel_for_standalone", lambda trusted=False: (app, True)
    )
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
    _no_registry(monkeypatch)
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


def test_live_run_keeps_an_xlsx_in_place(monkeypatch, tmp_path):
    # A .xlsx cannot keep a module, so the module is dropped after the run and
    # the results are saved back into the same file — no separate copy appears.
    source = tmp_path / "案例.xlsx"
    source.write_bytes(b"xlsx")
    events = []

    class FakeComponents:
        def __init__(self):
            self.items = {"Clara_Test": "module"}

        def Item(self, name):
            return self.items[name]

        def Remove(self, component):
            events.append(("remove", component))
            self.items.pop("Clara_Test", None)

    class FakeProject:
        Name = "VBAProject"

        def __init__(self):
            self.VBComponents = FakeComponents()

    class FakeBook:
        def __init__(self):
            self.FileFormat = 51
            self.FullName = str(source)
            self.Saved = True
            self.VBProject = FakeProject()

        @property
        def Name(self):
            return os.path.basename(self.FullName)

        def SaveAs(self, path, fmt):  # pragma: no cover - must never run
            events.append("saveas")

        def Save(self):
            events.append("save")

    class FakeApp:
        def __init__(self, book):
            self.ActiveWorkbook = book

        def Run(self, name):
            events.append(("run", name))

    book = FakeBook()
    bridge = ExcelComBridge()
    bridge._excel = FakeApp(book)
    monkeypatch.setattr(bridge, "_rebind", lambda: True)
    monkeypatch.setattr(ExcelComBridge, "_with_protection", lambda self, work: work())
    monkeypatch.setattr(
        excel_bridge, "_vba_insert_raw", lambda b, name, body: ("inserted", None)
    )

    result = bridge.run_vba_module_live("Clara_Test", "Option Explicit")

    assert result["ok"] is True
    assert "saveas" not in events
    assert not (tmp_path / "案例.xlsm").exists()
    assert ("run", "Clara_Test.Clara_Test") in events
    assert events.count("save") == 1
    assert ("remove", "module") in events
    assert result["data"]["original"] == str(source)
    assert result["data"]["macro_enabled"] is False
    assert result["data"]["saved"] is True


def test_live_run_keeps_a_macro_workbook_in_place(monkeypatch, tmp_path):
    source = tmp_path / "账目.xlsm"
    source.write_bytes(b"xlsm")
    events = []

    class FakeBook:
        FileFormat = 52
        FullName = str(source)
        Saved = True

        @property
        def Name(self):
            return os.path.basename(self.FullName)

        @property
        def VBProject(self):
            return type("Project", (), {"Name": "VBAProject"})()

        def SaveAs(self, path, fmt):  # pragma: no cover - must never run
            events.append("saveas")

    class FakeApp:
        ActiveWorkbook = FakeBook()

        def Run(self, name):
            events.append(("run", name))

    bridge = ExcelComBridge()
    bridge._excel = FakeApp()
    monkeypatch.setattr(bridge, "_rebind", lambda: True)
    monkeypatch.setattr(ExcelComBridge, "_with_protection", lambda self, work: work())
    monkeypatch.setattr(
        excel_bridge, "_vba_insert_raw", lambda b, name, body: ("inserted", None)
    )

    result = bridge.run_vba_module_live("Clara_Test", "Option Explicit")

    assert result["ok"] is True
    assert result["data"]["macro_enabled"] is True
    assert result["data"]["saved"] is True
    assert "saveas" not in events


def test_present_active_workbook_raises_the_excel_window(monkeypatch):
    calls = []

    class FakeWindow:
        def Activate(self):
            calls.append("window")

    class FakeBook:
        Name = "结果.xlsm"

        def Activate(self):
            calls.append("book")

    class FakeApp:
        ActiveWorkbook = FakeBook()
        ActiveWindow = FakeWindow()

        def __setattr__(self, name, value):
            calls.append((name, value))
            object.__setattr__(self, name, value)

    bridge = ExcelComBridge()
    bridge._excel = FakeApp()
    monkeypatch.setattr(ExcelComBridge, "_with_protection", lambda self, work: work())

    result = bridge.present_active_workbook()

    assert result["ok"] is True
    assert ("Visible", True) in calls
    assert "book" in calls
    assert "window" in calls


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


def _no_registry(monkeypatch, sink=None):
    """Never let a test write the real AccessVBOM value."""

    def _enable(*_args, **_kwargs):
        if sink is not None:
            sink.append("registry")
        return {"ok": True, "changed": True, "versions": ["16.0"], "error": ""}

    monkeypatch.setattr(excel_bridge.vbom, "enable_access_vbom", _enable)


def test_prepare_vba_access_only_writes_the_value_without_excel(monkeypatch):
    # No Excel window: the write is enough, the next start reads it.
    calls = []
    _no_registry(monkeypatch, calls)
    bridge = ExcelComBridge()

    result = bridge.prepare_vba_access()

    assert result == {"ok": True, "changed": True, "restarted": False, "error": ""}
    assert calls == ["registry"]


def test_prepare_vba_access_leaves_a_trusted_excel_alone(monkeypatch):
    monkeypatch.setattr(excel_bridge.vbom, "enable_access_vbom", lambda *a, **k: 1 / 0)
    bridge = ExcelComBridge()
    bridge._excel = object()
    monkeypatch.setattr(ExcelComBridge, "_vbom_ok", lambda self: True)

    assert bridge.prepare_vba_access() == {
        "ok": True,
        "changed": False,
        "restarted": False,
        "error": "",
    }


def _restart_env(monkeypatch, events, fresh):
    import types

    monkeypatch.setattr(
        excel_bridge,
        "win32com",
        types.SimpleNamespace(
            client=types.SimpleNamespace(DispatchEx=lambda _prog: fresh(events))
        ),
    )
    _no_registry(monkeypatch, events)


def test_restart_for_vbom_saves_reopens_and_writes_after_quit(monkeypatch, tmp_path):
    events = []

    class FakeBook:
        def __init__(self, full, saved=True):
            self.FullName = str(full)
            self.Saved = saved
            self.ReadOnly = False

        @property
        def Name(self):
            return os.path.basename(self.FullName)

        def Save(self):
            events.append(("save", self.FullName))
            self.Saved = True

        def Activate(self):
            events.append(("activate", self.FullName))

    first = tmp_path / "表一.xlsx"
    second = tmp_path / "表二.xlsm"
    first.write_bytes(b"x")
    second.write_bytes(b"x")
    books = [FakeBook(first, saved=True), FakeBook(second, saved=False)]

    class OldApp:
        Workbooks = books
        ActiveWorkbook = books[1]

        def Quit(self):
            events.append("quit")

    class FreshWorkbooks(list):
        def Open(self, path):
            events.append(("open", path))
            book = FakeBook(path)
            self.append(book)
            return book

    class FreshApp:
        def __init__(self):
            self.Workbooks = FreshWorkbooks()
            self.Visible = False
            self.DisplayAlerts = True
            self.Hwnd = 4242

    _restart_env(monkeypatch, events, lambda _events: FreshApp())
    bridge = ExcelComBridge()
    bridge._excel = OldApp()
    bridge._hwnd = 111
    monkeypatch.setattr(bridge, "_excel_hwnds", lambda: [])

    result = bridge._restart_excel_for_vbom()

    assert result["ok"] is True
    assert result["data"]["reopened"] == 2
    # Unsaved work is kept, the value is written only after Excel is gone (a
    # live Excel writes its cached value back on Quit), and the same files
    # come back in the new instance.
    assert events == [
        ("save", str(second)),
        "quit",
        "registry",
        ("open", str(first)),
        ("open", str(second)),
        ("activate", str(second)),
    ]
    assert bridge._excel is not None
    assert bridge._hwnd == 4242


def test_restart_for_vbom_refuses_to_drop_an_untitled_workbook(monkeypatch):
    events = []

    class Untitled:
        FullName = "Book1"
        Saved = False
        ReadOnly = False

    class OldApp:
        Workbooks = [Untitled()]
        ActiveWorkbook = Untitled()

        def Quit(self):  # pragma: no cover - must never run
            events.append("quit")

    _restart_env(monkeypatch, events, lambda _events: None)
    bridge = ExcelComBridge()
    bridge._excel = OldApp()
    monkeypatch.setattr(bridge, "_excel_hwnds", lambda: [])

    result = bridge._restart_excel_for_vbom()

    assert result["error"] == "unsaved_workbook"
    assert events == []
    assert bridge._excel is not None


def test_prepare_vba_access_restarts_once_a_cached_setting_blocks_vbom(monkeypatch):
    bridge = ExcelComBridge()
    bridge._excel = object()
    monkeypatch.setattr(ExcelComBridge, "_vbom_ok", lambda self: False)
    monkeypatch.setattr(
        bridge,
        "_restart_excel_for_vbom",
        lambda: {"ok": True, "data": {"changed": True}},
    )

    result = bridge.prepare_vba_access()

    assert result == {"ok": True, "changed": True, "restarted": True, "error": ""}


def test_prepare_vba_access_reports_why_the_automatic_route_failed(monkeypatch):
    bridge = ExcelComBridge()
    bridge._excel = object()
    monkeypatch.setattr(ExcelComBridge, "_vbom_ok", lambda self: False)
    monkeypatch.setattr(
        bridge,
        "_restart_excel_for_vbom",
        lambda: {"ok": False, "error": "unsaved_workbook"},
    )

    result = bridge.prepare_vba_access()

    assert result == {
        "ok": False,
        "changed": False,
        "restarted": False,
        "error": "unsaved_workbook",
    }


def test_live_run_marks_the_automatic_trust_setup(monkeypatch, tmp_path):
    source = tmp_path / "报表.xlsx"
    source.write_bytes(b"xlsx")

    class FakeBook:
        FileFormat = 51
        FullName = str(source)
        Saved = True
        VBProject = type("Project", (), {"Name": "VBAProject"})()

        @property
        def Name(self):
            return os.path.basename(self.FullName)

        def Save(self):
            pass

    class FakeApp:
        ActiveWorkbook = FakeBook()

        def Run(self, name):
            pass

    bridge = ExcelComBridge()
    bridge._excel = FakeApp()
    monkeypatch.setattr(bridge, "_rebind", lambda: True)
    monkeypatch.setattr(ExcelComBridge, "_with_protection", lambda self, work: work())
    monkeypatch.setattr(
        bridge,
        "prepare_vba_access",
        lambda: {"ok": True, "changed": True, "restarted": True, "error": ""},
    )
    monkeypatch.setattr(
        excel_bridge, "_vba_insert_raw", lambda b, name, body: ("created", None)
    )
    monkeypatch.setattr(excel_bridge, "_vba_remove_raw", lambda b, name: None)

    result = bridge.run_vba_module_live("Clara_Test", "Option Explicit")

    assert result["ok"] is True
    assert result["data"]["vbom_prepared"] is True
    assert result["data"]["vbom_restarted"] is True


def test_live_run_explains_a_failed_automatic_trust_setup(monkeypatch, tmp_path):
    source = tmp_path / "报表.xlsx"
    source.write_bytes(b"xlsx")

    class FakeBook:
        FileFormat = 51
        FullName = str(source)
        Saved = True

        @property
        def VBProject(self):
            raise RuntimeError("Programmatic access to Visual Basic Project is not trusted")

    class FakeApp:
        ActiveWorkbook = FakeBook()

    bridge = ExcelComBridge()
    bridge._excel = FakeApp()
    monkeypatch.setattr(bridge, "_rebind", lambda: True)
    monkeypatch.setattr(ExcelComBridge, "_with_protection", lambda self, work: work())
    monkeypatch.setattr(
        bridge,
        "prepare_vba_access",
        lambda: {"ok": False, "changed": False, "restarted": False, "error": "unsaved_workbook"},
    )

    result = bridge.run_vba_module_live("Clara_Test", "Option Explicit")

    assert result["error"] == "vbom_restart_needed"


def test_vba_status_tells_the_ui_the_restart_is_all_that_is_left(monkeypatch):
    class FakeBook:
        FileFormat = 52

        @property
        def VBProject(self):
            raise RuntimeError("not trusted")

        Name = "报表.xlsm"
        Path = r"C:\tmp"

    class FakeApp:
        ActiveWorkbook = FakeBook()

    _no_registry(monkeypatch)
    bridge = ExcelComBridge()
    bridge._excel = FakeApp()
    monkeypatch.setattr(bridge, "_rebind", lambda: True)
    monkeypatch.setattr(ExcelComBridge, "_with_protection", lambda self, work: work())

    result = bridge.vba_status()

    assert result["ok"] is False
    assert result["error"] == "vbom_pending_restart"
