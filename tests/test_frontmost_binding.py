"""With several Excels open the front-most one must win."""

import pytest

import mkr.excel_bridge as eb

win32gui = pytest.importorskip("win32gui")


def test_focused_excel_wins(monkeypatch):
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: 40)
    monkeypatch.setattr(win32gui, "GetAncestor", lambda hwnd, flag: 20)
    assert eb.ExcelComBridge._foreground_excel([10, 20, 30]) == 20


def test_sidecar_focus_falls_back_to_topmost_excel(monkeypatch):
    # our always-on-top sidecar holds focus → no Excel is focused
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: 99)
    monkeypatch.setattr(win32gui, "GetAncestor", lambda hwnd, flag: 99)
    # EnumWindows is Z-order: first = drawn in front
    assert eb.ExcelComBridge._foreground_excel([10, 20, 30]) == 10


def test_minimised_excel_windows_are_ignored(monkeypatch):
    hwnds = [1, 2, 3]
    monkeypatch.setattr(
        win32gui, "EnumWindows", lambda cb, param: [cb(h, param) for h in hwnds] and True
    )
    monkeypatch.setattr(win32gui, "IsWindowVisible", lambda hwnd: True)
    monkeypatch.setattr(win32gui, "IsIconic", lambda hwnd: hwnd == 2)
    monkeypatch.setattr(win32gui, "GetClassName", lambda hwnd: "XLMAIN")
    assert eb.ExcelComBridge._excel_hwnds() == [1, 3]


def test_no_excel_means_no_binding():
    assert eb.ExcelComBridge._foreground_excel([]) is None


class _FakeWb:
    def __init__(self, name, path):
        self.Name = name
        self.Path = path


class _FakeBooks:
    def __init__(self, items):
        self._items = items

    def __iter__(self):
        return iter(self._items)


class _FakeExcel:
    def __init__(self, books):
        self.Workbooks = _FakeBooks(books)
        self.ActiveWorkbook = books[0]


def test_set_formula_targets_the_picked_workbook():
    """Switching files must not move the write to another workbook."""
    bridge = eb.ExcelComBridge.__new__(eb.ExcelComBridge)
    b = _FakeWb("B.xlsx", r"C:\data")
    bridge._excel = _FakeExcel([_FakeWb("A.xlsx", r"C:\data"), b])

    assert bridge._resolve_workbook("B.xlsx", r"c:\DATA") is b
    assert bridge._resolve_workbook("B.xlsx", r"C:\other") is b  # name fallback
    assert bridge._resolve_workbook("") is bridge._excel.ActiveWorkbook
    assert bridge._resolve_workbook("missing.xlsx") is None

