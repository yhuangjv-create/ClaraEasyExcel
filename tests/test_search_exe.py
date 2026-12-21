"""独立小工具「跨表查找」（EXE 入口）。"""

import json
import os

import pytest
from PySide6.QtCore import QMimeData, QUrl
from PySide6.QtWidgets import QApplication

from mkr.excel_bridge import ExcelComBridge
from mkr.search_exe import SearchWindow, _excel_path, _selftest


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


def test_form_maps_fields_to_the_search_template(app):
    win = SearchWindow(connect_excel=False)
    win.ed_keyword.setText(" 2023001 ")
    win.rb_exact.setChecked(True)
    win.ed_column.setText("A")
    win.ed_skip.setText("说明,汇总")
    win.ed_header.setText("3")
    win.ed_copy.setText("2")
    win.ed_target.setText("对账结果")
    assert win.values() == {
        "keyword": "2023001",
        "match": "exact",
        "column": "A",
        "skip": "说明,汇总",
        "header_rows": "3",
        "copy_rows": "2",
        "target": "对账结果",
    }
    win.close()


def test_empty_keyword_is_refused_before_excel_is_touched(app):
    win = SearchWindow(connect_excel=False)
    win.ed_keyword.setText("   ")
    win._run()
    assert "要查找的内容" in win.note.text()
    assert not win.btn_undo.isVisible()
    win.close()


def test_selftest_confirms_the_packed_bundle(app, tmp_path):
    report_path = tmp_path / "selftest.json"
    _selftest(str(report_path))
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["ok"] is True
    assert report["module"] == "Clara_SearchRows"
    assert report["window"][0] > 0
    assert report["code_lines"] > 100


class _FakeBook:
    Name = "明细.xlsm"

    def Activate(self) -> None:  # noqa: N802 (COM naming)
        pass


class _FakeWindow:
    def Activate(self) -> None:  # noqa: N802
        pass


class _RecordingApp:
    """Just enough of Excel.Application to watch its window properties."""

    def __init__(self, state: int) -> None:
        self._state = state
        self.state_writes: list[int] = []
        self.width_writes: list[int] = []
        self.Visible = True
        self.Width = 1200
        self.Height = 800
        self.Top = 40
        self.Left = 60
        self.ActiveWorkbook = _FakeBook()
        self.ActiveWindow = _FakeWindow()

    @property
    def WindowState(self) -> int:  # noqa: N802
        return self._state

    @WindowState.setter
    def WindowState(self, value: int) -> None:  # noqa: N802
        self.state_writes.append(value)
        self._state = value

    @property
    def Width(self) -> int:  # noqa: N802
        return self._width

    @Width.setter
    def Width(self, value: int) -> None:  # noqa: N802
        self.width_writes.append(value)
        self._width = value


def test_preview_keeps_a_maximised_excel_window_maximised():
    bridge = ExcelComBridge()
    bridge._excel = _RecordingApp(-4132)
    result = bridge.present_active_workbook()
    assert result["ok"] is True
    assert -4143 not in bridge._excel.state_writes
    assert bridge._excel.WindowState == -4132


def test_preview_puts_a_normal_window_back_to_its_size():
    bridge = ExcelComBridge()
    app = _RecordingApp(-4143)
    bridge._excel = app
    assert bridge.present_active_workbook()["ok"] is True
    assert app.Width == 1200
    assert app.Height == 800
    assert app.Top == 40
    assert app.Left == 60


def test_book_box_accepts_a_dropped_excel_file(app):
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(r"C:\tmp\明细.xlsm")])
    assert os.path.normpath(_excel_path(mime)) == r"C:\tmp\明细.xlsm"

    note = QMimeData()
    note.setUrls([QUrl.fromLocalFile(r"C:\tmp\说明.txt")])
    assert _excel_path(note) == ""


def test_missing_book_path_is_reported_before_excel_is_used(app):
    win = SearchWindow(connect_excel=False)
    win.ed_keyword.setText("2023001")
    win.ed_book.setText("C:\\nowhere\\明细.xlsx")
    win._run()
    assert "找不到这个文件" in win.note.text()
    win.close()
