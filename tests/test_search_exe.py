"""独立小工具「跨表查找」（EXE 入口）。"""

import json

import pytest
from PySide6.QtWidgets import QApplication

from mkr.search_exe import SearchWindow, _selftest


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
