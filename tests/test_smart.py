"""v2.0.0 smart command: a plain-language ask lands in the selected cell.

The contract worth pinning:
  * a sentence that names a column is executed, a bare keyword is not;
  * the range is the column's real extent, with a text header skipped;
  * the formula never references the cell it is written into.
"""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication

from mkr import smart
from mkr.gui import SidecarWindow


class FakeBridge:
    """Just enough COM surface for the smart engine + the sidecar window."""

    def __init__(self, address="C5", columns=None, rows=None, connected=True):
        self.address = address
        self.columns = columns or {}
        self.rows = rows or {}
        self.connected = connected
        self.written = []

    # --- sidecar window surface ---
    def is_connected(self):
        return self.connected

    def refresh_binding(self):
        return self.connected

    def workbook_name(self):
        return "Book1.xlsx" if self.connected else ""

    # --- smart engine surface ---
    def read_selection(self, mode="cell"):
        return {
            "workbook": "Book1.xlsx",
            "path": "",
            "sheet": "Sheet1",
            "address": self.address,
            "ref": f"Sheet1!{self.address}",
        }

    def column_snapshot(self, column, max_rows=20000):
        data = self.columns.get(column)
        if data is None:
            return {"ok": True, "data": {"last_row": 0, "values": [], "truncated": False}}
        return {"ok": True, "data": data}

    def row_snapshot(self, row, max_cols=512):
        data = self.rows.get(row)
        if data is None:
            return {"ok": True, "data": {"last_col": 0, "values": [], "truncated": False}}
        return {"ok": True, "data": data}

    def set_formula(self, address, formula, **_kwargs):
        self.written.append((address, formula))
        return {"ok": True, "data": address}


def _column(values):
    return {"last_row": len(values), "values": list(values), "truncated": False}


def _row(values):
    return {"last_col": len(values), "values": list(values), "truncated": False}


# ---------- sentence parsing ----------


def test_parse_plain_chinese_ask():
    ask = smart.parse("给A列求和")
    assert ask is not None
    assert ask.function == "SUM"
    assert ask.column == "A"


def test_parse_bare_keyword_is_not_a_command():
    """Without a named column nothing may be written — the cards answer instead."""
    assert smart.parse("求和") is None
    assert smart.parse("拆分工作表") is None
    assert smart.parse("") is None


def test_parse_criteria_becomes_countif():
    ask = smart.parse("A列大于100的个数")
    assert ask is not None
    assert ask.function == "COUNTIF"
    assert ask.criteria == '">100"'


def test_parse_text_criteria():
    ask = smart.parse("B列等于已完成的求和")
    assert ask is not None
    assert ask.function == "SUMIF"
    assert ask.criteria == '"=已完成"'


def test_parse_relative_column():
    ask = smart.parse("本列平均值")
    assert ask is not None
    assert ask.relative is True
    assert ask.column == ""


def test_parse_column_index_and_english():
    assert smart.parse("第2列最大值").column == "B"
    assert smart.parse("sum column C").column == "C"


def test_parse_explicit_range():
    ask = smart.parse("A2:A100求和")
    assert ask.column == "A"
    assert (ask.start_row, ask.end_row) == (2, 100)


# ---------- range resolution against the live sheet ----------


def test_plan_uses_real_extent_and_skips_header():
    bridge = FakeBridge(columns={"A": _column(["金额", 10, 20, 30])})
    plan = smart.plan(bridge, "给A列求和")
    assert plan is not None
    assert plan.formula == "SUM($A$2:$A$4)"
    assert plan.address == "C5"


def test_plan_never_references_its_own_cell():
    """Cursor inside column A → only the block above it is summed."""
    bridge = FakeBridge(address="A5", columns={"A": _column(["金额", 10, 20, 30, 40])})
    plan = smart.plan(bridge, "A列求和")
    assert plan is not None
    assert plan.formula == "SUM($A$2:$A$4)"


def test_plan_relative_uses_block_above_cursor():
    bridge = FakeBridge(address="A10", columns={"A": _column([1, 2, 3, 4, 5])})
    plan = smart.plan(bridge, "本列求和")
    assert plan is not None
    assert plan.formula == "SUM($A$1:$A$5)"


def test_plan_empty_column_falls_back_to_whole_column():
    bridge = FakeBridge(columns={})
    plan = smart.plan(bridge, "给D列求和")
    assert plan is not None
    assert plan.formula == "SUM($D:$D)"


def test_plan_refuses_whole_column_reference_to_itself():
    """Empty column + cursor inside it → no write at all (would be circular)."""
    bridge = FakeBridge(address="F2", columns={})
    assert smart.plan(bridge, "本列求和") is None
    assert smart.plan(bridge, "给F列求和") is None


def test_plan_unique_count_formula():
    bridge = FakeBridge(columns={"B": _column(["城市", "北京", "上海", "北京"])})
    plan = smart.plan(bridge, "B列有多少个不重复的值")
    assert plan is not None
    assert plan.formula == 'SUMPRODUCT(($B$2:$B$4<>"")/COUNTIF($B$2:$B$4,$B$2:$B$4&""))'


# ---------- row axis ----------


def test_parse_row_ask():
    ask = smart.parse("求第8行最大值")
    assert ask is not None
    assert ask.function == "MAX"
    assert ask.row == 8
    assert ask.column == ""


def test_plan_row_uses_real_extent():
    """第8行: the strip starts at column B and ends at the last value."""
    bridge = FakeBridge(rows={8: _row([None, "一月", 12, 34, 56])})
    plan = smart.plan(bridge, "求第8行最大值")
    assert plan is not None
    assert plan.formula == "MAX($B$8:$E$8)"


def test_plan_row_never_references_its_own_cell():
    bridge = FakeBridge(address="D8", rows={8: _row([None, "一月", 12, 34, 56])})
    plan = smart.plan(bridge, "第8行求和")
    assert plan is not None
    assert plan.formula == "SUM($B$8:$C$8)"


def test_plan_row_relative_uses_block_to_the_left():
    bridge = FakeBridge(address="H8", rows={8: _row([10, 20, 30, None])})
    plan = smart.plan(bridge, "本行求和")
    assert plan is not None
    assert plan.formula == "SUM($A$8:$C$8)"


def test_plan_row_criteria():
    bridge = FakeBridge(rows={8: _row([None, 12, 340, 56])})
    plan = smart.plan(bridge, "求第8行大于100的个数")
    assert plan is not None
    assert plan.formula == 'COUNTIF($B$8:$D$8,">100")'


def test_plan_empty_row_falls_back_to_whole_row():
    bridge = FakeBridge(rows={})
    plan = smart.plan(bridge, "求第9行求和")
    assert plan is not None
    assert plan.formula == "SUM($9:$9)"


def test_plan_refuses_whole_row_reference_to_itself():
    bridge = FakeBridge(address="C8", rows={})
    assert smart.plan(bridge, "求第8行求和") is None


def test_plan_explicit_row_range():
    bridge = FakeBridge(rows={8: _row([None, 1, 2, 3, 4, 5, 6])})
    plan = smart.plan(bridge, "A8:C8求和")
    assert plan is not None
    assert plan.formula == "SUM($A$8:$C$8)"


# ---------- execution ----------


def test_execute_writes_into_the_selected_cell():
    bridge = FakeBridge(columns={"A": _column(["金额", 10, 20])})
    outcome = smart.execute(bridge, "给A列求和")
    assert outcome is not None and outcome["ok"]
    assert bridge.written == [("C5", "SUM($A$2:$A$3)")]


def test_execute_ignores_non_commands():
    bridge = FakeBridge(columns={"A": _column([1, 2])})
    assert smart.execute(bridge, "合并工作簿") is None
    assert bridge.written == []


# ---------- GUI wiring ----------


@pytest.fixture(scope="module")
def app():
    instance = QApplication.instance()
    return instance or QApplication([])


def test_search_enter_writes_and_reports(app):
    bridge = FakeBridge(columns={"A": _column(["金额", 10, 20, 30])})
    win = SidecarWindow(bridge)
    win.home.search.setText("给A列求和")
    win.home._on_search()
    assert bridge.written == [("C5", "SUM($A$2:$A$4)")]
    assert "SUM($A$2:$A$4)" in win.status.text()
    win.close()


def test_search_enter_stays_a_search_without_a_column(app):
    bridge = FakeBridge(columns={"A": _column([1, 2])})
    win = SidecarWindow(bridge)
    win.home.search.setText("求和")
    win.home._on_search()
    assert bridge.written == []
    win.close()


def test_search_enter_handles_a_row_ask(app):
    bridge = FakeBridge(rows={8: _row([None, "一月", 12, 34, 56])})
    win = SidecarWindow(bridge)
    win.home.search.setText("求第8行最大值")
    win.home._on_search()
    assert bridge.written == [("C5", "MAX($B$8:$E$8)")]
    assert "MAX($B$8:$E$8)" in win.status.text()
    win.close()
