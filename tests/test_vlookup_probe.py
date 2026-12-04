"""v1.6.2 regression: proactive VLOOKUP probe must produce a clickable fix.

Covers the chain that silently broke twice before:
  1. bridge.read_range_values() must not assume a dict return value —
     `_with_protection` hands back the raw list on success.
  2. VLOOKUP.suggest() must turn "value missing from first column" into a
     real fix (range starts at the column that actually holds the key),
     preferring the candidate that sits in the original table's sheet.
"""
from __future__ import annotations

import pytest

from mkr.excel_bridge import ExcelComBridge
from mkr.formulas import probe
from mkr.formulas.vlookup import VLookup


class _FakeRange:
    def __init__(self, values):
        self.Value = values


class _FakeExcel:
    def Range(self, address):
        # cross-file qualified address must resolve through Application.Range
        return _FakeRange((("李璇",), ("刘国超",)))


class _ListBridge:
    """Mimics a bridge whose reads work and whose value lives in column B."""

    def __init__(self) -> None:
        self._data = {"20260929548200"}
        self.calls: list[tuple] = []

    def read_cell_value(self, address: str):
        return "20260929548200"

    def read_range_values(self, address: str):
        return ["李璇", "刘国超"]  # no match → missing

    def find_lookup_candidates(self, lookup_val, **kwargs):
        self.calls.append(("find", kwargs))
        return [
            {"workbook": "国开行转账明细.xlsx", "path": "", "sheet": "Sheet1",
             "col_letter": "B", "col_index": 2},
            {"workbook": "国开行转账明细 - 副本.xlsx", "path": "", "sheet": "Sheet2",
             "col_letter": "B", "col_index": 2},
        ]


def test_read_range_values_accepts_raw_list(monkeypatch):
    """_with_protection returns fn()'s raw value — no dict contract."""
    bridge = ExcelComBridge()
    monkeypatch.setattr(bridge, "_with_protection", lambda fn: fn())
    monkeypatch.setattr(bridge, "_resolve_range", lambda addr: _FakeExcel().Range(addr))

    values = bridge.read_range_values("Sheet2!$C$1:$C$3000")

    assert values == ["李璇", "刘国超"]


def test_read_range_values_returns_none_on_error(monkeypatch):
    bridge = ExcelComBridge()
    monkeypatch.setattr(
        bridge, "_with_protection", lambda fn: {"ok": False, "error": "boom"}
    )
    assert bridge.read_range_values("Sheet2!$C$1:$C$3000") is None


def test_suggest_emits_apply_fix_for_missing_value():
    vl = VLookup()
    body = (
        "VLOOKUP(Sheet2!B2, "
        "'[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I, 3, FALSE)"
    )
    args = {
        "lookup": "Sheet2!B2",
        "table": "'[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I",
        "col_index": "3",
        "match_mode": "FALSE",
    }

    tips = vl.suggest(body, bridge=_ListBridge(), **args)

    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert fixes, "missing value must produce at least one clickable fix"

    range_fix = [f for f in fixes if "$B:$I" in f]
    assert range_fix, fixes
    # original intended output column was C+2 = E → 4th column after shifting to B
    assert range_fix[0] == (
        "VLOOKUP(Sheet2!B2, "
        "'[国开行转账明细 - 副本.xlsx]Sheet2'!$B:$I, 4, FALSE)"
    )


def test_candidate_prefers_original_sheet():
    """Same workbook+sheet candidate wins even if another workbook matches."""
    vl = VLookup()
    bridge = _ListBridge()
    body = (
        "VLOOKUP(Sheet2!B2, "
        "'[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I, 3, FALSE)"
    )
    args = {
        "lookup": "Sheet2!B2",
        "table": "'[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I",
        "col_index": "3",
        "match_mode": "FALSE",
    }

    tips = vl.suggest(body, bridge=bridge, **args)
    fix = next(t.zh_fix for t in tips if t.zh_fix and "$B:$I" in t.zh_fix)

    # prefix must stay on the 副本 file, not jump to the host workbook
    assert fix.startswith(
        "VLOOKUP(Sheet2!B2, '[国开行转账明细 - 副本.xlsx]Sheet2'!$B:$I"
    )


class _ShapeBridge:
    def __init__(self, lookup_value, column_values) -> None:
        self.lookup_value = lookup_value
        self.column_values = column_values

    def read_cell_value(self, address: str):
        return self.lookup_value

    def read_range_values(self, address: str):
        return self.column_values

    def find_lookup_candidates(self, lookup_val, **kwargs):
        return []


@pytest.mark.parametrize("match_mode", ["", "empty_arg"])
def test_vlookup_missing_fourth_argument_gets_exact_match_fix(match_mode):
    body = "VLOOKUP(A2, $A:$C, 2, )" if match_mode == "empty_arg" else "VLOOKUP(A2, $A:$C, 2)"
    tips = VLookup().suggest(
        body,
        lookup="A2",
        table="$A:$C",
        col_index="2",
        match_mode="",
    )

    assert "VLOOKUP(A2, $A:$C, 2, FALSE)" in [t.zh_fix for t in tips]


def test_vlookup_ambiguous_column_number_does_not_change_target_column():
    tips = VLookup().suggest(
        "VLOOKUP(A2, $C:$I, 3, FALSE)",
        lookup="A2",
        table="$C:$I",
        col_index="3",
        match_mode="FALSE",
    )

    card = next(t for t in tips if t.zh_title.startswith("请确认返回列"))
    assert card.zh_fix is None
    assert "两种解释都成立" in card.zh_detail


def test_vlookup_out_of_range_worksheet_column_has_unique_fix():
    tips = VLookup().suggest(
        "VLOOKUP(A2, $C:$E, 5, FALSE)",
        lookup="A2",
        table="$C:$E",
        col_index="5",
        match_mode="FALSE",
    )

    card = next(t for t in tips if t.zh_title.startswith("返回列索引越界 — 按"))
    assert card.zh_fix == "VLOOKUP(A2, $C:$E, 3, FALSE)"


def test_vlookup_unknown_out_of_range_column_is_not_guessed():
    tips = VLookup().suggest(
        "VLOOKUP(A2, $A:$C, 7, FALSE)",
        lookup="A2",
        table="$A:$C",
        col_index="7",
        match_mode="FALSE",
    )

    card = next(t for t in tips if t.zh_title.startswith("返回列索引超出"))
    assert card.zh_fix is None


@pytest.mark.parametrize(
    ("lookup_value", "column_values", "expected"),
    [
        (1001, ["1001"], 'VLOOKUP(A2&"", $B:$D, 2, FALSE)'),
        ("1001", [1001], "VLOOKUP(VALUE(A2), $B:$D, 2, FALSE)"),
        (" 1001 ", ["1001"], "VLOOKUP(TRIM(A2), $B:$D, 2, FALSE)"),
    ],
)
def test_vlookup_value_shape_fixes(lookup_value, column_values, expected):
    tips = VLookup().suggest(
        "VLOOKUP(A2, $B:$D, 2, FALSE)",
        bridge=_ShapeBridge(lookup_value, column_values),
        lookup="A2",
        table="$B:$D",
        col_index="2",
        match_mode="FALSE",
    )

    assert expected in [t.zh_fix for t in tips]


def test_abs_range_fix_handles_partial_locks_without_touching_string_literals():
    fixed, refs = probe.abs_range_fix('IF(A1="B2:B9", SUM($B2:B$9), 0)')

    assert fixed == 'IF(A1="B2:B9", SUM($B$2:$B$9), 0)'
    assert refs == ["$B2:B$9"]


def test_resolve_value_distinguishes_ampersand_literal_and_wildcard_ref():
    bridge = _ShapeBridge("123", [])

    assert probe.resolve_value(bridge, '"A&B"') == "A&B"
    assert probe.resolve_value(bridge, '"*"&Sheet2!B2&"*"') == "123"
