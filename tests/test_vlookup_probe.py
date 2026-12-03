"""v1.6.2 regression: proactive VLOOKUP probe must produce a clickable fix.

Covers the chain that silently broke twice before:
  1. bridge.read_range_values() must not assume a dict return value —
     `_with_protection` hands back the raw list on success.
  2. VLOOKUP.suggest() must turn "value missing from first column" into a
     real fix (range starts at the column that actually holds the key),
     preferring the candidate that sits in the original table's sheet.
"""
from __future__ import annotations

from mkr.excel_bridge import ExcelComBridge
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
