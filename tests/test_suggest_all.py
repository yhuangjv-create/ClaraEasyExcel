"""v1.7.0: every formula family offers a one-click, data-aware fix."""
from __future__ import annotations

import pytest

from mkr.formulas.find import Find
from mkr.formulas.index_match import IndexMatch
from mkr.formulas.left_right_mid import Left
from mkr.formulas.subtotal import Subtotal
from mkr.formulas.sumif import SumIf
from mkr.formulas.xlookup import XLookup

SHEET = "'[国开行转账明细 - 副本.xlsx]Sheet2'"

KEY = "20260929548200"


class FakeBridge:
    """Column C holds names; column B holds the key; everything else is empty."""

    def read_cell_value(self, address: str):
        return KEY

    def read_range_values(self, address: str):
        upper = address.upper()
        if "$C$1:" in upper:
            return ["张三", "李四"]
        if "$B$1:" in upper:
            return [KEY, "x"]
        return ["n/a"]

    def find_lookup_candidates(self, value, **kwargs):
        if str(value).strip() == KEY:
            return [
                {"workbook": "国开行转账明细 - 副本.xlsx", "path": "",
                 "sheet": "Sheet2", "col_letter": "B", "col_index": 2},
            ]
        if str(value).strip() == "张三三":
            return [
                {"workbook": "", "path": "", "sheet": "",
                 "col_letter": "E", "col_index": 5},
            ]
        return []


@pytest.fixture()
def bridge():
    return FakeBridge()


# --------------------------------------------------------------------- XLOOKUP
def test_xlookup_fix_moves_lookup_column(bridge):
    body = f"XLOOKUP(Sheet2!B2, {SHEET}!$C:$C, {SHEET}!$E:$E, , 0)"
    tips = XLookup().suggest(
        body,
        bridge=bridge,
        lookup="Sheet2!B2",
        lookup_col=f"{SHEET}!$C:$C",
        return_col=f"{SHEET}!$E:$E",
        not_found='""',
        match_mode="0",
    )

    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert any("$B:$B" in f and "$E:$E" in f for f in fixes), fixes


def test_xlookup_offers_not_found_fallback(bridge):
    body = f"XLOOKUP(Sheet2!B2, {SHEET}!$C:$C, {SHEET}!$E:$E, , 0)"
    tips = XLookup().suggest(
        body,
        bridge=bridge,
        lookup="Sheet2!B2",
        lookup_col=f"{SHEET}!$C:$C",
        return_col=f"{SHEET}!$E:$E",
        not_found='""',
        match_mode="0",
    )

    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert any("未找到" in f for f in fixes), fixes


# --------------------------------------------------------------------- INDEX+MATCH
def test_index_match_fix_moves_match_column(bridge):
    body = f"INDEX({SHEET}!$E:$E, MATCH(Sheet2!B2, {SHEET}!$C:$C, 0))"
    tips = IndexMatch().suggest(
        body,
        bridge=bridge,
        lookup="Sheet2!B2",
        lookup_col=f"{SHEET}!$C:$C",
        return_col=f"{SHEET}!$E:$E",
        match_type="0",
    )

    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert fixes and "$B:$B" in fixes[0], fixes


# --------------------------------------------------------------------- SUMIF
def test_sumif_points_range_at_the_column_with_the_text(bridge):
    body = "SUMIF($B:$B, \"张三三\", $C:$C)"
    tips = SumIf().suggest(
        body,
        bridge=bridge,
        range="B:B",
        criteria='"张三三"',
        sum_range="C:C",
    )

    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert any(f.startswith("SUMIF($E:$E,") for f in fixes), fixes
    assert any("*张三三*" in f for f in fixes), fixes


# --------------------------------------------------------------------- FIND
def test_find_offers_search_fix():
    tips = Find().suggest('FIND("@", A2)')
    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert 'SEARCH("@", A2)' in fixes


# --------------------------------------------------------------------- LEFT
def test_left_offers_iferror_wrapper():
    tips = Left().suggest("LEFT(A2, 3)")
    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert 'IFERROR(LEFT(A2, 3), "")' in fixes


# --------------------------------------------------------------------- SUBTOTAL
def test_subtotal_offers_hidden_rows_variant():
    tips = Subtotal().suggest("SUBTOTAL(9, $A:$A)", fn_num="9")
    fixes = [t.zh_fix for t in tips if t.zh_fix]
    assert "SUBTOTAL(109, $A:$A)" in fixes


# --------------------------------------------------------------------- base
def test_every_formula_gets_iferror_and_cross_file_note():
    tips = IndexMatch().suggest("INDEX(A:A, MATCH(A1, A:A, 0))")
    assert any("IFERROR(" in (t.zh_fix or "") for t in tips)
