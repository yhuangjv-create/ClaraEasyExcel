"""v1.7.0: every formula family offers a one-click, data-aware fix."""
from __future__ import annotations

import pytest

from mkr.formulas import probe
from mkr.formulas.concatenate import Concatenate
from mkr.formulas.countif import CountIf
from mkr.formulas.find import Find
from mkr.formulas.iferror import IfError
from mkr.formulas.ifs import Ifs
from mkr.formulas.index_match import IndexMatch
from mkr.formulas.left_right_mid import Left
from mkr.formulas.subtotal import Subtotal
from mkr.formulas.sumif import SumIf
from mkr.formulas.sumifs import SumIfs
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
class TextBridge:
    values = {"A2": "abc", "B2": "ABC"}

    def read_cell_value(self, address: str):
        return self.values.get(address)


def test_find_offers_search_only_after_live_case_mismatch_is_confirmed():
    without_data = Find().suggest('FIND("abc", B2)')
    with_data = Find().suggest('FIND("abc", B2)', bridge=TextBridge())

    assert not any((t.zh_fix or "").startswith("SEARCH(") for t in without_data)
    assert 'SEARCH("abc", B2)' in [t.zh_fix for t in with_data]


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


def test_countif_quotes_only_the_criterion_argument():
    tips = CountIf().suggest("COUNTIF(A:A,IF)", range="A:A", criteria="IF")

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("条件写法"))
    assert fix == 'COUNTIF(A:A, "IF")'


def test_sumifs_quotes_all_criteria_by_position_in_one_fix():
    tips = SumIfs().suggest(
        "SUMIFS(F2:F9,A2:A9,IF,B2:B9,>C2)",
        sum_range="F2:F9",
        criteria_range1="A2:A9",
        criteria1="IF",
        criteria_range2="B2:B9",
        criteria2=">C2",
    )

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("条件写法"))
    assert fix == 'SUMIFS(F2:F9, A2:A9, "IF", B2:B9, ">"&C2)'


def test_sumifs_checks_sum_range_height_too():
    tips = SumIfs().suggest(
        'SUMIFS(F2:F5,A2:A9,"x")',
        sum_range="F2:F5",
        criteria_range1="A2:A9",
        criteria1='"x"',
        criteria_range2="",
        criteria2="",
    )

    assert any(t.zh_title == "区域大小不一致，结果会错" for t in tips)


def test_xlookup_row_resize_changes_return_array_not_lookup_array():
    tips = XLookup().suggest(
        "XLOOKUP(A2,B2:B9,E3:E6,,0)",
        lookup="A2",
        lookup_col="B2:B9",
        return_col="E3:E6",
        not_found="",
        match_mode="0",
    )

    fix = next(t.zh_fix for t in tips if t.zh_title == "返回列与查找列行数不一致")
    assert fix == "XLOOKUP(A2, B2:B9, E2:E9, , 0)"


def test_xlookup_not_found_text_cannot_corrupt_function_name():
    tips = XLookup().suggest(
        "XLOOKUP(A2,B:B,C:C,LOOKUP,0)",
        lookup="A2",
        lookup_col="B:B",
        return_col="C:C",
        not_found="LOOKUP",
        match_mode="0",
    )

    fix = next(t.zh_fix for t in tips if t.zh_title == "未找到值是裸文本，需要加引号")
    assert fix == 'XLOOKUP(A2, B:B, C:C, "LOOKUP", 0)'


def test_index_match_empty_third_argument_gets_exact_zero():
    tips = IndexMatch().suggest("INDEX(F:F,MATCH(A2,D:D,))")

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("MATCH 缺少"))
    assert fix == "INDEX(F:F,MATCH(A2,D:D, 0))"


def test_ifs_quotes_repeated_and_default_results_in_one_fix():
    tips = Ifs().suggest(
        "IFS(A2>=90,PASS,A2>=60,PASS,TRUE,DONE)",
        val1="PASS",
        val2="PASS",
        default="DONE",
    )

    fix = next(t.zh_fix for t in tips if t.zh_title == "返回的文本需要加双引号")
    assert fix == 'IFS(A2>=90, "PASS", A2>=60, "PASS", TRUE, "DONE")'
    assert any("IFERROR(" in (t.zh_fix or "") for t in tips)


def test_ifs_missing_default_gets_true_catch_all():
    tips = Ifs().suggest(
        'IFS(A2>=90,"优秀",A2>=60,"及格")',
        val1='"优秀"',
        val2='"及格"',
        default="",
    )

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("所有条件"))
    assert fix == 'IFS(A2>=90,"优秀",A2>=60,"及格", TRUE, "其他")'


class ShapeBridge:
    def __init__(self, lookup_value, column_values):
        self.lookup_value = lookup_value
        self.column_values = column_values

    def read_cell_value(self, address):
        return self.lookup_value

    def read_range_values(self, address):
        return self.column_values

    def find_lookup_candidates(self, value, **kwargs):
        return []


@pytest.mark.parametrize(
    ("lookup_value", "column_values", "lookup_expr"),
    [
        (1001, ["1001"], 'A2&""'),
        ("1001", [1001], "VALUE(A2)"),
        (" 1001 ", ["1001"], "TRIM(A2)"),
    ],
)
def test_xlookup_and_index_match_share_value_shape_fixes(
    lookup_value, column_values, lookup_expr
):
    bridge = ShapeBridge(lookup_value, column_values)
    xlookup = XLookup().suggest(
        "XLOOKUP(A2,B:B,C:C,,0)",
        bridge=bridge,
        lookup="A2",
        lookup_col="B:B",
        return_col="C:C",
        not_found="",
        match_mode="0",
    )
    index_match = IndexMatch().suggest("INDEX(C:C,MATCH(A2,B:B,0))", bridge=bridge)

    assert f"XLOOKUP({lookup_expr}, B:B, C:C, , 0)" in [t.zh_fix for t in xlookup]
    assert f"INDEX(C:C, MATCH({lookup_expr}, B:B, 0))" in [
        t.zh_fix for t in index_match
    ]


def test_nested_shape_fix_does_not_change_index_return_range():
    tips = IndexMatch().suggest(
        "INDEX(A2:A9,MATCH(A2,B2:B9,0))",
        bridge=ShapeBridge(1001, ["1001"]),
    )

    fix = next(t.zh_fix for t in tips if t.zh_fix and 'A2&""' in t.zh_fix)
    assert fix == 'INDEX(A2:A9, MATCH(A2&"", B2:B9, 0))'


def test_fullwidth_syntax_fix_preserves_literal_punctuation():
    fixed, changes = probe.fullwidth_punctuation_fix('CONCAT（A2，“a，b”，C2）')

    assert fixed == 'CONCAT(A2,"a，b",C2)'
    assert changes
    assert probe.fullwidth_punctuation_fix('CONCAT(A2, "他说“你好”", C2)') is None


def test_iferror_quotes_bare_fallback_text():
    tips = IfError().suggest(
        "IFERROR(1/0,未找到)", inner="1/0", fallback="未找到"
    )

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("出错返回值"))
    assert fix == 'IFERROR(1/0, "未找到")'


def test_concat_scalar_compatibility_fix_and_range_guard():
    scalar = Concatenate().suggest('CONCAT(A2, "-", B2)')
    ranged = Concatenate().suggest("CONCAT(A2:A9)")

    fix = next(t.zh_fix for t in scalar if t.zh_title.startswith("兼容旧版"))
    assert fix == 'CONCATENATE(A2, "-", B2)'
    range_card = next(t for t in ranged if t.zh_title.startswith("包含区域"))
    assert range_card.zh_fix is None


def test_concat_quotes_only_symbol_only_separators():
    concat = Concatenate()
    tips = concat.suggest("CONCAT(A2, -, B2, |, C2)")
    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("拼接分隔符"))
    assert fix == 'CONCAT(A2, "-", B2, "|", C2)'

    alias = concat.suggest("CONCATENATE(A2, -, B2)")
    alias_fix = next(t.zh_fix for t in alias if t.zh_title.startswith("拼接分隔符"))
    assert alias_fix == 'CONCATENATE(A2, "-", B2)'


@pytest.mark.parametrize(
    "body",
    [
        "CONCAT(A2:A9)",
        "CONCAT(A2, Sales, B2)",
        "CONCAT(A2, B2&C2)",
        'CONCAT(A2, "-", B2)',
    ],
)
def test_concat_does_not_guess_names_ranges_expressions_or_quoted_text(body):
    tips = Concatenate().suggest(body)

    assert not any(t.zh_title.startswith("拼接分隔符") for t in tips)


# --------------------------------------------------------------------- P2
def test_xlookup_simple_exact_lookup_converts_to_index_match():
    tips = XLookup().suggest("XLOOKUP(A2,D:D,F:F)")

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("旧版 Excel"))
    assert fix == "INDEX(F:F, MATCH(A2, D:D, 0))"


def test_xlookup_compatibility_preserves_explicit_not_found_value():
    body = 'XLOOKUP(A2,D:D,F:F,"未找到",0)'
    tips = XLookup().suggest(body)

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("旧版 Excel"))
    assert fix == (
        'IF(ISNA(MATCH(A2, D:D, 0)), "未找到", '
        'INDEX(F:F, MATCH(A2, D:D, 0)))'
    )
    diagnosed = XLookup().diagnose(body, "#NAME?")
    assert diagnosed[0].zh_fix == fix


@pytest.mark.parametrize(
    "body",
    [
        "XLOOKUP(A2,D:D,F:F,,0)",
        "XLOOKUP(A2,D:D,F:F,\"\",1)",
        "XLOOKUP(A2,D:D,F:F,,0,2)",
        "XLOOKUP(A2,D:E,F:F)",
    ],
)
def test_xlookup_compatibility_skips_ambiguous_or_non_simple_lookups(body):
    tips = XLookup().suggest(body)

    assert not any(t.zh_title.startswith("旧版 Excel") for t in tips)


def test_ifs_nested_if_preserves_na_and_catch_all_semantics():
    without_default = Ifs().suggest(
        'IFS(A2>=90,"优",A2>=60,"及格")', default=""
    )
    with_default = Ifs().suggest(
        'IFS(A2>=90,"优",A2>=60,"及格",TRUE,"其他")', default='"其他"'
    )

    fix = next(t.zh_fix for t in without_default if t.zh_title.startswith("旧版 Excel"))
    assert fix == 'IF(A2>=90, "优", IF(A2>=60, "及格", NA()))'
    fallback_fix = next(
        t.zh_fix for t in with_default if t.zh_title.startswith("旧版 Excel")
    )
    assert fallback_fix == (
        'IF(A2>=90, "优", IF(A2>=60, "及格", IF(TRUE, "其他", NA())))'
    )
    assert Ifs().diagnose('IFS(A2>=90,"优")', "#NAME?")[0].zh_fix == (
        'IF(A2>=90, "优", NA())'
    )


def test_find_quotes_bare_text_and_repairs_start_by_argument_position():
    tips = Find().suggest("FIND(@,A2,0)")

    quote_fix = next(t.zh_fix for t in tips if t.zh_title.startswith("要找的裸文本"))
    start_fix = next(t.zh_fix for t in tips if t.zh_title.startswith("起始位置"))
    assert quote_fix == 'FIND("@", A2, 0)'
    assert start_fix == "FIND(@, A2, 1)"
    assert tips[-1].zh_title == "建议套一层 IFERROR 容错"


def test_mid_repairs_unspaced_or_quoted_start_and_quotes_bare_text():
    start_tips = Left().suggest("MID(A2,0,2)", fn="MID")
    quoted_start_tips = Left().suggest('MID(A2,"0",2)')
    text_tips = Left().suggest("LEFT(hello,3)")

    start_fix = next(t.zh_fix for t in start_tips if t.zh_title.startswith("MID 的起始"))
    quoted_start_fix = next(
        t.zh_fix for t in quoted_start_tips if t.zh_title.startswith("MID 的起始")
    )
    text_fix = next(t.zh_fix for t in text_tips if t.zh_title.startswith("要截取的裸文本"))
    assert start_fix == "MID(A2, 1, 2)"
    assert quoted_start_fix == "MID(A2, 1, 2)"
    assert text_fix == 'LEFT("hello", 3)'


def test_substring_numeric_text_normalizes_but_negative_length_is_not_guessed():
    numeric_tips = Left().suggest('LEFT("hello","3")')
    negative_tips = Left().suggest("MID(A2,1,-2)")

    numeric_fix = next(t.zh_fix for t in numeric_tips if t.zh_title.startswith("数字文本"))
    negative = next(t for t in negative_tips if t.zh_title.startswith("字符数 -2"))
    assert numeric_fix == 'LEFT("hello", 3)'
    assert negative.zh_fix is None


def test_subtotal_argument_replacement_and_invalid_code_guard():
    tips = Subtotal().suggest("SUBTOTAL(9 , A:A)")
    invalid = Subtotal().suggest("SUBTOTAL(12,A:A)")

    fix = next(t.zh_fix for t in tips if t.zh_title.startswith("改用 109"))
    invalid_card = next(t for t in invalid if t.zh_title == "函数代码 12 无效")
    assert fix == "SUBTOTAL(109, A:A)"
    assert invalid_card.zh_fix is None
