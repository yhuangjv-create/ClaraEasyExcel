"""P0 guided formulas, frequency ordering, and reliable pre-write repairs."""
from __future__ import annotations

import pytest

from mkr.formulas import probe
from mkr.formulas.base import FormulaBase, all_formula_names, get_formula
from mkr.formulas.core import Average, Clean, If, Round, Sum, Text, Trim, Value
from mkr.intent import detect


class NumericTextBridge:
    def __init__(self, values=None, cell_value=None):
        self.values = [10, "20", " 30 ", None, "40"] if values is None else values
        self.cell_value = cell_value

    def read_range_values(self, address):
        return self.values

    def read_cell_value(self, address):
        return self.cell_value


def test_frequency_order_is_not_import_order():
    names = all_formula_names()
    assert names[:10] == [
        "SUM", "AVERAGE", "COUNT", "IF", "VLOOKUP", "XLOOKUP", "MULTILOOKUP", "SUMIF",
        "COUNTIF", "COUNTUNIQUE",
    ]
    assert names.index("TEXT") < names.index("ROUND") < names.index("IFERROR")


@pytest.mark.parametrize(
    "name",
    [
        "SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "SUMPRODUCT",
        "IF", "AND", "OR", "NOT", "ROUND", "ROUNDUP", "ROUNDDOWN", "TEXT",
        "TRIM", "CLEAN", "LEN", "UPPER", "LOWER", "PROPER", "VALUE", "DATE",
        "YEAR", "MONTH", "DAY",
    ],
)
def test_new_guided_formulas_build_from_wizard_defaults(name):
    formula = get_formula(name)
    assert formula is not None
    values = {step.key: step.default for step in formula.args()}
    body = formula.build(**values)
    assert body.upper().startswith(f"{name}(")
    assert body.endswith(")")


def test_sum_supports_multiple_ranges_and_anchors_each_reference():
    assert Sum().build(range="A2:A10, C2:C10, 5") == "SUM($A$2:$A$10, $C$2:$C$10, 5)"


@pytest.mark.parametrize(
    ("function_name", "expected"),
    [
        ("SUM", "SUMPRODUCT(--$A$2:$A$6)"),
        ("AVERAGE", 'SUMPRODUCT(--$A$2:$A$6) / SUMPRODUCT(--($A$2:$A$6<>""))'),
        ("COUNT", 'SUMPRODUCT(--($A$2:$A$6<>""))'),
        ("MAX", 'AGGREGATE(14, 6, $A$2:$A$6/($A$2:$A$6<>""), 1)'),
        ("MIN", 'AGGREGATE(15, 6, $A$2:$A$6/($A$2:$A$6<>""), 1)'),
    ],
)
def test_aggregate_repairs_only_confirmed_numeric_text(function_name, expected):
    formula = get_formula(function_name)
    body = formula.build(range="A2:A6")
    tips = formula.suggest(body, bridge=NumericTextBridge(), range="A2:A6")
    card = next(tip for tip in tips if "数字文本" in tip.zh_title)
    assert card.zh_fix == expected
    assert "IFERROR" not in card.zh_fix
    assert "CHAR(160)" not in card.zh_fix


@pytest.mark.parametrize("function_name", ["SUM", "AVERAGE", "COUNT", "MAX", "MIN"])
def test_aggregate_nbsp_is_detected_without_unverified_fix(function_name):
    formula = get_formula(function_name)
    bridge = NumericTextBridge(values=[10, "\u00a020\u00a0", None])
    tips = formula.suggest(formula.build(range="A2:A3"), bridge=bridge, range="A2:A3")
    card = next(tip for tip in tips if "NBSP" in tip.zh_title)
    assert card.zh_fix is None
    assert card.en_fix is None


@pytest.mark.parametrize("function_name", ["SUM", "AVERAGE", "COUNT", "MAX", "MIN"])
def test_aggregate_does_not_guess_when_range_contains_nonnumeric_text(function_name):
    formula = get_formula(function_name)
    bridge = NumericTextBridge(values=[10, "20", "not a number"])
    tips = formula.suggest(formula.build(range="A2:A3"), bridge=bridge, range="A2:A3")
    assert not any("数字文本" in tip.zh_title for tip in tips)


def test_counta_does_not_offer_irrelevant_numeric_conversion():
    tips = get_formula("COUNTA").suggest("COUNTA(A2:A6)", bridge=NumericTextBridge(), range="A2:A6")
    assert not any("数字文本" in tip.zh_title for tip in tips)


def test_average_warns_before_division_by_zero_but_does_not_invent_zero_rule():
    tips = Average().suggest(
        "AVERAGE(A2:A3)", bridge=NumericTextBridge(values=["N/A", None]), range="A2:A3"
    )
    card = next(tip for tip in tips if tip.zh_title == "当前区域没有可平均的数值")
    assert card.zh_fix is None


def test_if_quotes_both_results_without_changing_condition():
    tips = If().suggest("IF(A2>=60,PASS,FAIL)")
    fix = next(tip.zh_fix for tip in tips if tip.zh_title.startswith("IF 返回"))
    assert fix == 'IF(A2>=60, "PASS", "FAIL")'
    assert If().diagnose("IF(A2>=60,PASS,FAIL)", "#NAME?")[0].zh_fix == fix


def test_text_quotes_only_format_code():
    tips = Text().suggest("TEXT(A2,yyyy-mm-dd)")
    fix = next(tip.zh_fix for tip in tips if tip.zh_title.startswith("TEXT 格式"))
    assert fix == 'TEXT(A2, "yyyy-mm-dd")'


def test_round_unquotes_literals_and_converts_confirmed_numeric_text_cell():
    literal = Round().suggest('ROUND("12.345", "2")')
    assert next(tip.zh_fix for tip in literal if tip.zh_fix) == "ROUND(12.345, 2)"

    live = Round().suggest("ROUND(A2,2)", bridge=NumericTextBridge(cell_value="\u00a012.5\u00a0"))
    fix = next(tip.zh_fix for tip in live if tip.zh_fix)
    assert fix == 'ROUND(VALUE(TRIM(SUBSTITUTE(A2, UNICHAR(160), " "))), 2)'


def test_trim_nbsp_fix_requires_live_confirmation():
    body = "TRIM(A2)"
    without_probe = Trim().suggest(body)
    with_probe = Trim().suggest(body, bridge=NumericTextBridge(cell_value=" A\u00a0B "))
    assert not any("NBSP" in tip.zh_title for tip in without_probe)
    card = next(tip for tip in with_probe if "NBSP" in tip.zh_title)
    assert card.zh_fix == 'TRIM(SUBSTITUTE(A2, UNICHAR(160), " "))'


def test_clean_nbsp_fix_requires_live_confirmation():
    without_probe = Clean().suggest("CLEAN(A2)")
    with_probe = Clean().suggest("CLEAN(A2)", bridge=NumericTextBridge(cell_value="A\u00a0B"))

    assert not any("NBSP" in tip.zh_title for tip in without_probe)
    card = next(tip for tip in with_probe if "NBSP" in tip.zh_title)
    assert card.zh_fix == 'CLEAN(SUBSTITUTE(A2, UNICHAR(160), ""))'


def test_value_cleans_nbsp_only_when_live_text_becomes_numeric():
    valid = Value().suggest(
        "VALUE(A2)", bridge=NumericTextBridge(cell_value="\u00a012.5\u00a0")
    )
    invalid = Value().suggest(
        "VALUE(A2)", bridge=NumericTextBridge(cell_value="\u00a0not-a-number\u00a0")
    )
    without_probe = Value().suggest("VALUE(A2)")

    card = next(tip for tip in valid if tip.zh_title.startswith("VALUE 的数字文本"))
    assert card.zh_fix == 'VALUE(TRIM(SUBSTITUTE(A2, UNICHAR(160), " ")))'
    assert not any("NBSP" in tip.zh_title for tip in invalid)
    assert not any("NBSP" in tip.zh_title for tip in without_probe)


def test_missing_function_parentheses_has_conservative_one_click_fix():
    assert probe.missing_function_parentheses_fix('IF(AND(A2>0,B2>0),"yes","no"') == (
        'IF(AND(A2>0,B2>0),"yes","no")'
    )
    assert probe.missing_function_parentheses_fix('IF(A2>0,"yes",IF(B2>0,"yes","no"') == (
        'IF(A2>0,"yes",IF(B2>0,"yes","no"))'
    )
    assert probe.missing_function_parentheses_fix('IF(A2>0,"unclosed)') is None
    assert probe.missing_function_parentheses_fix("SUM((A2:A3") is None
    assert probe.missing_function_parentheses_fix("SUM(A2:A3))") is None


def test_common_error_explanations_cover_standard_excel_errors():
    base = FormulaBase()
    for error in ["#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "#SPILL!", "#CALC!"]:
        card = base.diagnose("SUM(A1)", error)[0]
        assert card.zh_title and card.en_title and card.zh_detail and card.en_detail
        assert card.zh_fix is None


def test_grouped_aliases_are_case_insensitive():
    assert get_formula("right") is get_formula("LEFT")
    assert get_formula("today") is get_formula("NOW_TODAY")
    assert get_formula("match") is get_formula("INDEX_MATCH")


@pytest.mark.parametrize(("query", "expected"), [("sum", "SUM"), ("countif", "COUNTIF"), ("round", "ROUND")])
def test_exact_intent_outranks_substring_matches(query, expected):
    assert detect(query)[0].formula == expected
