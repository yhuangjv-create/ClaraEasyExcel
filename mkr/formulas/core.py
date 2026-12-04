"""High-frequency guided formulas with conservative, data-aware P0 repairs."""
from __future__ import annotations

import re

from mkr.formulas import probe
from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _not_empty,
    register,
)


def _joined_args(raw: str) -> str:
    """Anchor standalone references in a comma-separated argument list."""
    parts = probe.split_args(f"_CLAARG_({raw})")
    return ", ".join(probe.auto_abs(part) for part in parts)


def _numeric_text_aggregate_card(
    formula: str,
    bridge,
    range_ref: str,
    function_name: str,
) -> list[Suggestion]:
    """Convert confirmed numeric text without hiding unrelated bad data."""
    if bridge is None or function_name not in {"SUM", "AVERAGE", "COUNT", "MAX", "MIN"}:
        return []
    parts = probe.split_args(formula)
    if len(parts) != 1:
        return []
    range_ref = parts[0]
    scan = probe.bounded_single_col_scan(range_ref)
    if scan is None:
        return []
    values = probe.read_column(bridge, scan)
    if values is None:
        return []
    numeric_texts = 0
    has_nbsp = False
    for value in values:
        if value is None or isinstance(value, bool):
            continue
        if isinstance(value, (int, float)):
            continue
        if not isinstance(value, str):
            return []
        has_nbsp = has_nbsp or "\u00a0" in value
        cleaned = value.replace("\u00a0", " ").strip()
        if not cleaned:
            continue
        try:
            float(cleaned)
        except ValueError:
            return []
        numeric_texts += 1
    if not numeric_texts:
        return []
    if has_nbsp:
        return [
            Suggestion(
                zh_title=f"区域含 NBSP，暂不提供 {function_name} 自动修复",
                en_title=f"NBSP found — no automatic {function_name} repair offered",
                zh_detail=(
                    "已读取真实区域并确认存在不换行空格 CHAR(160)。当前 Excel 对含 NBSP 的区域"
                    "批量转换结果不可靠，因此不生成可能算错的一键修复；请先统一清理源数据。"
                ),
                en_detail=(
                    "The live range contains non-breaking spaces (CHAR(160)). Bulk conversion is not "
                    "reliable in the current Excel, so no potentially incorrect repair is generated; "
                    "clean the source data first."
                ),
            )
        ]

    nonblank = f'({range_ref}<>"")'
    if function_name == "SUM":
        fix = f"SUMPRODUCT(--{range_ref})"
    elif function_name == "AVERAGE":
        fix = f"SUMPRODUCT(--{range_ref}) / SUMPRODUCT(--{nonblank})"
    elif function_name == "COUNT":
        fix = f"SUMPRODUCT(--{nonblank})"
    elif function_name == "MAX":
        fix = f"AGGREGATE(14, 6, {range_ref}/{nonblank}, 1)"
    else:
        fix = f"AGGREGATE(15, 6, {range_ref}/{nonblank}, 1)"
    return [
        Suggestion(
            zh_title=f"区域里有 {numeric_texts} 个数字文本，{function_name} 会漏算",
            en_title=f"{numeric_texts} numeric-text cells found — {function_name} can ignore them",
            zh_detail=(
                "已直接读取该区域，并确认其中的非空内容都是数字或可转换的数字文本。"
                "Excel 聚合函数可能忽略文本形式的数字；修复会同时计算真实数字和数字文本，空白仍忽略。"
            ),
            en_detail=(
                "The live range contains only numbers, convertible numeric text, and blanks. "
                "The repair includes both numeric storage types while continuing to ignore blanks."
            ),
            zh_fix=fix,
            en_fix=fix,
            zh_plan=(
                f"使用已验证的 SUMPRODUCT 或 AGGREGATE 对 {range_ref} 执行 {function_name}；"
                "不修改源单元格，也不把空白算作 0。"
            ),
            en_plan=(
                f"Use a verified SUMPRODUCT or AGGREGATE expression for {function_name} over {range_ref}; "
                "source cells stay unchanged and blanks are not treated as zero."
            ),
        )
    ]


class RangeAggregate(FormulaBase):
    """Shared wizard for aggregates accepting one or more ranges/values."""

    zh_tips = ["数字文本可能被忽略；写入前会读取真实区域并只在确认可转换时提供修复。"]
    en_tips = ["Numeric text may be ignored; conversion is offered only after inspecting the live range."]

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="range",
                zh_label="② 区域或数值列表",
                en_label="② Range or value list",
                zh_hint="可填 A2:A10；多个区域/数值用英文逗号分隔",
                en_hint="Example: A2:A10; separate multiple ranges or values with ASCII commas",
                default="A2:A10",
                kind="range",
                validator=_not_empty,
            )
        ]

    def build(self, **kwargs) -> str:
        return f"{self.name}({_joined_args(kwargs['range'].strip())})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        range_ref = str(kwargs.get("range", "")).strip()
        cards = _numeric_text_aggregate_card(formula, bridge, range_ref, self.name)
        if self.name == "AVERAGE" and bridge is not None and not cards:
            scan = probe.bounded_single_col_scan(range_ref)
            values = probe.read_column(bridge, scan) if scan else None
            if values is not None and not any(
                isinstance(value, (int, float)) and not isinstance(value, bool)
                for value in values
            ):
                cards.append(
                    Suggestion(
                        zh_title="当前区域没有可平均的数值",
                        en_title="The current range has no numeric values to average",
                        zh_detail=(
                            "AVERAGE 对没有数值的区域会返回 #DIV/0!。请重新选择数值区域；"
                            "如果应把某些文字或空白当作 0，需要先明确规则，工具不会擅自转换。"
                        ),
                        en_detail=(
                            "AVERAGE returns #DIV/0! when no numeric value exists. Select the numeric range; "
                            "text and blanks are not converted to zero without an explicit rule."
                        ),
                    )
                )
        return cards + super().suggest(formula, bridge=bridge, **kwargs)

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#DIV/0!" and self.name == "AVERAGE":
            range_ref = str(args.get("range", "")).strip()
            fixes = _numeric_text_aggregate_card(formula, bridge, range_ref, self.name)
            if fixes:
                return fixes
        return super().diagnose(formula, error, bridge=bridge, **args)


@register("SUM")
class Sum(RangeAggregate):
    name = "SUM"
    zh_name = "SUM 求和"
    en_name = "SUM — Add values"
    zh_desc = "把区域或数值列表相加。"
    en_desc = "Adds values in one or more ranges or arguments."
    zh_syntax = "SUM(数值1, [数值2], ...)"
    en_syntax = "SUM(number1, [number2], ...)"
    zh_example = "=SUM(A2:A10)"
    en_example = "=SUM(A2:A10)"


@register("AVERAGE")
class Average(RangeAggregate):
    name = "AVERAGE"
    zh_name = "AVERAGE 平均值"
    en_name = "AVERAGE — Arithmetic mean"
    zh_desc = "计算数值的算术平均值，空白和非数值文本不纳入分母。"
    en_desc = "Calculates the arithmetic mean; blanks and non-numeric text in ranges are excluded."
    zh_syntax = "AVERAGE(数值1, [数值2], ...)"
    en_syntax = "AVERAGE(number1, [number2], ...)"
    zh_example = "=AVERAGE(A2:A10)"
    en_example = "=AVERAGE(A2:A10)"


@register("COUNT")
class Count(RangeAggregate):
    name = "COUNT"
    zh_name = "COUNT 数值计数"
    en_name = "COUNT — Count numbers"
    zh_desc = "只统计数值单元格；要统计所有非空单元格请用 COUNTA。"
    en_desc = "Counts numeric cells only; use COUNTA for every non-empty cell."
    zh_syntax = "COUNT(值1, [值2], ...)"
    en_syntax = "COUNT(value1, [value2], ...)"
    zh_example = "=COUNT(A2:A10)"
    en_example = "=COUNT(A2:A10)"


@register("COUNTA")
class CountA(RangeAggregate):
    name = "COUNTA"
    zh_name = "COUNTA 非空计数"
    en_name = "COUNTA — Count non-empty cells"
    zh_desc = "统计非空单元格，包括文本、逻辑值和错误值。"
    en_desc = "Counts non-empty cells, including text, logical values, and errors."
    zh_syntax = "COUNTA(值1, [值2], ...)"
    en_syntax = "COUNTA(value1, [value2], ...)"
    zh_example = "=COUNTA(A2:A10)"
    en_example = "=COUNTA(A2:A10)"


@register("MAX")
class Max(RangeAggregate):
    name = "MAX"
    zh_name = "MAX 最大值"
    en_name = "MAX — Largest value"
    zh_desc = "返回参数中的最大数值。"
    en_desc = "Returns the largest numeric value."
    zh_syntax = "MAX(数值1, [数值2], ...)"
    en_syntax = "MAX(number1, [number2], ...)"
    zh_example = "=MAX(A2:A10)"
    en_example = "=MAX(A2:A10)"


@register("MIN")
class Min(RangeAggregate):
    name = "MIN"
    zh_name = "MIN 最小值"
    en_name = "MIN — Smallest value"
    zh_desc = "返回参数中的最小数值。"
    en_desc = "Returns the smallest numeric value."
    zh_syntax = "MIN(数值1, [数值2], ...)"
    en_syntax = "MIN(number1, [number2], ...)"
    zh_example = "=MIN(A2:A10)"
    en_example = "=MIN(A2:A10)"


@register("SUMPRODUCT")
class SumProduct(RangeAggregate):
    name = "SUMPRODUCT"
    zh_name = "SUMPRODUCT 数组乘积求和"
    en_name = "SUMPRODUCT — Sum of array products"
    zh_desc = "将各数组对应项相乘后求和；各数组尺寸必须一致。"
    en_desc = "Multiplies corresponding array items and sums the products; array dimensions must match."
    zh_syntax = "SUMPRODUCT(数组1, [数组2], ...)"
    en_syntax = "SUMPRODUCT(array1, [array2], ...)"
    zh_example = "=SUMPRODUCT(A2:A10, B2:B10)"
    en_example = "=SUMPRODUCT(A2:A10, B2:B10)"


class LogicalExpression(FormulaBase):
    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="conditions",
                zh_label="② 逻辑表达式",
                en_label="② Logical expressions",
                zh_hint="如 A2>0, B2<100；多个表达式用英文逗号分隔",
                en_hint="Example: A2>0, B2<100; separate expressions with ASCII commas",
                default="A2>0, B2<100",
                kind="text",
                validator=_not_empty,
            )
        ]

    def build(self, **kwargs) -> str:
        return f"{self.name}({kwargs['conditions'].strip()})"


@register("AND")
class And(LogicalExpression):
    name = "AND"
    zh_name = "AND 所有条件都成立"
    en_name = "AND — All conditions are TRUE"
    zh_desc = "所有条件都为 TRUE 时返回 TRUE，否则返回 FALSE。"
    en_desc = "Returns TRUE only when every condition is TRUE."
    zh_syntax = "AND(条件1, [条件2], ...)"
    en_syntax = "AND(logical1, [logical2], ...)"
    zh_example = "=AND(A2>0, B2<100)"
    en_example = "=AND(A2>0, B2<100)"


@register("OR")
class Or(LogicalExpression):
    name = "OR"
    zh_name = "OR 任一条件成立"
    en_name = "OR — Any condition is TRUE"
    zh_desc = "只要任一条件为 TRUE 就返回 TRUE。"
    en_desc = "Returns TRUE when at least one condition is TRUE."
    zh_syntax = "OR(条件1, [条件2], ...)"
    en_syntax = "OR(logical1, [logical2], ...)"
    zh_example = "=OR(A2>0, B2>0)"
    en_example = "=OR(A2>0, B2>0)"


@register("NOT")
class Not(FormulaBase):
    name = "NOT"
    zh_name = "NOT 逻辑取反"
    en_name = "NOT — Reverse a logical value"
    zh_desc = "把 TRUE 变为 FALSE，把 FALSE 变为 TRUE。"
    en_desc = "Changes TRUE to FALSE and FALSE to TRUE."
    zh_syntax = "NOT(条件)"
    en_syntax = "NOT(logical)"
    zh_example = "=NOT(A2>0)"
    en_example = "=NOT(A2>0)"

    def args(self) -> list[ArgStep]:
        return [ArgStep("condition", "② 条件", "② Condition", default="A2>0", kind="text", validator=_not_empty)]

    def build(self, **kwargs) -> str:
        return f"NOT({kwargs['condition'].strip()})"


def _quoted_result_fix(formula: str, indexes: tuple[int, ...]) -> tuple[str | None, list[str]]:
    fixed = formula
    parts = probe.split_args(formula)
    changes: list[str] = []
    for index in indexes:
        if index >= len(parts):
            continue
        quoted = probe.quote_text_value(parts[index])
        if quoted is None:
            continue
        updated = probe.replace_arg(fixed, index, quoted)
        if updated is not None:
            fixed = updated
            changes.append(f"{parts[index]} → {quoted}")
    return (fixed if changes else None), changes


@register("IF")
class If(FormulaBase):
    name = "IF"
    zh_name = "IF 条件判断"
    en_name = "IF — Conditional result"
    zh_desc = "条件成立返回一个值，不成立返回另一个值。"
    en_desc = "Returns one value when a condition is TRUE and another when it is FALSE."
    zh_tips = ["返回文本必须使用英文双引号；条件要写成逻辑表达式，如 A2>=60。"]
    en_tips = ["Quote text results with ASCII double quotes; use a logical expression such as A2>=60."]
    zh_syntax = "IF(条件, 条件成立时返回, 条件不成立时返回)"
    en_syntax = "IF(logical_test, value_if_true, value_if_false)"
    zh_example = '=IF(A2>=60, "及格", "不及格")'
    en_example = '=IF(A2>=60, "Pass", "Fail")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep("condition", "② 条件", "② Condition", default="A2>=60", kind="text", validator=_not_empty),
            ArgStep(
                "true_value", "③ 成立时返回", "③ Value if TRUE",
                default='"及格"', kind="text", validator=_not_empty,
            ),
            ArgStep("false_value", "④ 不成立时返回", "④ Value if FALSE", default='"不及格"', kind="text"),
        ]

    def build(self, **kwargs) -> str:
        false_value = kwargs.get("false_value", "").strip() or "FALSE"
        return f"IF({kwargs['condition'].strip()}, {kwargs['true_value'].strip()}, {false_value})"

    def _quote_card(self, formula: str) -> list[Suggestion]:
        fix, changes = _quoted_result_fix(formula, (1, 2))
        if fix is None:
            return []
        return [
            Suggestion(
                zh_title="IF 返回的裸文本需要加双引号",
                en_title="Quote bare text returned by IF",
                zh_detail=f"未加引号的文字会被当成名称并导致 #NAME?。本次修正：{'、'.join(changes)}。",
                en_detail=f"Bare text is treated as a name and can return #NAME?. Changes: {', '.join(changes)}.",
                zh_fix=fix,
                en_fix=fix,
                zh_plan="只给 TRUE/FALSE 两个返回位置的裸文本补引号，判断条件不变。",
                en_plan="Quote only bare text in the TRUE/FALSE result positions; keep the logical test unchanged.",
            )
        ]

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        return self._quote_card(formula) + super().suggest(formula, bridge=bridge, **kwargs)

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#NAME?":
            cards = self._quote_card(formula)
            if cards:
                return cards
        return super().diagnose(formula, error, bridge=bridge, **args)


class RoundFunction(FormulaBase):
    def args(self) -> list[ArgStep]:
        return [
            ArgStep("number", "② 数值", "② Number", default="A2", kind="text", validator=_not_empty),
            ArgStep("digits", "③ 小数位数", "③ Number of digits", default="2", kind="number", validator=_not_empty),
        ]

    def build(self, **kwargs) -> str:
        return f"{self.name}({kwargs['number'].strip()}, {kwargs['digits'].strip()})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        cards = probe.numeric_argument_cards(formula, (0, 1), bridge)
        return cards + super().suggest(formula, bridge=bridge, **kwargs)


@register("ROUND")
class Round(RoundFunction):
    name = "ROUND"
    zh_name = "ROUND 四舍五入"
    en_name = "ROUND — Round to digits"
    zh_desc = "按指定小数位数四舍五入；负数位数可向个位、十位等取整。"
    en_desc = "Rounds to the specified digits; negative digits round left of the decimal point."
    zh_syntax = "ROUND(数值, 小数位数)"
    en_syntax = "ROUND(number, num_digits)"
    zh_example = "=ROUND(A2, 2)"
    en_example = "=ROUND(A2, 2)"


@register("ROUNDUP")
class RoundUp(RoundFunction):
    name = "ROUNDUP"
    zh_name = "ROUNDUP 向上舍入"
    en_name = "ROUNDUP — Round away from zero"
    zh_desc = "按指定小数位数向远离零的方向舍入。"
    en_desc = "Rounds away from zero to the specified digits."
    zh_syntax = "ROUNDUP(数值, 小数位数)"
    en_syntax = "ROUNDUP(number, num_digits)"
    zh_example = "=ROUNDUP(A2, 2)"
    en_example = "=ROUNDUP(A2, 2)"


@register("ROUNDDOWN")
class RoundDown(RoundFunction):
    name = "ROUNDDOWN"
    zh_name = "ROUNDDOWN 向下舍入"
    en_name = "ROUNDDOWN — Round toward zero"
    zh_desc = "按指定小数位数向靠近零的方向舍去。"
    en_desc = "Rounds toward zero to the specified digits."
    zh_syntax = "ROUNDDOWN(数值, 小数位数)"
    en_syntax = "ROUNDDOWN(number, num_digits)"
    zh_example = "=ROUNDDOWN(A2, 2)"
    en_example = "=ROUNDDOWN(A2, 2)"


@register("TEXT")
class Text(FormulaBase):
    name = "TEXT"
    zh_name = "TEXT 按格式转文本"
    en_name = "TEXT — Format as text"
    zh_desc = "把数值或日期按指定格式代码转成文本。"
    en_desc = "Converts a number or date to text using a format code."
    zh_tips = ["格式代码必须加英文双引号，例如 \"yyyy-mm-dd\"；TEXT 的结果是文本。"]
    en_tips = ['Quote format codes, for example "yyyy-mm-dd"; TEXT returns text.']
    zh_syntax = "TEXT(值, 格式代码)"
    en_syntax = "TEXT(value, format_text)"
    zh_example = '=TEXT(A2, "yyyy-mm-dd")'
    en_example = '=TEXT(A2, "yyyy-mm-dd")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep("value", "② 数值或日期", "② Number or date", default="A2", kind="text", validator=_not_empty),
            ArgStep("format", "③ 格式代码", "③ Format code", default='"yyyy-mm-dd"', kind="text", validator=_not_empty),
        ]

    def build(self, **kwargs) -> str:
        return f"TEXT({kwargs['value'].strip()}, {kwargs['format'].strip()})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        fix, changes = _quoted_result_fix(formula, (1,))
        cards: list[Suggestion] = []
        if fix is not None:
            cards.append(
                Suggestion(
                    zh_title="TEXT 格式代码需要英文双引号",
                    en_title="Quote the TEXT format code",
                    zh_detail=f"格式代码不是单元格名称。本次修正：{'、'.join(changes)}。",
                    en_detail=f"A format code is not a defined name. Changes: {', '.join(changes)}.",
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan="只给第 2 参数的格式代码补双引号，数值或日期引用不变。",
                    en_plan="Quote only the second argument; keep the number or date reference unchanged.",
                )
            )
        return cards + super().suggest(formula, bridge=bridge, **kwargs)


class TextUnary(FormulaBase):
    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                "text",
                "② 文本或单元格",
                "② Text or cell",
                default="A2",
                kind="text",
                validator=_not_empty,
            )
        ]

    def build(self, **kwargs) -> str:
        return f"{self.name}({kwargs['text'].strip()})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        cards: list[Suggestion] = []
        parts = probe.split_args(formula)
        if len(parts) == 1:
            quoted = probe.quote_text_value(parts[0])
            if quoted is not None:
                fix = probe.replace_arg(formula, 0, quoted)
                cards.append(
                    Suggestion(
                        zh_title=f"{self.name} 的裸文本需要加双引号",
                        en_title=f"Quote the bare text passed to {self.name}",
                        zh_detail=f"把第 1 参数从 {parts[0]} 修正为 {quoted}，避免被 Excel 当成名称。",
                        en_detail=(
                            f"Change the first argument from {parts[0]} to {quoted} "
                            "so Excel does not treat it as a name."
                        ),
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan="只给裸文本参数加英文双引号。",
                        en_plan="Add ASCII double quotes around the bare text argument only.",
                    )
                )
            if (
                self.name in {"TRIM", "CLEAN", "VALUE"}
                and bridge is not None
                and probe.is_cell_ref(parts[0])
            ):
                raw = probe.resolve_value(bridge, parts[0])
                if isinstance(raw, str) and "\u00a0" in raw:
                    cleaned = raw.replace("\u00a0", " ").strip()
                    convertible = self.name != "VALUE" or re.fullmatch(
                        r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?",
                        cleaned,
                    )
                    if convertible:
                        replacement = f'SUBSTITUTE({parts[0]}, UNICHAR(160), " ")'
                        if self.name == "VALUE":
                            replacement = f"TRIM({replacement})"
                        elif self.name == "CLEAN":
                            replacement = f'SUBSTITUTE({parts[0]}, UNICHAR(160), "")'
                        fix = probe.replace_arg(formula, 0, replacement)
                        if self.name == "VALUE":
                            zh_title = "VALUE 的数字文本含 NBSP，先清理再转换"
                            en_title = "Numeric text contains NBSP — clean it before VALUE"
                            zh_detail = (
                                "已读取真实单元格，并确认清理不换行空格后是合法数字文本。"
                                "普通 VALUE 无法可靠转换这类文本。"
                            )
                            en_detail = (
                                "The live cell becomes valid numeric text after NBSP cleanup; "
                                "VALUE alone cannot reliably convert it."
                            )
                            zh_plan = "先把 NBSP 换成普通空格并清理首尾空格，再用 VALUE 转数值；源单元格不变。"
                            en_plan = (
                                "Replace NBSP, trim edge spaces, then apply VALUE; "
                                "the source cell stays unchanged."
                            )
                        elif self.name == "CLEAN":
                            zh_title = "CLEAN 不会删除 NBSP，已确认并清理"
                            en_title = "CLEAN does not remove NBSP — remove it explicitly"
                            zh_detail = (
                                "已读取真实单元格并确认存在 Unicode 160。CLEAN 只删除特定控制字符，"
                                "不会删除 NBSP；先显式删除该字符。"
                            )
                            en_detail = (
                                "The live cell contains Unicode 160. CLEAN removes certain control "
                                "characters, not NBSP, so remove NBSP explicitly first."
                            )
                            zh_plan = "只在该公式内删除 NBSP，再执行 CLEAN；源单元格和其他普通空格不变。"
                            en_plan = (
                                "Remove NBSP inside CLEAN only; the source cell and ordinary spaces stay unchanged."
                            )
                        else:
                            zh_title = "检测到不换行空格 NBSP，普通 TRIM 无法直接清除"
                            en_title = "Non-breaking spaces detected — TRIM alone cannot remove them"
                            zh_detail = (
                                "已读取真实单元格并确认存在 Unicode 160。先把 NBSP 换成普通空格，"
                                "再用 TRIM 清理首尾及重复空格。"
                            )
                            en_detail = (
                                "The live cell contains Unicode 160 (NBSP). Replace it with ordinary spaces first, "
                                "then apply TRIM."
                            )
                            zh_plan = "只在公式内转换该单元格，不修改源数据，也不删除正常的内部单个空格。"
                            en_plan = (
                                "Convert the cell in the formula only; source data and normal single "
                                "internal spaces stay unchanged."
                            )
                        cards.append(
                            Suggestion(
                                zh_title=zh_title,
                                en_title=en_title,
                                zh_detail=zh_detail,
                                en_detail=en_detail,
                                zh_fix=fix,
                                en_fix=fix,
                                zh_plan=zh_plan,
                                en_plan=en_plan,
                            )
                        )
        return cards + super().suggest(formula, bridge=bridge, **kwargs)


@register("TRIM")
class Trim(TextUnary):
    name = "TRIM"
    zh_name = "TRIM 清理多余空格"
    en_name = "TRIM — Remove extra spaces"
    zh_desc = "清除首尾空格并把内部连续空格缩为一个；NBSP 需要先用 SUBSTITUTE 转换。"
    en_desc = "Removes leading/trailing spaces and collapses repeated internal spaces; NBSP needs SUBSTITUTE first."
    zh_syntax = "TRIM(文本)"
    en_syntax = "TRIM(text)"
    zh_example = "=TRIM(A2)"
    en_example = "=TRIM(A2)"


@register("CLEAN")
class Clean(TextUnary):
    name = "CLEAN"
    zh_name = "CLEAN 删除不可打印字符"
    en_name = "CLEAN — Remove non-printable characters"
    zh_desc = "删除文本中的不可打印字符。"
    en_desc = "Removes non-printable characters from text."
    zh_syntax = "CLEAN(文本)"
    en_syntax = "CLEAN(text)"
    zh_example = "=CLEAN(A2)"
    en_example = "=CLEAN(A2)"


@register("LEN")
class Len(TextUnary):
    name = "LEN"
    zh_name = "LEN 文本长度"
    en_name = "LEN — Text length"
    zh_desc = "返回文本字符数，空格也会计入。"
    en_desc = "Returns the number of characters, including spaces."
    zh_syntax = "LEN(文本)"
    en_syntax = "LEN(text)"
    zh_example = "=LEN(A2)"
    en_example = "=LEN(A2)"


@register("UPPER")
class Upper(TextUnary):
    name = "UPPER"
    zh_name = "UPPER 转大写"
    en_name = "UPPER — Uppercase text"
    zh_desc = "把英文字母转为大写。"
    en_desc = "Converts letters to uppercase."
    zh_syntax = "UPPER(文本)"
    en_syntax = "UPPER(text)"
    zh_example = "=UPPER(A2)"
    en_example = "=UPPER(A2)"


@register("LOWER")
class Lower(TextUnary):
    name = "LOWER"
    zh_name = "LOWER 转小写"
    en_name = "LOWER — Lowercase text"
    zh_desc = "把英文字母转为小写。"
    en_desc = "Converts letters to lowercase."
    zh_syntax = "LOWER(文本)"
    en_syntax = "LOWER(text)"
    zh_example = "=LOWER(A2)"
    en_example = "=LOWER(A2)"


@register("PROPER")
class Proper(TextUnary):
    name = "PROPER"
    zh_name = "PROPER 单词首字母大写"
    en_name = "PROPER — Capitalize each word"
    zh_desc = "把每个英文单词的首字母转为大写，其余字母转为小写。"
    en_desc = "Capitalizes the first letter of each word and lowercases the others."
    zh_syntax = "PROPER(文本)"
    en_syntax = "PROPER(text)"
    zh_example = "=PROPER(A2)"
    en_example = "=PROPER(A2)"


@register("VALUE")
class Value(TextUnary):
    name = "VALUE"
    zh_name = "VALUE 文本转数值"
    en_name = "VALUE — Convert text to number"
    zh_desc = "把可识别的数字、日期或时间文本转换为数值。"
    en_desc = "Converts recognizable number, date, or time text into a numeric value."
    zh_syntax = "VALUE(文本)"
    en_syntax = "VALUE(text)"
    zh_example = "=VALUE(A2)"
    en_example = "=VALUE(A2)"


@register("DATE")
class Date(FormulaBase):
    name = "DATE"
    zh_name = "DATE 组合日期"
    en_name = "DATE — Build a date"
    zh_desc = "用年、月、日生成日期序列值。"
    en_desc = "Builds a date serial value from year, month, and day."
    zh_syntax = "DATE(年, 月, 日)"
    en_syntax = "DATE(year, month, day)"
    zh_example = "=DATE(2026, 12, 4)"
    en_example = "=DATE(2026, 12, 4)"

    def args(self) -> list[ArgStep]:
        return [
            ArgStep("year", "② 年", "② Year", default="2026", kind="number", validator=_not_empty),
            ArgStep("month", "③ 月", "③ Month", default="12", kind="number", validator=_not_empty),
            ArgStep("day", "④ 日", "④ Day", default="4", kind="number", validator=_not_empty),
        ]

    def build(self, **kwargs) -> str:
        return f"DATE({kwargs['year'].strip()}, {kwargs['month'].strip()}, {kwargs['day'].strip()})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        return probe.numeric_argument_cards(formula, (0, 1, 2), bridge) + super().suggest(
            formula, bridge=bridge, **kwargs
        )


class DatePart(FormulaBase):
    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                "serial", "② 日期或序列值", "② Date or serial value",
                default="A2", kind="text", validator=_not_empty,
            )
        ]

    def build(self, **kwargs) -> str:
        return f"{self.name}({kwargs['serial'].strip()})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        return probe.numeric_argument_cards(formula, (0,), bridge) + super().suggest(
            formula, bridge=bridge, **kwargs
        )


@register("YEAR")
class Year(DatePart):
    name = "YEAR"
    zh_name = "YEAR 提取年份"
    en_name = "YEAR — Extract year"
    zh_desc = "从日期中提取四位年份。"
    en_desc = "Extracts the four-digit year from a date."
    zh_syntax = "YEAR(日期序列值)"
    en_syntax = "YEAR(serial_number)"
    zh_example = "=YEAR(A2)"
    en_example = "=YEAR(A2)"


@register("MONTH")
class Month(DatePart):
    name = "MONTH"
    zh_name = "MONTH 提取月份"
    en_name = "MONTH — Extract month"
    zh_desc = "从日期中提取 1–12 的月份。"
    en_desc = "Extracts the month (1–12) from a date."
    zh_syntax = "MONTH(日期序列值)"
    en_syntax = "MONTH(serial_number)"
    zh_example = "=MONTH(A2)"
    en_example = "=MONTH(A2)"


@register("DAY")
class Day(DatePart):
    name = "DAY"
    zh_name = "DAY 提取日"
    en_name = "DAY — Extract day of month"
    zh_desc = "从日期中提取 1–31 的日。"
    en_desc = "Extracts the day of the month (1–31) from a date."
    zh_syntax = "DAY(日期序列值)"
    en_syntax = "DAY(serial_number)"
    zh_example = "=DAY(A2)"
    en_example = "=DAY(A2)"
