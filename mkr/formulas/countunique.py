"""COUNTUNIQUE — 条件计数与去重计数（多条件、模糊条件）。"""
from __future__ import annotations

import re

from mkr.formulas import probe
from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _looks_like_range,
    register,
)

_ENGINE_MODERN = "新版（UNIQUE / FILTER，365 或 2021）"
_ENGINE_LEGACY = "兼容旧版（SUMPRODUCT + COUNTIFS）"

_CELL_REF = re.compile(r"\$?[A-Za-z]{1,3}\$?\d+")
_NUMBER = re.compile(r"-?\d+(\.\d+)?")


def _unquote(value: str) -> str:
    text = value.strip()
    if len(text) >= 2 and text[0] == '"' and text[-1] == '"':
        return text[1:-1]
    return text


def _criteria(value: str) -> str:
    """条件文字按 Excel 的规矩补引号：华东 -> "华东"，>100 -> ">100"，A2 保持原样。"""
    text = value.strip()
    if not text:
        return ""
    if text.startswith('"'):
        return text
    if _NUMBER.fullmatch(text) or _CELL_REF.fullmatch(text):
        return text
    if text.upper() in ("TRUE", "FALSE"):
        return text
    return '"' + text.replace('"', '""') + '"'


def _has_wildcard(value: str) -> bool:
    return "*" in value or "?" in value


def _wildcard_expr(value_range: str, pattern: str) -> str:
    """把 苹果* / *苹果 / *苹果* 翻成 LEFT / RIGHT / SEARCH 判断。"""
    lead = pattern.startswith("*")
    trail = pattern.endswith("*")
    inner = pattern.strip("*")
    quoted = '"' + inner.replace('"', '""') + '"'
    if lead and trail:
        return f"ISNUMBER(SEARCH({quoted}, {value_range}))"
    if trail:
        return f'(LEFT({value_range}, LEN({quoted}))={quoted})'
    if lead:
        return f'(RIGHT({value_range}, LEN({quoted}))={quoted})'
    return f"ISNUMBER(SEARCH({quoted}, {value_range}))"


def _cond_expr(value_range: str, criteria: str) -> str:
    """把一个条件翻译成布尔数组表达式，供 FILTER / SUMPRODUCT 使用。"""
    raw = _unquote(criteria.strip())
    if not raw:
        return ""
    if raw[0] in "<>":
        return f"({value_range}{raw})"
    if _has_wildcard(raw):
        return _wildcard_expr(value_range, raw)
    if _NUMBER.fullmatch(raw):
        return f"({value_range}={raw})"
    if _CELL_REF.fullmatch(raw):
        return f"({value_range}={raw})"
    if raw.upper() in ("TRUE", "FALSE"):
        return f"({value_range}={raw.upper()})"
    return f'({value_range}="{raw.replace(chr(34), chr(34) * 2)}")'


@register("COUNTUNIQUE")
class CountUnique(FormulaBase):
    name = "COUNTUNIQUE"
    popularity = 83
    zh_name = "条件计数 / 去重计数"
    en_name = "Conditional and distinct counting"
    zh_desc = (
        "按一到两个条件统计行数，或统计「不重复的个数」；条件支持通配符（*苹果*）与比较（>100）。"
        "去重计数默认用新版 UNIQUE/FILTER，也可切到兼容旧版的 SUMPRODUCT。"
    )
    en_desc = (
        "Counts rows matching one or two conditions, or counts distinct values. Criteria "
        "support wildcards (*apple*) and comparisons (>100); distinct counting uses "
        "UNIQUE/FILTER by default with a legacy SUMPRODUCT engine as backup."
    )
    zh_tips = [
        "条件直接写文字就行（华东、苹果*），向导会自动补上英文引号。",
        "模糊条件用通配符：*苹果* 表示包含、苹果* 表示开头、*苹果 表示结尾、? 表示一个字符。",
        "比较条件写 >100、<=50 这种形式；要引用单元格时直接写 A2，不要加引号。",
        "条件区域的行数要和统计列一致，否则 COUNTIFS 会返回 #VALUE!。",
        "去重计数只数非空值；新版 Excel 用 UNIQUE/FILTER，发给旧版同事时选兼容旧版。",
        "兼容旧版写法用 SUMPRODUCT + COUNTIFS 逐行判断，同样支持通配符和比较条件。",
    ]
    en_tips = [
        "Type criteria as plain text (华东, apple*); the wizard adds the quotes for you.",
        "Wildcards: *apple* contains, apple* starts with, *apple ends with, ? one character.",
        "Comparisons look like >100 or <=50; reference a cell as A2 without quotes.",
        "Every condition range must be as tall as the value column, or COUNTIFS returns #VALUE!.",
        "Distinct counting ignores blanks; use UNIQUE/FILTER on modern Excel and SUMPRODUCT on older copies.",
        "The legacy form checks each row with COUNTIFS and supports wildcards and comparisons too.",
    ]
    zh_syntax = "COUNTIFS(条件区域1, 条件1, 条件区域2, 条件2)"
    en_syntax = "COUNTIFS(range1, criteria1, range2, criteria2)"
    zh_example = '=COUNTIFS($A$2:$A$100, "华东", $B$2:$B$100, ">100")'
    en_example = '=COUNTIFS($A$2:$A$100, "华东", $B$2:$B$100, ">100")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="mode",
                zh_label="② 要算什么",
                en_label="② What to count",
                zh_hint="条件计数数行数；去重计数数不重复的个数",
                en_hint="Conditional counting counts rows; distinct counting counts unique values",
                default="条件计数（数行数）",
                kind="choice",
                choices=[
                    ("条件计数（数行数）", "Conditional count (rows)"),
                    ("去重计数（不重复个数）", "Distinct count (unique values)"),
                ],
            ),
            ArgStep(
                key="value_range",
                zh_label="③ 统计哪一列",
                en_label="③ Column to count",
                zh_hint="要数的列，或要去重的那一列，如 $C$2:$C$100",
                en_hint="Rows to count, or the column whose unique values you want, e.g. $C$2:$C$100",
                default="$C$2:$C$100",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="range1",
                zh_label="④ 条件 1 所在列（可留空）",
                en_label="④ Column of condition 1 (optional)",
                zh_hint="如 $A$2:$A$100；留空表示不加条件",
                en_hint="E.g. $A$2:$A$100; leave empty for no condition",
                default="$A$2:$A$100",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="criteria1",
                zh_label="⑤ 条件 1 写什么",
                en_label="⑤ Condition 1",
                zh_hint="如 华东、*苹果*、>100；引号由向导补",
                en_hint="E.g. 华东, *apple*, >100; quotes are added for you",
                default="华东",
                kind="text",
            ),
            ArgStep(
                key="range2",
                zh_label="⑥ 条件 2 所在列（可留空）",
                en_label="⑥ Column of condition 2 (optional)",
                zh_hint="用到第二个条件时才填，如 $B$2:$B$100",
                en_hint="Only used by the second condition, e.g. $B$2:$B$100",
                default="",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="criteria2",
                zh_label="⑦ 条件 2 写什么",
                en_label="⑦ Condition 2",
                zh_hint="与条件 2 配套；只用一个条件时留空",
                en_hint="Pairs with condition 2; leave empty for a single condition",
                default="",
                kind="text",
            ),
            ArgStep(
                key="engine",
                zh_label="⑧ 去重计数用哪种写法",
                en_label="⑧ Distinct-count engine",
                zh_hint="条件计数用不到这一项；发给旧版 Excel 时选兼容旧版",
                en_hint="Ignored by conditional counting; pick legacy for older Excel",
                default=_ENGINE_MODERN,
                kind="choice",
                choices=[
                    (_ENGINE_MODERN, "Modern (UNIQUE / FILTER)"),
                    (_ENGINE_LEGACY, "Legacy (SUMPRODUCT)"),
                ],
            ),
        ]

    def build(self, **kwargs) -> str:
        mode = str(kwargs.get("mode", "")).strip()
        distinct = "去重" in mode or "distinct" in mode.lower()
        value_range = probe.auto_abs(str(kwargs.get("value_range", "")).strip())
        range1 = probe.auto_abs(str(kwargs.get("range1", "")).strip())
        range2 = probe.auto_abs(str(kwargs.get("range2", "")).strip())
        criteria1 = str(kwargs.get("criteria1", "")).strip()
        criteria2 = str(kwargs.get("criteria2", "")).strip()
        engine = str(kwargs.get("engine", "")).strip() or _ENGINE_MODERN
        legacy = "旧版" in engine or "legacy" in engine.lower()

        conds = [
            (rng, crit)
            for rng, crit in ((range1, criteria1), (range2, criteria2))
            if rng and crit
        ]

        if not distinct:
            if not conds:
                return f"COUNTA({value_range})"
            if len(conds) == 1:
                return f"COUNTIF({conds[0][0]}, {_criteria(conds[0][1])})"
            return "COUNTIFS(" + ", ".join(f"{rng}, {_criteria(crit)}" for rng, crit in conds) + ")"

        if not legacy:
            # FILTER turns a wildcard or comparison into a boolean array; the
            # IFERROR keeps a no-match FILTER from surfacing as #CALC!.
            if not conds:
                return f"COUNTA(UNIQUE({value_range}))"
            test = "*".join(_cond_expr(rng, crit) for rng, crit in conds)
            return f"IFERROR(COUNTA(UNIQUE(FILTER({value_range}, {test}))), 0)"

        # Legacy:每行用 COUNTIFS 判断「这个值在满足条件的行里出现过」，再除以
        # 「这个值一共出现几次」，最后取整。COUNTIFS 的条件支持通配符与比较，
        # 所以旧版写法和新版结果一致，只是慢一些。
        cond_pairs = ", ".join(f"{rng}, {_criteria(crit)}" for rng, crit in conds)
        probe_count = f"COUNTIFS({value_range}, {value_range}, {cond_pairs})"
        total_count = f'COUNTIFS({value_range}, {value_range}&"")'
        body = f'SUMPRODUCT(({value_range}<>"")*({probe_count}>0)/{total_count})'
        return f"ROUND({body}, 0)"

    def suggest(self, formula: str, *, bridge=None, **args) -> list[Suggestion]:
        cards: list[Suggestion] = []
        try:
            value_range = probe.auto_abs(str(args.get("value_range", "")).strip())
            fields = [
                (
                    probe.auto_abs(str(args.get("range1", "")).strip()),
                    str(args.get("criteria1", "")).strip(),
                ),
                (
                    probe.auto_abs(str(args.get("range2", "")).strip()),
                    str(args.get("criteria2", "")).strip(),
                ),
            ]
            if fields[0][0] and not fields[0][1]:
                cards.append(
                    Suggestion(
                        zh_title="填了条件 1 的列，却没写条件",
                        en_title="Condition 1 has a column but no criteria",
                        zh_detail="公式会忽略这个条件，只按剩下的条件计数。",
                        en_detail="The condition is ignored and only the remaining ones are applied.",
                        zh_plan="在「条件 1 写什么」里补上内容，或把条件 1 的列清空。",
                        en_plan="Fill in condition 1 or clear its column.",
                    )
                )
            if fields[1][0] and not fields[1][1]:
                cards.append(
                    Suggestion(
                        zh_title="填了条件 2 的列，却没写条件",
                        en_title="Condition 2 has a column but no criteria",
                        zh_detail="第二个条件不会生效，统计结果会比预期偏大。",
                        en_detail="The second condition is dropped, so the result will be too large.",
                        zh_plan="补上条件 2，或把条件 2 的列清空。",
                        en_plan="Fill in condition 2 or clear its column.",
                    )
                )

            engine = str(args.get("engine", ""))
            if "旧版" in engine or "legacy" in engine.lower():
                cards.append(
                    Suggestion(
                        zh_title="兼容旧版写法稍慢，但各版本都能算",
                        en_title="The legacy form is slower but runs everywhere",
                        zh_detail=(
                            "旧版用 SUMPRODUCT + COUNTIFS 逐行判断，通配符和比较条件都支持；"
                            "新版 UNIQUE/FILTER 更快。发给旧版同事时用旧版更稳。"
                        ),
                        en_detail=(
                            "SUMPRODUCT + COUNTIFS checks every row and supports wildcards and "
                            "comparisons; UNIQUE/FILTER is faster on modern Excel."
                        ),
                        zh_plan="保持旧版写法即可；自己用新版 Excel 时建议切回新版写法。",
                        en_plan="Keep the legacy form for older Excel; switch back for speed otherwise.",
                    )
                )

            info_v = probe.parse_ref(value_range)
            for rng, _ in fields:
                if not rng:
                    continue
                info_c = probe.parse_ref(rng)
                if (
                    info_v["start_row"] is not None
                    and info_c["start_row"] is not None
                    and info_c["end_row"] is not None
                    and info_v["end_row"] is not None
                    and info_c["end_row"] - info_c["start_row"]
                    != info_v["end_row"] - info_v["start_row"]
                ):
                    cards.append(
                        Suggestion(
                            zh_title="条件列和统计列的高度不一致",
                            en_title="The condition and value ranges differ in height",
                            zh_detail=(
                                f"统计列 {value_range} 与条件列 {rng} 行数不同，"
                                "COUNTIFS 会返回 #VALUE!，或统计到错位的行。"
                            ),
                            en_detail=(
                                f"{value_range} and {rng} have different heights, which returns "
                                "#VALUE! or aligns the wrong rows."
                            ),
                            zh_plan="把两段区域改成同一行起止（如都用 2–100 行），或都用整列。",
                            en_plan="Make both ranges cover the same rows, or use whole columns.",
                        )
                    )

            if not fields[0][0] and not fields[1][0] and "COUNTA" in formula:
                cards.append(
                    Suggestion(
                        zh_title="没有任何条件，这就是数非空单元格",
                        en_title="No conditions: this only counts non-empty cells",
                        zh_detail="想要「按条件数」请填条件列；想要「去重个数」请把②改成去重计数。",
                        en_detail="Fill a condition column to count by condition; choose distinct "
                                  "counting to count unique values.",
                        zh_plan="补一组条件列 + 条件，或切换②为「去重计数」。",
                        en_plan="Add a condition pair, or switch ② to distinct counting.",
                    )
                )
        except Exception:
            return cards
        return super().suggest(formula, bridge=bridge, **args) + cards

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error is None:
            return []
        extra: list[Suggestion] = []
        if error == "#VALUE!":
            extra.append(
                Suggestion(
                    zh_title="条件区域和统计区域高度不一致",
                    en_title="The ranges have different heights",
                    zh_detail=(
                        "COUNTIFS 要求所有区域行数相同：$C$2:$C$100 要配 $A$2:$A$100，"
                        "不能配整列 $A:$A。"
                    ),
                    en_detail=(
                        "COUNTIFS needs every range to be the same height: "
                        "$C$2:$C$100 pairs with $A$2:$A$100, not with $A:$A."
                    ),
                )
            )
        if error == "#NAME?":
            extra.append(
                Suggestion(
                    zh_title="当前版本不支持 UNIQUE / FILTER",
                    en_title="UNIQUE / FILTER are not available here",
                    zh_detail="把⑧改选「兼容旧版」；SUMPRODUCT 写法在各版本都能算（但不能带通配符）。",
                    en_detail="Switch ⑧ to the legacy engine; SUMPRODUCT works everywhere but "
                              "cannot express wildcards.",
                )
            )
        if error == "#DIV/0!":
            extra.append(
                Suggestion(
                    zh_title="区域里有空行，除数为 0",
                    en_title="Empty rows make the divisor zero",
                    zh_detail=(
                        '旧版去重计数用 1/COUNTIFS，空单元格会让 COUNTIFS 返回 0。'
                        '公式已带 (区域<>"") 过滤，检查是否手工改掉了这部分。'
                    ),
                    en_detail=(
                        'The legacy form divides by COUNTIFS, which returns 0 for blanks. The '
                        'formula filters with (range<>""); check whether that part was edited out.'
                    ),
                )
            )
        return extra + super().diagnose(formula, error)
