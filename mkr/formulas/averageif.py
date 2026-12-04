"""AVERAGEIF — average cells meeting a single criterion."""
from __future__ import annotations

from mkr.formulas import probe
from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _looks_like_range,
    _not_empty,
    register,
)


def _range_size_card(refs: list[str], func_name: str) -> list[Suggestion]:
    heights: list[tuple[str, int]] = []
    for ref in refs:
        if not ref:
            continue
        info = probe.parse_ref(ref)
        start_row, end_row = info["start_row"], info["end_row"]
        if start_row is None or end_row is None:
            continue
        heights.append((ref, end_row - start_row + 1))
    if len(heights) < 2 or len({height for _, height in heights}) == 1:
        return []
    current_zh = "、".join(f"{ref} 为 {height} 行" for ref, height in heights)
    current_en = ", ".join(f"{ref}: {height} rows" for ref, height in heights)
    return [
        Suggestion(
            zh_title="区域大小不一致，结果会错",
            en_title="Range sizes differ — results will be wrong",
            zh_detail=f"Excel 要求 {func_name} 的这些区域行数一致。当前各区域行数分别为：{current_zh}。",
            en_detail=(
                f"Excel requires these {func_name} ranges to have the same number of rows. "
                f"Current heights: {current_en}."
            ),
        )
    ]


@register("AVERAGEIF")
class AverageIf(FormulaBase):
    name = "AVERAGEIF"
    zh_name = "AVERAGEIF 条件平均"
    en_name = "AVERAGEIF — Conditional average"
    zh_desc = "只对满足指定条件的单元格求平均。比直接 AVERAGE 更灵活。"
    en_desc = "Averages only the cells that meet a criterion."
    zh_tips = [
        "条件区域和平均区域大小必须一致",
        "条件可以是比较如 \">60\"、文本如 \"已完成\"、或单元格引用",
        "没有满足条件的单元格时返回 #DIV/0!",
    ]
    en_tips = [
        "Criterion range and average range must have the same size",
        "Criterion can be comparison \">60\", text \"Done\", or cell ref",
        "#DIV/0! when no cell meets the criterion",
    ]
    zh_syntax = "AVERAGEIF(条件区域, 条件, 平均区域)"
    en_syntax = "AVERAGEIF(range, criteria, [average_range])"
    zh_example = '=AVERAGEIF(A:A, "已完成", F:F)'
    en_example = '=AVERAGEIF(A:A, "Done", F:F)'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="range",
                zh_label="② 条件区域",
                en_label="② Criteria range",
                zh_hint="要检查条件的单元格区域",
                en_hint="Cells to evaluate against the criterion",
                default="A:A",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="criteria",
                zh_label="③ 条件",
                en_label="③ Criterion",
                zh_hint='文本加引号；比较如 ">60"',
                en_hint='Quote text; comparisons like ">60"',
                default='"已完成"',
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="avg_range",
                zh_label="④ 平均区域",
                en_label="④ Average range",
                zh_hint="要计算平均的数值区域；留空则用条件区域本身求平均",
                en_hint="Numeric cells to average; leave empty to average the criteria range itself",
                default="F:F",
                kind="range",
            ),
        ]

    def build(self, **kwargs) -> str:
        r = _auto_abs(kwargs["range"].strip())
        c = kwargs["criteria"].strip()
        a = kwargs["avg_range"].strip()
        if a:
            return f"AVERAGEIF({r}, {c}, {_auto_abs(a)})"
        return f"AVERAGEIF({r}, {c})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        pairs = [
            (
                str(kwargs.get("range", "")).strip(),
                str(kwargs.get("criteria", "")).strip(),
            )
        ]
        cards = probe.criteria_quote_cards(formula, [(1, pairs[0][1])])
        cards += _range_size_card(
            [
                str(kwargs.get("range", "")).strip(),
                str(kwargs.get("avg_range", "")).strip(),
            ],
            "AVERAGEIF",
        )
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        return cards + probe.criteria_cards(formula, bridge, pairs, "AVERAGEIF") + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#DIV/0!":
            return [
                Suggestion(
                    zh_title="没有单元格满足条件，导致除以 0",
                    en_title="No cell meets the criterion → divide by zero",
                    zh_detail="① 改宽松条件或 ② 套 IFERROR 显示兜底值",
                    en_detail="① Loosen criterion or ② wrap with IFERROR for a fallback",
                ),
            ]
        return super().diagnose(formula, error)


def _auto_abs(r: str) -> str:
    import re

    def _anchor(c: str) -> str:
        if "!" in c:
            s, ref = c.rsplit("!", 1)
            return f"{s}!{_anchor(ref)}"
        m = re.match(r"^(\$?)([A-Z]+)(\$?)(\d+)$", c)
        if not m:
            m2 = re.match(r"^(\$?)([A-Z]+)$", c)
            return f"${m2.group(2)}" if m2 else c
        _, letters, row_d, digits = m.groups()
        return f"${letters}{row_d}{digits}"

    if ":" not in r:
        return _anchor(r)
    a, b = r.split(":", 1)
    return f"{_anchor(a)}:{_anchor(b)}"
