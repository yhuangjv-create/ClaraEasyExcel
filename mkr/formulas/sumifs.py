"""SUMIFS — sum by multiple conditions (AND logic)."""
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


@register("SUMIFS")
class SumIfs(FormulaBase):
    name = "SUMIFS"
    zh_name = "SUMIFS 多条件求和（AND）"
    en_name = "SUMIFS — Sum with multiple conditions (AND)"
    zh_desc = "同时满足多个条件时才求和。比 SUMIF 更灵活，可叠加任意数量的条件对。"
    en_desc = "Sums rows that meet ALL conditions simultaneously. Any number of condition pairs."
    zh_tips = [
        "SUMIFS 的第一参数是「求和区域」，和 SUMIF 顺序相反",
        "区域大小必须一致：求和区域 = 每个条件区域的行列数",
        "条件之间是 AND 关系（同时满足）；要 OR 条件请用多个 SUMIFS 相加",
    ]
    en_tips = [
        "First arg = sum range (opposite order from SUMIF)",
        "All ranges must have the same size",
        "Conditions are AND; for OR add multiple SUMIFS",
    ]
    zh_syntax = "SUMIFS(求和区域, 条件区域1, 条件1, [条件区域2, 条件2], ...)"
    en_syntax = "SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)"
    zh_example = '=SUMIFS(F:F, A:A, "已完成", B:B, ">5000")'
    en_example = '=SUMIFS(F:F, A:A, "Done", B:B, ">5000")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="sum_range",
                zh_label="② 求和区域",
                en_label="② Sum range",
                zh_hint="要加总的数值所在的区域",
                en_hint="Numeric cells to add up",
                default="F:F",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="criteria_range1",
                zh_label="③ 条件区域 1",
                en_label="③ Criteria range 1",
                zh_hint="第 1 个条件要检查的区域（大小必须和求和区域一致）",
                en_hint="First condition range (same size as sum range)",
                default="A:A",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="criteria1",
                zh_label="④ 条件 1",
                en_label="④ Criterion 1",
                zh_hint='文本加引号；比较如 ">100"；也可填单元格引用',
                en_hint='Quote text; operators like ">100"; cell refs also work',
                default='"已完成"',
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="criteria_range2",
                zh_label="⑤ 条件区域 2（可选）",
                en_label="⑤ Criteria range 2 (optional)",
                zh_hint="第 2 个条件要检查的区域；留空则只用条件 1",
                en_hint="Second condition range; leave empty for one condition only",
                default="B:B",
                kind="range",
            ),
            ArgStep(
                key="criteria2",
                zh_label="⑥ 条件 2（可选）",
                en_label="⑥ Criterion 2 (optional)",
                zh_hint='对应条件 2 的值，如 ">5000"',
                en_hint='Second criterion, e.g. ">5000"',
                default='">5000"',
                kind="text",
            ),
        ]

    def build(self, **kwargs) -> str:
        sr = _auto_abs(kwargs["sum_range"].strip())
        cr1 = _auto_abs(kwargs["criteria_range1"].strip())
        c1 = kwargs["criteria1"].strip()
        parts = [f"SUMIFS({sr}, {cr1}, {c1}"]
        cr2 = kwargs["criteria_range2"].strip()
        c2 = kwargs["criteria2"].strip()
        if cr2 and c2:
            parts.append(f", {_auto_abs(cr2)}, {c2}")
        parts.append(")")
        return "".join(parts)

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        pairs = [
            (
                str(kwargs.get(f"criteria_range{i}", "")).strip(),
                str(kwargs.get(f"criteria{i}", "")).strip(),
            )
            for i in (1, 2)
        ]
        cards = probe.criteria_quote_cards(
            formula, [(2, pairs[0][1]), (4, pairs[1][1])]
        )
        cards += _range_size_card(
            [str(kwargs.get("sum_range", "")).strip()]
            + [range_ref for range_ref, _ in pairs],
            "SUMIFS",
        )
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        return cards + probe.criteria_cards(formula, bridge, pairs, "SUMIFS") + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error is None:
            return []
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="条件区域大小不一致",
                    en_title="Range size mismatch",
                    zh_detail="SUMIFS 所有区域的行列数必须完全相同。",
                    en_detail="All ranges in SUMIFS must have identical dimensions.",
                ),
            ]
        if error == "#NAME?":
            return [
                Suggestion(
                    zh_title="引号可能是中文引号",
                    en_title="Chinese quotes in criterion",
                    zh_detail='把中文的 "" 换成英文的 ""',
                    en_detail="Replace full-width quotes with English double quotes.",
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
