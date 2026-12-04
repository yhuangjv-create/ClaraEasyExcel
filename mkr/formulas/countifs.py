"""COUNTIFS — count by multiple conditions (AND logic)."""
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


@register("COUNTIFS")
class CountIfs(FormulaBase):
    name = "COUNTIFS"
    zh_name = "COUNTIFS 多条件计数（AND）"
    en_name = "COUNTIFS — Count with multiple conditions (AND)"
    zh_desc = "同时满足多个条件时才计数。比 COUNTIF 多一组条件区域/条件。"
    en_desc = "Counts rows meeting ALL conditions together. Extends COUNTIF with extra condition pairs."
    zh_tips = [
        "所有条件区域的大小必须一致",
        "条件之间是 AND 关系；要 OR 条件请把多个 COUNTIFS 相加",
        "空白计数用 \"\"（两组双引号）",
    ]
    en_tips = [
        "All condition ranges must have identical dimensions",
        "AND logic; use COUNTIF(A) + COUNTIF(B) for OR",
        'Count blanks with "" (two double quotes)',
    ]
    zh_syntax = "COUNTIFS(条件区域1, 条件1, [条件区域2, 条件2], ...)"
    en_syntax = "COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2], ...)"
    zh_example = '=COUNTIFS(A:A, "已完成", B:B, ">5000")'
    en_example = '=COUNTIFS(A:A, "Done", B:B, ">5000")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="criteria_range1",
                zh_label="② 条件区域 1",
                en_label="② Criteria range 1",
                zh_hint="第 1 个条件要检查的区域",
                en_hint="First condition range",
                default="A:A",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="criteria1",
                zh_label="③ 条件 1",
                en_label="③ Criterion 1",
                zh_hint='文本加引号；比较如 ">100"',
                en_hint='Quote text; operators like ">100"',
                default='"已完成"',
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="criteria_range2",
                zh_label="④ 条件区域 2（可选）",
                en_label="④ Criteria range 2 (optional)",
                zh_hint="第 2 个条件要检查的区域；留空则只用条件 1",
                en_hint="Second condition range; leave empty for one condition",
                default="B:B",
                kind="range",
            ),
            ArgStep(
                key="criteria2",
                zh_label="⑤ 条件 2（可选）",
                en_label="⑤ Criterion 2 (optional)",
                zh_hint='对应条件 2 的值，如 ">5000"',
                en_hint='Second criterion, e.g. ">5000"',
                default='">5000"',
                kind="text",
            ),
        ]

    def build(self, **kwargs) -> str:
        cr1 = _auto_abs(kwargs["criteria_range1"].strip())
        c1 = kwargs["criteria1"].strip()
        parts = [f"COUNTIFS({cr1}, {c1}"]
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
            formula, [(1, pairs[0][1]), (3, pairs[1][1])]
        )
        cards += _range_size_card([range_ref for range_ref, _ in pairs], "COUNTIFS")
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        return cards + probe.criteria_cards(formula, bridge, pairs, "COUNTIFS") + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="条件区域大小不一致",
                    en_title="Range size mismatch",
                    zh_detail="COUNTIFS 所有条件区域的行列数必须完全相同。",
                    en_detail="All criteria ranges must have identical dimensions.",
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
