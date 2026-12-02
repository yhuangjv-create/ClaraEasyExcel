"""INDEX + MATCH — flexible two-way lookup, works on any Excel version."""
from __future__ import annotations

from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _looks_like_range,
    _not_empty,
    register,
)


@register("INDEX_MATCH")
class IndexMatch(FormulaBase):
    name = "INDEX+MATCH"
    zh_name = "INDEX+MATCH 两维查找（万能组合）"
    en_name = "INDEX+MATCH — Two-way flexible lookup"
    zh_desc = "用 MATCH 找位置，用 INDEX 取值。比 VLOOKUP 更灵活，查找列可以在返回列的左边，也能做列/行双向查找。"
    en_desc = (
        "MATCH finds the position, INDEX retrieves the value. More flexible "
        "than VLOOKUP — lookup column can be anywhere; supports 2D lookups."
    )
    zh_tips = [
        "MATCH 的第 3 参数：0=精确匹配（最常用）",
        "查找数据时，MATCH 的查找列和 INDEX 的返回列必须在同一行/列",
        "需要跨表时区域前加工作表名如 Sheet2!$D:$D",
        "找不到时返回 #N/A，套 IFERROR 容错",
    ]
    en_tips = [
        "MATCH third arg: 0 = exact match (default)",
        "The lookup column and return column must be aligned by rows",
        "Use IFERROR if #N/A appears when not found",
        "Works on every Excel version — no XLOOKUP needed",
    ]
    zh_syntax = "INDEX(返回列/区域, MATCH(查找值, 查找列, 0))"
    en_syntax = "INDEX(return_column, MATCH(lookup_value, lookup_column, 0))"
    zh_example = "=INDEX($F:$F, MATCH(A2, $D:$D, 0))"
    en_example = "=INDEX($F:$F, MATCH(A2, $D:$D, 0))"

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="lookup",
                zh_label="② 查找值",
                en_label="② Lookup value",
                zh_hint="要在查找列中搜索的值（单元格引用）",
                en_hint="Value to search for in the lookup column",
                default="A2",
                kind="cell",
                validator=_not_empty,
            ),
            ArgStep(
                key="lookup_col",
                zh_label="③ 查找列（单列）",
                en_label="③ Lookup column",
                zh_hint="包含搜索键的那一列",
                en_hint="Column containing the search key",
                default="$D:$D",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="return_col",
                zh_label="④ 返回列",
                en_label="④ Return column",
                zh_hint="找到后要取值的那一列（可以在查找列左边或右边）",
                en_hint="Column to return; can be on either side of the lookup column",
                default="$F:$F",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="match_type",
                zh_label="⑤ 匹配方式",
                en_label="⑤ Match type",
                zh_hint="0=精确匹配（最常用）；1=近似（需升序）；-1=近似（需降序）",
                en_hint="0=exact (default); 1=approx ascending; -1=approx descending",
                default="0",
                kind="choice",
                choices=[
                    ("精确匹配 (0)", "Exact match (0)"),
                    ("近似升序 (1)", "Approximate ascending (1)"),
                    ("近似降序 (-1)", "Approximate descending (-1)"),
                ],
            ),
        ]

    def build(self, **kwargs) -> str:
        lookup = kwargs["lookup"].strip()
        lc = _auto_abs(kwargs["lookup_col"].strip())
        rc = _auto_abs(kwargs["return_col"].strip())
        mt = kwargs["match_type"].strip()
        # normalize match type
        if "-1" in mt and "0" not in mt:
            mt_clean = "-1"
        elif "1" in mt and "0" not in mt and "-" not in mt:
            mt_clean = "1"
        else:
            mt_clean = "0"
        return f"INDEX({rc}, MATCH({lookup}, {lc}, {mt_clean}))"

    def diagnose(self, formula: str, error: str | None) -> list[Suggestion]:
        if error == "#N/A":
            return [
                Suggestion(
                    zh_title="MATCH 找不到查找值",
                    en_title="MATCH could not find the lookup value",
                    zh_detail="检查拼写 / 查找列是否选对 / 改用 IFERROR 套一层",
                    en_detail="Check spelling / wrong lookup column / wrap with IFERROR",
                ),
            ]
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="MATCH 查找列大小与返回列不对齐",
                    en_title="Range alignment issue",
                    zh_detail="MATCH 的查找列和 INDEX 的返回列应该覆盖同一行范围。",
                    en_detail="MATCH lookup column and INDEX return column should cover the same rows.",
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
