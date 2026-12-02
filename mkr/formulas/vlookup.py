"""VLOOKUP — look up a value in a table's first column, return from another column."""
from __future__ import annotations

from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _looks_like_range,
    _not_empty,
    register,
)


@register("VLOOKUP")
class VLookup(FormulaBase):
    name = "VLOOKUP"
    zh_name = "VLOOKUP 条件查找"
    en_name = "VLOOKUP — Lookup by condition"
    zh_desc = "在查找表第一列中搜索一个值，返回同一行指定列的内容。"
    en_desc = "Searches for a value in the first column of a table and returns a value from a specified column."
    zh_tips = [
        "查找表第一列必须包含要搜索的值",
        "返回列索引从 1 开始（第 1 列 = 查找列本身）",
        "常用精确匹配 (FALSE)，需要近似匹配时查找列必须先排序",
        "建议给查找表加 $ 绝对引用，防止公式下拉错位",
    ]
    en_tips = [
        "The first column of the table must contain the lookup key",
        "Column index is 1-based (1 = the leftmost column of the table)",
        "Use exact match (FALSE) most of the time; approximate match needs the lookup column sorted ascending",
        "Add $ to the table range so copying the formula down doesn't shift it",
    ]
    zh_syntax = "VLOOKUP(查找值, 查找表, 返回列索引, 匹配方式)"
    en_syntax = "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])"
    zh_example = "=VLOOKUP(A2, $D:$F, 3, FALSE)"
    en_example = "=VLOOKUP(A2, $D:$F, 3, FALSE)"

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="lookup",
                zh_label="② 查找值",
                en_label="② Lookup value",
                zh_hint="要在查找表第一列中搜索的值（单元格引用或加引号的文本）",
                en_hint="Value to search for in the first column (cell reference or quoted text)",
                default="A2",
                kind="cell",
                validator=_not_empty,
            ),
            ArgStep(
                key="table",
                zh_label="③ 查找表区域",
                en_label="③ Table range",
                zh_hint="包含查找列 + 返回列的完整区域，第一列必须是搜索键列",
                en_hint="Full range containing both lookup column and return column; first column must be the key",
                default="$D:$F",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="col_index",
                zh_label="④ 返回列索引",
                en_label="④ Return column index",
                zh_hint="查找表内第几列返回（从 1 开始，不得超过区域列数）",
                en_hint="Which column inside the table to return (1-based; must not exceed total columns)",
                default="3",
                kind="number",
                validator=lambda v: (
                    None if (v.strip().isdigit() and int(v.strip()) >= 1)
                    else "请输入 ≥ 1 的整数 / Enter an integer ≥ 1"
                ),
            ),
            ArgStep(
                key="match_mode",
                zh_label="⑤ 匹配方式",
                en_label="⑤ Match mode",
                zh_hint="精确匹配 (FALSE/0) 最常用；近似匹配 (TRUE/1) 需要查找列排序",
                en_hint="Exact match (FALSE/0) is default; approximate (TRUE/1) requires sorted lookup column",
                default="FALSE",
                kind="choice",
                choices=[
                    ("精确匹配 (FALSE)", "Exact match (FALSE)"),
                    ("近似匹配 (TRUE)", "Approximate match (TRUE)"),
                ],
                validator=_not_empty,
            ),
        ]

    def build(self, **kwargs) -> str:
        lookup = kwargs["lookup"].strip()
        table = kwargs["table"].strip()
        col = kwargs["col_index"].strip()
        match = kwargs["match_mode"].strip().upper()
        # normalize choice text → TRUE / FALSE
        if "FALSE" in match or "EXACT" in match.upper():
            match = "FALSE"
        elif "TRUE" in match or "APPROX" in match.upper():
            match = "TRUE"
        # auto-absolute the table range (user sees this in wizard toggle too)
        # keep existing $ signs, just make sure columns are anchored
        table = _auto_absolute(table)
        return f"VLOOKUP({lookup}, {table}, {col}, {match})"

    def diagnose(self, formula: str, error: str | None) -> list[Suggestion]:
        if error is None:
            return []

        def _parse() -> tuple[str, str, str, str]:
            """Pull the 4 args out of 'VLOOKUP(L, T, I, M)' — tolerant of nesting."""
            # strip leading '=' and extract VLOOKUP(...) args by comma depth
            body = formula.lstrip("=").strip()
            if not body.upper().startswith("VLOOKUP("):
                return ("", "", "", "")
            inner = body[body.find("(") + 1 : body.rfind(")")]
            args, cur, depth = [], "", 0
            for c in inner + ",":
                if c in "([{":
                    depth += 1
                elif c in ")]}":
                    depth -= 1
                if c == "," and depth == 0:
                    args.append(cur.strip())
                    cur = ""
                else:
                    cur += c
            while len(args) < 4:
                args.append("")
            return tuple(args[:4])

        L, T, idx, M = _parse()

        def _plan_zh(action: str, extra: str = "") -> str:
            base = f"用 {L or '查找值'} 作为查找对象，去 {T or '查找表'} 的第一列里找"
            ret = f"，找到后返回该行第 {idx} 列的值" if idx else ""
            return f"{base}{ret}{extra}"

        def _plan_en(action: str, extra: str = "") -> str:
            base = (
                f"Use {L or 'lookup value'} to search the first column of "
                f"{T or 'table'}"
            )
            ret = f", return column {idx} of the same row" if idx else ""
            return f"{base}{ret}{extra}"

        if error == "#N/A":
            suggestions: list[Suggestion] = [
                Suggestion(
                    zh_title="第一列里找不到和查找值匹配的行",
                    en_title="No matching row in the first column of the table",
                    zh_detail=f"检查查找值 {L} 的拼写 / 大小写，以及查找表 {T} 是否选对了。",
                    en_detail=f"Double-check {L} spelling/case and whether {T} covers the right range.",
                    zh_plan=_plan_zh("检查", ""),
                    en_plan=_plan_en("Check", ""),
                ),
            ]
            # Wildcard fix — wrap lookup with "*"&...&"*"
            if L and not L.startswith('"*"&'):
                fix_l = f'"*"&{L}&"*"'
                fix = f"VLOOKUP({fix_l}, {T}, {idx}, FALSE)"
                zh_plan = (
                    f"用 '*'&{L}&'*' 作为查找对象（包含 {L} 的任意文本），"
                    f"去 {T} 的第一列找，返回该行第 {idx} 列，精确匹配。"
                )
                en_plan = (
                    f"Use '*'&{L}&'*' to match any text containing {L}; "
                    f"search {T}'s first column and return column {idx}."
                )
                suggestions.append(
                    Suggestion(
                        zh_title="用通配符模糊匹配（宽松匹配）",
                        en_title="Wildcard fuzzy match",
                        zh_detail=f"把查找值 {L} 前后各加 *，相当于 Excel 里搜 '…包含…'。",
                        en_detail=f"Wrap {L} with * on both sides to match '…contains…'.",
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan=zh_plan,
                        en_plan=en_plan,
                    )
                )
            # IFERROR wrapper
            fix_iferr = f"IFERROR({formula}, \"\")"
            suggestions.append(
                Suggestion(
                    zh_title="套 IFERROR 容错（找不到时显示空白）",
                    en_title="Wrap with IFERROR for graceful fallback",
                    zh_detail="找不到时返回空白或指定文本，避免 #N/A 炸眼睛。",
                    en_detail="Show blank / friendly text instead of #N/A.",
                    zh_fix=fix_iferr,
                    en_fix=fix_iferr,
                    zh_plan=f"保留原公式不变，外面套一层 IFERROR：用 {L} 查 {T} 返 {idx}，如果出错就显示空白。",
                    en_plan="Keep the original VLOOKUP; if it returns #N/A, show blank instead.",
                )
            )
            return suggestions
        if error == "#REF!":
            return [
                Suggestion(
                    zh_title="返回列索引超出了查找表的列数",
                    en_title="Column index out of range",
                    zh_detail=f"查找表 {T} 如果只有 3 列，索引 {idx} 就越界了。把索引改小。",
                    en_detail=f"Table {T} has fewer than {idx} columns — lower the index number.",
                    zh_plan=f"把「返回第几列」从 {idx} 改成一个不超过查找表 {T} 总列数的数字。",
                    en_plan=(
                        f"Change the return-column index from {idx} "
                        f"to ≤ the number of columns in {T}."
                    ),
                ),
            ]
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="参数类型不对（返回列索引必须是数字，匹配方式必须是 TRUE/FALSE）",
                    en_title="Argument type mismatch",
                    zh_detail=f"当前参数：查找={L}, 表={T}, 索引={idx}, 匹配={M}。",
                    en_detail=f"Current args: lookup={L}, table={T}, index={idx}, match={M}.",
                ),
            ]
        return super().diagnose(formula, error)


def _auto_absolute(range_str: str) -> str:
    """Add $ before column letters of the first segment in each half of A1:B3, keeping existing $."""
    range_str = range_str.strip()
    if not range_str or ":" not in range_str:
        return _anchor_one(range_str)
    a, b = range_str.split(":", 1)
    return f"{_anchor_one(a)}:{_anchor_one(b)}"


def _anchor_one(cell: str) -> str:
    """Anchor column letters in an A1-style cell ref; preserve existing $ and row anchors."""
    import re

    # strip sheet prefix for processing
    if "!" in cell:
        sheet, ref = cell.rsplit("!", 1)
        return f"{sheet}!{_anchor_one(ref)}"

    m = re.match(r"^(\$?)([A-Z]+)(\$?)(\d+)$", cell)
    if not m:
        # Whole-column reference picked by dragging the headers, e.g. "B"
        # from "B:D" — anchor the column so it never shifts when copied.
        m_col = re.match(r"^(\$?)([A-Z]+)$", cell)
        if m_col:
            return f"${m_col.group(2)}"
        return cell  # leave as-is if it's not A1 style (e.g. a text literal)
    col_dollar, letters, row_dollar, digits = m.groups()
    col_dollar = "$"  # always anchor column
    return f"{col_dollar}{letters}{row_dollar}{digits}"
