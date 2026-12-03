"""XLOOKUP — modern VLOOKUP/HLOOKUP replacement, can return rows/columns."""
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


@register("XLOOKUP")
class XLookup(FormulaBase):
    name = "XLOOKUP"
    zh_name = "XLOOKUP 新式查找（Office 365 / 2021）"
    en_name = "XLOOKUP — Modern lookup (Office 365 / 2021)"
    zh_desc = "比 VLOOKUP 更强大：可从左/右查找、支持返回整行/整列、找不到时直接回退值。"
    en_desc = (
        "A more flexible VLOOKUP replacement: leftward lookups, returns "
        "entire rows/columns, built-in not-found fallback."
    )
    zh_tips = [
        "Excel 2019 及更早版本没有 XLOOKUP，请改用 INDEX+MATCH",
        "查找列和返回列可以在任何位置（不限于查找列右边）",
        "找不到值时用第 4 参数指定回退值（如 \"未找到\"）",
        "需要返回多列时，返回区域填多列区域即可溢出",
    ]
    en_tips = [
        "XLOOKUP needs Excel 2021 / 365; older versions use INDEX+MATCH",
        "Lookup column and return column can be in any order",
        "4th parameter: value to show when not found",
        "Multi-column spill when return array has multiple columns",
    ]
    zh_syntax = "XLOOKUP(查找值, 查找列, 返回列, [未找到值], [匹配方式], [搜索方式])"
    en_syntax = "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])"
    zh_example = '=XLOOKUP(A2, $D:$D, $F:$F, "未找到")'
    en_example = '=XLOOKUP(A2, $D:$D, $F:$F, "Not found")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="lookup",
                zh_label="② 查找值",
                en_label="② Lookup value",
                zh_hint="要在查找列中搜索的值（单元格引用或加引号的文本）",
                en_hint="Value to search for in the lookup column",
                default="A2",
                kind="cell",
                validator=_not_empty,
            ),
            ArgStep(
                key="lookup_col",
                zh_label="③ 查找列（单列）",
                en_label="③ Lookup column (single column)",
                zh_hint="包含搜索键的那一列（整列或区域）",
                en_hint="The column containing the search key",
                default="$D:$D",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="return_col",
                zh_label="④ 返回列",
                en_label="④ Return column(s)",
                zh_hint="找到后要返回的那一列（可以是查找列的左边或右边）",
                en_hint="Column(s) to return; can be to the left of the lookup column",
                default="$F:$F",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="not_found",
                zh_label="⑤ 未找到时显示",
                en_label="⑤ Value when not found",
                zh_hint='留空则返回 #N/A；可填 "未找到"、空白 "" 等',
                en_hint='Leave empty for #N/A; try "Not found" or ""',
                default='""',
                kind="text",
            ),
            ArgStep(
                key="match_mode",
                zh_label="⑥ 匹配方式",
                en_label="⑥ Match mode",
                zh_hint="0=精确匹配（默认）；-1=精确或下一个更小；1=精确或下一个更大；2=通配符",
                en_hint="0=exact (default); -1=exact or next smaller; 1=exact or next larger; 2=wildcard",
                default="0",
                kind="choice",
                choices=[
                    ("精确匹配 (0)", "Exact match (0)"),
                    ("精确或下一个更小 (-1)", "Exact or next smaller (-1)"),
                    ("精确或下一个更大 (1)", "Exact or next larger (1)"),
                    ("通配符 (2)", "Wildcard (2)"),
                ],
            ),
        ]

    def build(self, **kwargs) -> str:
        lookup = kwargs["lookup"].strip()
        lc = _auto_abs(kwargs["lookup_col"].strip())
        rc = _auto_abs(kwargs["return_col"].strip())
        nf = kwargs["not_found"].strip()
        mm = kwargs["match_mode"].strip()
        # normalize match mode
        mm_clean = "0"
        if "-1" in mm:
            mm_clean = "-1"
        elif "1" in mm and "-" not in mm:
            mm_clean = "1"
        elif "2" in mm or "WILD" in mm.upper() or "通配" in mm:
            mm_clean = "2"
        if nf in ("", '""'):
            return f"XLOOKUP({lookup}, {lc}, {rc}, , {mm_clean})"
        return f"XLOOKUP({lookup}, {lc}, {rc}, {nf}, {mm_clean})"

    def suggest(self, formula: str, *, bridge=None, **args) -> list[Suggestion]:
        tips = super().suggest(formula, bridge=bridge, **args)
        try:
            lookup = str(args.get("lookup", "")).strip()
            lc = str(args.get("lookup_col", "")).strip()
            rc = str(args.get("return_col", "")).strip()
            nf = str(args.get("not_found", "")).strip()
            mm = str(args.get("match_mode", "")).strip()
            if not (bridge and lookup and lc and rc):
                return tips
            # Wildcard mode already tolerates partial matches — nothing to fix.
            if "2" in mm or "通配" in mm or "WILD" in mm.upper():
                return tips

            missing = probe.value_in_range(bridge, lookup, lc)
            if missing is not True:
                return tips

            lc_abs = probe.auto_abs(lc)
            rc_abs = probe.auto_abs(rc)
            info = probe.parse_ref(lc_abs)
            cards: list[Suggestion] = []
            value = probe.resolve_value(bridge, lookup)
            cand = (
                probe.prefer_candidate(probe.find_columns(bridge, value), info)
                if value is not None
                else None
            )

            if cand is not None:
                if probe.same_place(cand, info):
                    new_lc = probe.single_col_ref(lc_abs, cand["col_letter"])
                    new_rc = rc_abs
                else:
                    # Whole-column arrays are all 1,048,576 rows, so both the
                    # lookup and return arrays can move to the candidate sheet.
                    col = cand["col_letter"]
                    new_lc = probe.compose_ref(
                        cand.get("workbook", ""), cand["sheet"], f"${col}:${col}", info
                    )
                    inner_rc = probe.split_prefix(rc_abs)[1]
                    new_rc = probe.compose_ref(
                        cand.get("workbook", ""), cand["sheet"], inner_rc, info
                    )
                fix = _assemble(lookup, new_lc, new_rc, nf, mm)
                cards.append(
                    Suggestion(
                        zh_title=(
                            f"🔍 查找值在 {cand['sheet']} 的 {cand['col_letter']} 列，"
                            f"不在查找列里"
                        ),
                        en_title=(
                            f"🔍 Lookup value lives in column {cand['col_letter']} "
                            f"of {cand['sheet']}"
                        ),
                        zh_detail=(
                            f"直接扫 Excel：{probe.candidate_location(cand)}里能找到查找值，"
                            f"但当前查找列 {lc} 里没有。"
                        ),
                        en_detail=(
                            f"Excel-wide scan finds the value in "
                            f"{probe.candidate_location(cand)}, not in {lc}."
                        ),
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan=(
                            f"把查找列从 {lc_abs} 换成 {new_lc}，返回列保持 {new_rc}，"
                            "其他参数不变。"
                        ),
                        en_plan=(
                            f"Point lookup_array to {new_lc} instead of {lc_abs}; "
                            f"keep return_array as {new_rc}."
                        ),
                    )
                )

            # Fallback: show a friendly text instead of #N/A.
            if nf in ("", '""'):
                nf_fix = _assemble(lookup, lc_abs, rc_abs, '"未找到"', mm)
                cards.append(
                    Suggestion(
                        zh_title="加「未找到」回退值",
                        en_title="Add an if-not-found fallback",
                        zh_detail="XLOOKUP 第 4 参数可以指定找不到时显示的内容，避免出现 #N/A。",
                        en_detail="XLOOKUP's 4th argument shows friendly text instead of #N/A.",
                        zh_fix=nf_fix,
                        en_fix=nf_fix,
                        zh_plan='填入未找到值 "未找到"：找到时正常返回，找不到时显示「未找到」。',
                        en_plan='Set if_not_found to "未找到" (not found).',
                    )
                )
            return cards + tips
        except Exception:
            return tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error is None:
            return []
        if error == "#N/A":
            return [
                Suggestion(
                    zh_title="查找值在查找列里不存在",
                    en_title="Lookup value not found",
                    zh_detail="① 检查拼写 / ② 是否应该用近似匹配 / ③ 加未找到回退值",
                    en_detail="① Spelling / ② Try approximate match / ③ Add if-not-found value",
                ),
            ]
        if error == "#NAME?":
            return [
                Suggestion(
                    zh_title="当前 Excel 版本不支持 XLOOKUP",
                    en_title="XLOOKUP not supported in this Excel version",
                    zh_detail="需要 Office 2021 或 Microsoft 365。旧版本请改用 INDEX+MATCH 组合。",
                    en_detail="Needs Excel 2021 or 365. Use INDEX+MATCH on older Excel.",
                ),
            ]
        return super().diagnose(formula, error)


def _assemble(lookup: str, lc: str, rc: str, nf: str, mm: str) -> str:
    """Rebuild an XLOOKUP body from parts, normalizing the match mode."""
    mm_clean = "0"
    if "-1" in mm:
        mm_clean = "-1"
    elif "1" in mm and "-" not in mm:
        mm_clean = "1"
    elif "2" in mm or "WILD" in mm.upper() or "通配" in mm:
        mm_clean = "2"
    if nf in ("", '""'):
        return f"XLOOKUP({lookup}, {lc}, {rc}, , {mm_clean})"
    return f"XLOOKUP({lookup}, {lc}, {rc}, {nf}, {mm_clean})"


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
