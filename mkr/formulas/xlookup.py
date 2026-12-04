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
        cards: list[Suggestion] = []
        try:
            lookup = str(args.get("lookup", "")).strip()
            lc = str(args.get("lookup_col", "")).strip()
            rc = str(args.get("return_col", "")).strip()
            nf = str(args.get("not_found", "")).strip()
            mm = str(args.get("match_mode", "")).strip()

            lc_info = probe.parse_ref(lc)
            rc_info = probe.parse_ref(rc)
            lc_finite = (
                lc_info["start_col"]
                and lc_info["start_row"] is not None
                and lc_info["end_row"] is not None
            )
            rc_finite = (
                rc_info["start_col"]
                and rc_info["start_row"] is not None
                and rc_info["end_row"] is not None
            )
            lc_whole = (
                lc_info["start_col"]
                and lc_info["start_row"] is None
                and lc_info["end_row"] is None
            )
            rc_whole = (
                rc_info["start_col"]
                and rc_info["start_row"] is None
                and rc_info["end_row"] is None
            )
            if lc_finite and rc_finite:
                lc_rows = lc_info["end_row"] - lc_info["start_row"] + 1
                rc_rows = rc_info["end_row"] - rc_info["start_row"] + 1
                if lc_rows != rc_rows:
                    new_rc = _with_row_span(
                        rc, lc_info["start_row"], lc_info["end_row"]
                    )
                    fix = probe.replace_arg(formula, 2, new_rc)
                    cards.append(
                        Suggestion(
                            zh_title="返回列与查找列行数不一致",
                            en_title="Return and lookup columns have different row counts",
                            zh_detail=(
                                f"查找列有 {lc_rows} 行，返回列有 {rc_rows} 行。"
                                "XLOOKUP 要求两个区域高度相同，否则会返回 #VALUE!。"
                            ),
                            en_detail=(
                                f"The lookup column has {lc_rows} rows but the return "
                                f"column has {rc_rows}. XLOOKUP requires equal heights."
                            ),
                            zh_fix=fix,
                            en_fix=fix,
                            zh_plan=(
                                f"以查找列为准，把返回列从 {rc} 改成 {new_rc}，"
                                "保留原列字母、工作表前缀和 $ 锁定方式。"
                            ),
                            en_plan=(
                                f"Resize {rc} to {new_rc}, matching the lookup column "
                                "while preserving its columns, sheet prefix, and $ style."
                            ),
                        )
                    )
            elif (lc_finite and rc_whole) or (lc_whole and rc_finite):
                cards.append(
                    Suggestion(
                        zh_title="返回列与查找列行数不一致",
                        en_title="Return and lookup columns have different row counts",
                        zh_detail=(
                            "一个区域使用整列，另一个使用有限行区域，实际行数可能不同。"
                            "请把两者改成相同的起止行，或都使用整列。"
                        ),
                        en_detail=(
                            "One range is a whole column and the other has finite rows. "
                            "Use the same start and end rows, or whole columns for both."
                        ),
                    )
                )

            quoted_nf = probe.quote_text_value(nf)
            if quoted_nf is not None:
                fix = probe.replace_arg(formula, 3, quoted_nf)
                cards.append(
                    Suggestion(
                        zh_title="未找到值是裸文本，需要加引号",
                        en_title="Quote the not-found text",
                        zh_detail=(
                            f"第 4 参数 {nf} 是文本，必须写成 {quoted_nf}；"
                            "不加引号时 Excel 会把它当作名称，可能出现 #NAME?。"
                        ),
                        en_detail=(
                            f"The fourth argument {nf} is text and must be written as "
                            f"{quoted_nf}; otherwise Excel treats it as a defined name."
                        ),
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan=f"只把未找到值 {nf} 改成 {quoted_nf}，其他参数不变。",
                        en_plan=f"Change only the not-found value to {quoted_nf}.",
                    )
                )

            compatibility = _index_match_compatibility(formula)
            if compatibility is not None:
                cards.append(
                    Suggestion(
                        zh_title="旧版 Excel 可改用 INDEX+MATCH",
                        en_title="Use INDEX+MATCH for older Excel versions",
                        zh_detail=(
                            "这是单列、精确匹配且未指定搜索方向的 XLOOKUP，可安全改写为 "
                            "INDEX+MATCH；未找到返回值也会原样保留。"
                        ),
                        en_detail=(
                            "This single-column exact lookup has no custom search direction, "
                            "so INDEX+MATCH is equivalent and preserves the not-found result."
                        ),
                        zh_fix=compatibility,
                        en_fix=compatibility,
                        zh_plan=(
                            "用 MATCH 找位置、INDEX 取返回值；有未找到值时用 ISNA 只处理 "
                            "#N/A，不掩盖其他错误。"
                        ),
                        en_plan=(
                            "MATCH locates the row and INDEX returns its value. An explicit "
                            "fallback uses ISNA so only #N/A is replaced."
                        ),
                    )
                )

            wildcard = "2" in mm or "通配" in mm or "WILD" in mm.upper()
            quoted_lookup = (
                len(lookup) >= 2 and lookup.startswith('"') and lookup.endswith('"')
            )
            if wildcard and lookup and "*" not in lookup and not quoted_lookup:
                wildcard_lookup = f'"*"&{lookup}&"*"'
                fix = probe.replace_arg(formula, 0, wildcard_lookup)
                cards.append(
                    Suggestion(
                        zh_title="通配符模式的查找值缺少 *",
                        en_title="Wildcard mode needs * in the lookup value",
                        zh_detail=(
                            "选择通配符匹配后，查找值本身还要包含 * 才会进行包含匹配。"
                            f"可改成 {wildcard_lookup}，查找包含该单元格内容的项目。"
                        ),
                        en_detail=(
                            "Wildcard mode still needs * in the lookup value. Use "
                            f"{wildcard_lookup} to find cells containing its value."
                        ),
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan=f"把查找值 {lookup} 改成 {wildcard_lookup}，其他参数不变。",
                        en_plan=(
                            f"Wrap lookup value {lookup} as {wildcard_lookup}; leave "
                            "the other arguments unchanged."
                        ),
                    )
                )

            if not (bridge and lookup and lc and rc):
                return cards + tips
            # Wildcard mode already tolerates partial matches — nothing to scan.
            if wildcard:
                return cards + tips

            missing = probe.value_in_range(bridge, lookup, lc)
            if missing is not True:
                return cards + tips

            # Repair the actual value/type mismatch before considering a wrong column.
            cards.extend(probe.value_shape_cards(formula, bridge, lookup, lc))

            lc_abs = probe.auto_abs(lc)
            rc_abs = probe.auto_abs(rc)
            info = probe.parse_ref(lc_abs)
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
            return cards + tips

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
            fix = _index_match_compatibility(formula)
            return [
                Suggestion(
                    zh_title="当前 Excel 版本不支持 XLOOKUP",
                    en_title="XLOOKUP not supported in this Excel version",
                    zh_detail=(
                        "需要 Office 2021 或 Microsoft 365。简单精确查找可直接改用 "
                        "INDEX+MATCH，并保留未找到返回值。"
                    ),
                    en_detail=(
                        "Needs Excel 2021 or 365. Eligible exact lookups can use "
                        "INDEX+MATCH while preserving the not-found result."
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan="改用 MATCH 定位、INDEX 返回结果；有回退值时仅接管 #N/A。",
                    en_plan="Use MATCH and INDEX; an explicit fallback handles only #N/A.",
                ),
            ]
        return super().diagnose(formula, error)


def _index_match_compatibility(formula: str) -> str | None:
    """Rewrite only simple vertical exact lookups, retaining an explicit fallback.

    An empty fourth argument is deliberately excluded: Excel distinguishes that
    placeholder from an omitted argument, so guessing would change its result.
    """
    parts = probe.split_args(formula)
    if not 3 <= len(parts) <= 5 or any(not part for part in parts[:3]):
        return None
    match_mode = parts[4] if len(parts) == 5 else ""
    if match_mode not in ("", "0"):
        return None
    if len(parts) >= 4 and not parts[3]:
        return None

    lookup_info = probe.parse_ref(parts[1])
    return_info = probe.parse_ref(parts[2])
    if not lookup_info["start_col"] or not return_info["start_col"]:
        return None
    if lookup_info["start_col"] != lookup_info["end_col"]:
        return None
    if return_info["start_col"] != return_info["end_col"]:
        return None
    finite_lookup = (
        lookup_info["start_row"] is not None and lookup_info["end_row"] is not None
    )
    finite_return = (
        return_info["start_row"] is not None and return_info["end_row"] is not None
    )
    if finite_lookup != finite_return:
        return None
    if finite_lookup and finite_return:
        lookup_rows = lookup_info["end_row"] - lookup_info["start_row"]
        return_rows = return_info["end_row"] - return_info["start_row"]
        if lookup_rows != return_rows:
            return None

    leading = "=" if formula.strip().startswith("=") else ""
    match = f"MATCH({parts[0]}, {parts[1]}, 0)"
    index = f"INDEX({parts[2]}, {match})"
    if len(parts) >= 4:
        return f"{leading}IF(ISNA({match}), {parts[3]}, {index})"
    return leading + index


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


def _with_row_span(ref: str, start_row: int, end_row: int) -> str:
    """Change only the row numbers, preserving prefix, columns, and $ anchors."""
    import re

    prefix, inner = probe.split_prefix(ref)
    start, end = inner.split(":", 1)
    start = re.sub(r"\d+", str(start_row), start, count=1)
    end = re.sub(r"\d+", str(end_row), end, count=1)
    return f"{prefix}{start}:{end}"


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
