"""INDEX + MATCH — flexible two-way lookup, works on any Excel version."""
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

    def suggest(self, formula: str, *, bridge=None, **args) -> list[Suggestion]:
        tips = super().suggest(formula, bridge=bridge, **args)
        cards: list[Suggestion] = []
        try:
            index_args = probe.split_args(formula)
            match_index = next(
                (
                    index
                    for index, arg in enumerate(index_args)
                    if arg.upper().startswith("MATCH(")
                ),
                -1,
            )
            match_expr = index_args[match_index] if match_index >= 0 else ""
            match_args = probe.split_args(match_expr) if match_expr else []
            if len(match_args) == 2 or (
                len(match_args) == 3 and not match_args[2]
            ):
                closing = match_expr.rfind(")")
                if closing >= 0:
                    prefix = match_expr[:closing].rstrip()
                    separator = "" if prefix.endswith(",") else ","
                    fixed_match = f"{prefix}{separator} 0)"
                    fix = formula.replace(match_expr, fixed_match, 1)
                    cards.append(
                        Suggestion(
                            zh_title="MATCH 缺少第 3 参数（匹配方式）",
                            en_title="MATCH is missing its match_type argument",
                            zh_detail=(
                                "省略第 3 参数时，MATCH 默认使用近似匹配。"
                                "数据没有按顺序排序时，可能返回错误的位置；"
                                "精确查找应明确填 0。"
                            ),
                            en_detail=(
                                "Without the third argument, MATCH defaults to approximate "
                                "match and can return the wrong position on unsorted data. "
                                "Use 0 for an exact match."
                            ),
                            zh_fix=fix,
                            en_fix=fix,
                            zh_plan="在 MATCH 末尾补上 , 0，改为精确匹配，其他参数不变。",
                            en_plan="Append , 0 to MATCH for exact matching; change nothing else.",
                        )
                    )

            if index_args and len(match_args) >= 2:
                return_info = probe.parse_ref(index_args[0])
                lookup_info = probe.parse_ref(match_args[1])
                return_finite = (
                    return_info["start_col"]
                    and return_info["start_row"] is not None
                    and return_info["end_row"] is not None
                )
                lookup_finite = (
                    lookup_info["start_col"]
                    and lookup_info["start_row"] is not None
                    and lookup_info["end_row"] is not None
                )
                if return_finite and lookup_finite:
                    return_rows = (
                        return_info["end_row"] - return_info["start_row"] + 1
                    )
                    lookup_rows = (
                        lookup_info["end_row"] - lookup_info["start_row"] + 1
                    )
                    if return_rows != lookup_rows:
                        cards.append(
                            Suggestion(
                                zh_title="两个区域行数不一致，会返回错位的行",
                                en_title="The ranges have different row counts",
                                zh_detail=(
                                    f"INDEX 返回区域有 {return_rows} 行，MATCH 查找区域有 "
                                    f"{lookup_rows} 行。MATCH 找到的位置会套用到不同的行范围，"
                                    "可能返回错位的结果；请让两个区域覆盖相同的行。"
                                ),
                                en_detail=(
                                    f"INDEX has {return_rows} rows but MATCH has {lookup_rows}. "
                                    "The position returned by MATCH can therefore select the "
                                    "wrong row. Make both ranges cover the same rows."
                                ),
                            )
                        )

            lookup = str(
                args.get("lookup") or (match_args[0] if len(match_args) >= 2 else "")
            ).strip()
            lc = str(
                args.get("lookup_col") or (match_args[1] if len(match_args) >= 2 else "")
            ).strip()
            rc = str(args.get("return_col") or (index_args[0] if index_args else "")).strip()
            mt = str(
                args.get("match_type")
                or (match_args[2] if len(match_args) >= 3 else "")
            ).strip()
            if match_index < 0 or not (bridge and lookup and lc and rc):
                return cards + tips
            # Approximate MATCH (-1/1) does not require an exact hit.
            if ("-1" in mt) or ("1" in mt and "0" not in mt and "-" not in mt):
                return cards + tips

            missing = probe.value_in_range(bridge, lookup, lc)
            if missing is not True:
                return cards + tips

            # lookup_path targets MATCH's first argument, not INDEX's return array.
            cards.extend(
                probe.value_shape_cards(
                    formula,
                    bridge,
                    lookup,
                    lc,
                    lookup_path=(match_index, 0),
                )
            )

            lc_abs = probe.auto_abs(lc)
            rc_abs = probe.auto_abs(rc)
            info = probe.parse_ref(lc_abs)
            value = probe.resolve_value(bridge, lookup)
            cand = (
                probe.prefer_candidate(probe.find_columns(bridge, value), info)
                if value is not None
                else None
            )
            if cand is None:
                return cards + tips

            col = cand["col_letter"]
            if probe.same_place(cand, info):
                new_lc = probe.single_col_ref(lc_abs, col)
                new_rc = rc_abs
            else:
                new_lc = probe.compose_ref(
                    cand.get("workbook", ""), cand["sheet"], f"${col}:${col}", info
                )
                inner_rc = probe.split_prefix(rc_abs)[1]
                new_rc = probe.compose_ref(
                    cand.get("workbook", ""), cand["sheet"], inner_rc, info
                )

            fix = f"INDEX({new_rc}, MATCH({lookup}, {new_lc}, 0))"
            card = Suggestion(
                zh_title=(
                    f"🔍 查找值在 {cand['sheet']} 的 {col} 列，不在查找列里"
                ),
                en_title=(
                    f"🔍 Lookup value lives in column {col} of {cand['sheet']}"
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
                    f"把 MATCH 的查找列从 {lc_abs} 换成 {new_lc}，INDEX 返回列保持 "
                    f"{new_rc}，匹配方式仍为精确匹配。"
                ),
                en_plan=(
                    f"Point MATCH to {new_lc} instead of {lc_abs}; keep INDEX "
                    f"returning {new_rc} with exact match."
                ),
            )
            cards.append(card)
            return cards + tips
        except Exception:
            return cards + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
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
