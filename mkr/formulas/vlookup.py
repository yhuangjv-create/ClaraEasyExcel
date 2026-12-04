"""VLOOKUP — look up a value in a table's first column, return from another column."""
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

    def suggest(self, formula: str, *, bridge=None, **args) -> list[Suggestion]:
        """Pre-write hints — VLOOKUP-specific pitfalls that Excel silently tolerates.

        Can proactively check Excel to see whether the lookup value actually
        exists in the lookup column (avoiding #N/A before writing), and still
        flags static shape issues like approximate-match, cross-file refs etc.
        """
        parts = probe.split_args(formula)
        L = str(args.get("lookup") or (parts[0] if parts else "")).strip()
        T = str(args.get("table") or (parts[1] if len(parts) > 1 else "")).strip()
        idx = str(args.get("col_index") or (parts[2] if len(parts) > 2 else "")).strip()
        match_value = args.get("match_mode")
        if not str(match_value or "").strip() and len(parts) > 3:
            match_value = parts[3]
        match_raw = str(match_value or "").strip().upper()
        is_approx = "TRUE" in match_raw or "APPROX" in match_raw or "1" == match_raw
        idx_num = int(idx) if idx.isdigit() else None

        tips = self._structure_cards(formula, T, idx)

        # ① 近似匹配必须先排序
        if is_approx and T:
            tips.append(
                Suggestion(
                    zh_title="⚠️ 用了近似匹配 — 查找列必须先排序",
                    en_title="⚠️ Approximate match — first column MUST be sorted",
                    zh_detail=(
                        "近似匹配（TRUE/1）依赖查找列升序排列才能返回正确结果；"
                        "如果没排序，返回值看起来对但本质是错的。"
                        "建议改回精确匹配（FALSE）或先给查找列排个序。"
                    ),
                    en_detail=(
                        "Approximate match (TRUE/1) relies on an ascendingly sorted "
                        "first column. Unsorted → silently wrong results. "
                        "Switch to exact (FALSE) or sort the column first."
                    ),
                    zh_fix=formula.replace(", TRUE)", ", FALSE)").replace(",1)", ",0)"),
                    en_fix=formula.replace(", TRUE)", ", FALSE)").replace(",1)", ",0)"),
                    zh_plan=(
                        f"保留原公式结构不变，把最后一个参数从 TRUE 改成 FALSE，"
                        f"让 Excel 对 {L} 在 {T} 里做精确查找，不会受排序影响。"
                    ),
                    en_plan=(
                        f"Keep everything the same, change the last arg from TRUE "
                        f"to FALSE so Excel does an exact search for {L} in {T}."
                    ),
                )
            )

        # ② 返回列索引 = 查找列自身
        if idx_num is not None and idx_num == 1 and T:
            tips.append(
                Suggestion(
                    zh_title="返回列索引等于 1 — 返回的就是查找列本身",
                    en_title="Return index = 1 — returning the lookup column itself",
                    zh_detail=(
                        f"VLOOKUP 会返回查找表 {T} 里第 1 列的值，"
                        f"但查找列本身就是第 1 列，等于把 {L} 又抄了一遍。"
                        f"检查一下是不是应该返回别的列（比如金额、名称）。"
                    ),
                    en_detail=(
                        f"The formula returns column 1 of {T}, which is the lookup "
                        f"column itself — you'd get the same value as {L}. "
                        f"Check whether another column (amount, name...) was intended."
                    ),
                )
            )

        # ③ 跨文件引用
        if "[" in (T or "") and "]" in (T or ""):
            tips.append(
                Suggestion(
                    zh_title="🔗 查找表来自另一个 Excel 文件",
                    en_title="🔗 Lookup table lives in another Excel file",
                    zh_detail=(
                        "跨文件引用需要源文件保持打开才能正常工作；"
                        "如果是网络位置或容易关闭的临时文件，建议把查找表复制到当前文件。"
                    ),
                    en_detail=(
                        "Cross-file refs break if the source file is closed. "
                        "Consider copying the lookup table into this workbook."
                    ),
                )
            )

        # ④ 主动用 Excel 模拟一次精确匹配 — 提前预判 #N/A
        #    只在精确匹配（不是近似）且 bridge 可用时才查，避免误导用户
        if bridge is not None and not is_approx and L and T:
            missing = self._check_lookup_exists(bridge, L, T)
            if missing is True:
                # 先修数据形态（空格、数字/文本类型），再考虑查找范围选错。
                tips.extend(probe.value_shape_cards(formula, bridge, L, T))

                # 找不到 → 尝试全工作簿搜候选位置
                candidate_fix = self._build_candidate_fix(
                    bridge, L, T, idx, idx_num
                )
                if candidate_fix is not None:
                    tips.append(candidate_fix)

                # 兜底 IFERROR：无论候选列方案是否可用，都给一张容错卡
                tips.append(
                    Suggestion(
                        zh_title="套 IFERROR 容错（找不到时显示空白）",
                        en_title="Wrap with IFERROR for graceful fallback",
                        zh_detail=(
                            f"Excel 直接查：用 {L} 在 {T} 的第一列里搜没有精确匹配行。"
                            f"写入后会返回 #N/A。套一层 IFERROR 就显示空白。"
                        ),
                        en_detail=(
                            f"Direct Excel probe: no exact match for {L} in the first column of "
                            f"{T}. Write would produce #N/A; wrapping with IFERROR shows blank."
                        ),
                        zh_fix=f"IFERROR({formula}, \"\")",
                        en_fix=f"IFERROR({formula}, \"\")",
                        zh_plan=(
                            f"保留原公式不变，外面套一层 IFERROR：用 {L} 查 {T} 返 {idx}，"
                            f"如果找不到就显示空白，不会出现 #N/A。"
                        ),
                        en_plan=(
                            f"Keep the original VLOOKUP; wrap with IFERROR so that if "
                            f"{L} is not found in {T}, the cell shows blank instead of #N/A."
                        ),
                    )
                )

                # 通配符 fix：只有原 lookup 还不是通配模式时才再给，
                # 否则套两次 "*"&...&"*" 是无效的。
                if not L.startswith('"*"&'):
                    fix_wc = (
                        f"VLOOKUP(\"*\"&{L}&\"*\", {T}, {idx if idx else '1'}, FALSE)"
                    )
                    tips.append(
                        Suggestion(
                            zh_title="改用通配符模糊匹配（宽松匹配）",
                            en_title="Use wildcard fuzzy match",
                            zh_detail=(
                                f"把查找值 {L} 前后各加 *，相当于 Excel 里搜 '…包含…'。"
                                f"适用于查找值里有多余空格、前后缀等场景。"
                            ),
                            en_detail=(
                                f"Wrap {L} with * on both sides to match any text containing it. "
                                f"Useful when the exact value has extra whitespace or affixes."
                            ),
                            zh_fix=fix_wc,
                            en_fix=fix_wc,
                            zh_plan=(
                                f"把查找参数改成 '*'&{L}&'*' — 包含 {L} 任意子串的行都算匹配；"
                                f"去 {T} 里找，返回第 {idx} 列。"
                            ),
                            en_plan=(
                                f"Change the lookup arg to '*'&{L}&'*' — any row containing "
                                f"{L} as a substring counts as a match; search {T}, return column {idx}."
                            ),
                        )
                    )
            elif missing is False:
                # 精确匹配能找到 → 没问题
                pass
            # missing is None → bridge 查不到，忽略这条检查（不误导）

        return tips

    def _structure_cards(
        self, formula: str, table_ref: str, idx_raw: str, *, check_match: bool = True
    ) -> list[Suggestion]:
        """Static VLOOKUP argument checks, shared by pre- and post-write diagnostics."""
        cards: list[Suggestion] = []
        body = formula.strip().lstrip("=")
        if not body.upper().startswith("VLOOKUP("):
            return cards
        parts = probe.split_args(body)

        # 省略第 4 参数时 Excel 默认 TRUE（近似匹配），并非精确查找。
        fixed_parts: list[str] | None = None
        if len(parts) == 3:
            fixed_parts = [*parts, "FALSE"]
        elif len(parts) == 4 and not parts[3]:
            fixed_parts = [*parts[:3], "FALSE"]
        if check_match and fixed_parts is not None:
            fix = f"VLOOKUP({', '.join(fixed_parts)})"
            cards.append(
                Suggestion(
                    zh_title="缺少第 4 参数 — 默认是近似匹配，不是精确匹配",
                    en_title="Missing 4th argument — Excel defaults to approximate match",
                    zh_detail=(
                        "VLOOKUP 省略匹配方式时会按 TRUE（近似匹配）计算；查找列没有升序排列，"
                        "就可能查不到或返回错误行。一键补上 FALSE，改为精确匹配。"
                    ),
                    en_detail=(
                        "Omitting range_lookup means TRUE (approximate match). Without a sorted "
                        "lookup column this can miss or return the wrong row. Add FALSE for exact match."
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan="保留查找值、查找表和返回列不变，在第 4 参数补上 FALSE。",
                    en_plan="Keep the first three arguments unchanged and add FALSE as the fourth.",
                )
            )

        idx_num = int(idx_raw) if str(idx_raw).strip().isdigit() else None
        info = probe.parse_ref(table_ref)
        if idx_num is None or not info["start_col"] or not info["end_col"]:
            return cards
        start_abs = probe.col_to_idx(info["start_col"])
        end_abs = probe.col_to_idx(info["end_col"])
        if end_abs < start_abs:
            return cards
        ncols = end_abs - start_abs + 1

        if idx_num < 1:
            cards.append(
                Suggestion(
                    zh_title="返回列索引必须从 1 开始",
                    en_title="The return index must start at 1",
                    zh_detail=(
                        f"当前索引是 {idx_num}。VLOOKUP 的返回列只能是 1～{ncols}；"
                        "请确认目标列后修改，工具不会替你猜测。"
                    ),
                    en_detail=(
                        f"The index is {idx_num}. Choose an intended return column and "
                        f"enter an index from 1 to {ncols}."
                    ),
                )
            )
            return cards

        # 工作表列号和区域内序号有时无法区分。例如 C:I 中的 3 既可表示
        # 区域内第 3 列 E，也可能是用户误填的工作表 C 列。只有当前索引
        # 必然越界、且能唯一换算为有效相对索引时才提供一键修复。
        if start_abs <= idx_num <= end_abs:
            new_idx = idx_num - start_abs + 1
            if new_idx != idx_num and len(parts) >= 3:
                out_of_range = idx_num > ncols
                fix = probe.replace_arg(body, 2, str(new_idx)) if out_of_range else None
                cards.append(
                    Suggestion(
                        zh_title=(
                            "返回列索引越界 — 按工作表列号换算为区域内索引"
                            if out_of_range
                            else "请确认返回列使用区域内序号还是工作表列号"
                        ),
                        en_title=(
                            "Return index is out of range — convert the worksheet column number"
                            if out_of_range
                            else "Confirm relative index versus worksheet column number"
                        ),
                        zh_detail=(
                            f"查找表 {table_ref} 从工作表第 {start_abs} 列开始，共 {ncols} 列。"
                            f"如果 {idx_num} 指工作表第 {idx_num} 列"
                            f"（{probe.idx_to_col(idx_num)} 列），在查找表内应填 {new_idx}。"
                            + (
                                "当前索引已经越界，可按此唯一对应关系修复。"
                                if out_of_range
                                else "但当前索引也在有效范围内，两种解释都成立；请先确认目标列，"
                                "工具不会擅自改列。"
                            )
                        ),
                        en_detail=(
                            f"Table {table_ref} starts at worksheet column {start_abs} "
                            f"and has {ncols} columns. If {idx_num} means worksheet column "
                            f"{probe.idx_to_col(idx_num)}, its relative index is {new_idx}. "
                            + (
                                "The current index is out of range, so this conversion is actionable."
                                if out_of_range
                                else "The current index is also valid, so the intended column "
                                "must be confirmed before changing it."
                            )
                        ),
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan=(
                            f"只把返回列索引从 {idx_num} 改为 {new_idx}，其余参数保持不变。"
                            if out_of_range
                            else f"确认要返回的列：区域内第 {idx_num} 列保持不变；"
                            f"工作表 {probe.idx_to_col(idx_num)} 列则手动改为 {new_idx}。"
                        ),
                        en_plan=(
                            f"Change only the return index from {idx_num} to {new_idx}."
                            if out_of_range
                            else "Confirm the intended return column; no automatic change is offered."
                        ),
                    )
                )
                return cards

        if idx_num > ncols:
            cards.append(
                Suggestion(
                    zh_title="返回列索引超出查找表范围，会返回 #REF!",
                    en_title="Return index exceeds the table width and causes #REF!",
                    zh_detail=(
                        f"查找表 {table_ref} 只有 {ncols} 列，当前却填了 {idx_num}。"
                        f"请确认想返回哪一列，再把索引改为 1～{ncols}；无法替你猜测目标列。"
                    ),
                    en_detail=(
                        f"Table {table_ref} has {ncols} columns but the index is {idx_num}. "
                        f"Choose the intended return column and enter an index from 1 to {ncols}."
                    ),
                )
            )
        return cards

    # ---------- helper: generate a "fix the table range" Suggestion ----------
    def _build_candidate_fix(
        self, bridge, lookup_ref: str, table_ref: str, idx_raw: str, idx_num: int | None
    ) -> Suggestion | None:
        """Bridge 能找到候选时，生成一张「改查找表范围」的可套用卡片。

        Returns None 如果 bridge 没搜到候选（让兜底方案接管）。
        """
        try:
            # 1. 解析原 table ref → 得到排除参数
            parsed = self._parse_table_ref(table_ref)
            lookup_val = self._resolve_cell_value(bridge, lookup_ref)
            if lookup_val is None:
                return None

            # 2. 全工作簿搜候选 —— 不排除任何列/wb/sheet。
            #    原查找列（G）本身确认无匹配，天然不会成为候选；
            #    同文件同 sheet 的其他列（比如 G 左边的 E）正是最可能的修复来源。
            candidates = bridge.find_lookup_candidates(
                lookup_val,
                exclude_workbook="",
                exclude_sheet="",
                exclude_col="",
            )
            if not candidates:
                return None  # 没搜到

            # 优先选「原查找表所在的文件 + sheet」里的候选：
            # 用户把查找表指向哪个文件，修复就应该留在那个文件里，
            # 只有它完全没有匹配时才跨到别处。
            def _rank(c: dict) -> int:
                same_wb = (c.get("workbook") or "") == parsed.get("workbook", "")
                same_sheet = (c.get("sheet") or "") == parsed.get("sheet", "")
                if same_wb and same_sheet:
                    return 0
                if same_wb:
                    return 1
                return 2

            cand = sorted(candidates, key=_rank)[0]
            cand_col = cand["col_letter"]  # 比如 "B"

            # 3. 算新 table ref + 新 idx
            #    用户原来想返回的"绝对列" = 原起始列绝对列 + idx_num - 1
            old_start_abs = self._col_to_idx(parsed.get("start_col", "A"))
            if idx_num is not None and idx_num >= 1:
                target_abs_col = old_start_abs + idx_num - 1
            else:
                target_abs_col = old_start_abs  # idx 不可靠 → 保守

            cand_abs = self._col_to_idx(cand_col)

            # inner range：候选起始列 → 保守扩展到足够覆盖 target（≥ 原 end 或 target 列）
            old_end_col = parsed.get("end_col", "")
            if old_end_col:
                old_end_abs = self._col_to_idx(old_end_col)
                end_abs = max(old_end_abs, target_abs_col)
            else:
                end_abs = max(target_abs_col, cand_abs + 5)
            new_end = self._idx_to_col(end_abs)
            new_inner = f"${cand_col}:${new_end}"

            # 前缀：候选就在原表位置 → 原样保留前缀；
            # 候选在别的文件/sheet → 用候选自己的完整限定，否则会指向错误的表。
            orig_prefix, _ = self._split_table_ref(table_ref)
            same_place = (
                (cand.get("workbook") or "") == parsed.get("workbook", "")
                and (cand.get("sheet") or "") == parsed.get("sheet", "")
            )
            if same_place:
                new_table = orig_prefix + new_inner
            else:
                new_table = self._compose_table_ref(cand, new_inner, parsed)

            # 新 idx（target_col 在新 table 里是第几列）
            new_idx_num = max(1, target_abs_col - cand_abs + 1)
            new_idx = str(new_idx_num)

            # 4. 合成修复公式
            # 进入此分支已确认是精确匹配（not is_approx）→ match_mode 保持 FALSE
            fix_body = f"VLOOKUP({lookup_ref}, {new_table}, {new_idx}, FALSE)"

            # 5. 组装卡片文案
            wb_info = f"{cand['workbook']} / " if cand.get("workbook") else ""
            zh_detail = (
                f"直接扫 Excel：{wb_info}{cand['sheet']} 的 {cand_col} 列里能找到查找值。"
                f"原查找表 {table_ref} 的第一列找不到——可能是选错了文件、sheet 或起始列。"
            )
            en_detail = (
                f"Excel-wide scan: column {cand_col} of {wb_info}{cand['sheet']} "
                f"contains the lookup value. Your original range {table_ref}'s "
                f"first column doesn't — possibly wrong file, sheet, or start column."
            )
            zh_plan = (
                f"改查找表范围：用 {lookup_ref} 查 {new_table}（以 {cand_col} 列为查找第一列），"
                f"返回第 {new_idx} 列。其他参数不变。"
            )
            en_plan = (
                f"Fix the lookup table: search {lookup_ref} in {new_table} "
                f"(column {cand_col} as the first key column), return column {new_idx}. "
                f"Other args unchanged."
            )

            # 6. 根据候选位置生成更具体的标题
            if same_place:
                title_zh = (
                    f"🔍 找到正确列！查找值就在该表 {cand['sheet']} 的 {cand_col} 列"
                )
                title_en = (
                    f"🔍 Found it! Lookup value lives in column {cand_col} "
                    f"of {cand['sheet']}"
                )
            else:
                wb_info = f"{cand['workbook']} / " if cand.get("workbook") else ""
                title_zh = f"🔍 找到正确位置！查找值在 {wb_info}{cand['sheet']} {cand_col} 列"
                title_en = (
                    f"🔍 Found it! Lookup value lives in "
                    f"{wb_info}{cand['sheet']} col {cand_col}"
                )

            return Suggestion(
                zh_title=title_zh,
                en_title=title_en,
                zh_detail=zh_detail,
                en_detail=en_detail,
                zh_fix=fix_body,
                en_fix=fix_body,
                zh_plan=zh_plan,
                en_plan=en_plan,
            )
        except Exception:
            return None

    def _check_lookup_exists(self, bridge, lookup_ref: str, table_ref: str) -> bool | None:
        """Proactively check if lookup_ref's VALUE exists in table_ref's first column.

        Returns True  = confirmed NOT found → #N/A is inevitable
               False = confirmed found → safe
               None  = bridge can't tell (cross-file not open, read fails, ...)
        """
        try:
            # 1. Resolve lookup_ref into its plain cell VALUE
            #    If it's a quoted literal ("foo") → strip quotes
            #    If it's a cell ref → read that cell from Excel
            lv = self._resolve_cell_value(bridge, lookup_ref)
            if lv is None:
                return None  # can't read → can't check

            # 2. Read the first column of the table
            #    Table ref like $D:$D  or Sheet2!$D:$D  or '[Book.xlsx]Sheet2'!$D:$D
            first_col = self._first_col_ref(table_ref)
            if not first_col:
                return None
            col_values = self._read_col_values(bridge, first_col)
            if col_values is None:
                return None

            # 3. Python-side exact match (case-insensitive, but spaces and
            #    number-vs-text types matter just as they do in Excel).
            for v in col_values:
                if v is None:
                    continue
                if probe.exact_match(lv, v):
                    return False
            return True
        except Exception:
            return None

    @staticmethod
    def _norm(v) -> str:
        """Normalize for exact match: strings → stripped; numbers → str()."""
        if isinstance(v, str):
            return v.strip()
        return str(v)

    @staticmethod
    def _parse_table_ref(table_ref: str) -> dict:
        """VLOOKUP table ref → {workbook, sheet, start_col, end_col}.

        Handles all common forms:
          $D:$D                        → {workbook:'', sheet:'', start_col:'D', end_col:'D'}
          Sheet2!$D:$F                 → {workbook:'', sheet:'Sheet2', ...}
          '[Book.xlsx]Sheet2'!$G:$L    → {workbook:'Book.xlsx', sheet:'Sheet2', ...}
        """
        import re

        t = table_ref.strip()
        result = {"workbook": "", "sheet": "", "start_col": "", "end_col": ""}

        # workbook part [Book.xlsx]
        wb_m = re.search(r"\[([^\]]+)\]", t)
        if wb_m:
            result["workbook"] = wb_m.group(1)
            t = t[: wb_m.start()] + t[wb_m.end() :]  # strip [Book.xlsx]

        # sheet part before !
        if "!" in t:
            sheet_part, t = t.rsplit("!", 1)
            result["sheet"] = sheet_part.strip("'").strip()

        # Now t is just the A1 range like $D:$F or $D$10:$F$300
        # Extract start and end column letters
        col_m = re.match(r"\$?([A-Z]+)\$?\d*:\$?([A-Z]+)", t)
        if col_m:
            result["start_col"] = col_m.group(1).upper()
            result["end_col"] = col_m.group(2).upper()
        else:
            # single column ref?  VLOOKUP table range always has ":"
            pass
        return result

    @staticmethod
    def _split_table_ref(table_ref: str) -> tuple[str, str]:
        """Split table ref into (prefix_with_bang, inner_range).

        e.g. 原 table 带跨文件前缀 —
            '[Book.xlsx]Sheet2'!$G:$N  →  ("'[Book.xlsx]Sheet2'!", "$G:$N")

             同文件不同 sheet —
            Sheet2!$G:$N                →  ("Sheet2!", "$G:$N")

             无前缀（活动 sheet 隐式）—
            $G:$N                       →  ("", "$G:$N")

        这样修 range 时只替换 inner_range，前缀（wb + sheet 限定）原封不动保留。
        """
        t = table_ref.strip()
        if "!" in t:
            prefix, inner = t.rsplit("!", 1)
            return prefix + "!", inner
        return "", t

    @staticmethod
    def _col_to_idx(letters: str) -> int:
        """D → 4, AA → 27."""
        n = 0
        for ch in letters.upper():
            n = n * 26 + (ord(ch) - ord("A") + 1)
        return n

    @staticmethod
    def _idx_to_col(n: int) -> str:
        """4 → D, 27 → AA."""
        letters = ""
        while n > 0:
            n, rem = divmod(n - 1, 26)
            letters = chr(65 + rem) + letters
        return letters

    @staticmethod
    def _compose_table_ref(
        cand: dict, inner_range: str, original_parsed: dict
    ) -> str:
        """Build a qualified VLOOKUP table ref from candidate + original context.

        inner_range is something like '$D:$F' (just the A1 column portion).
        Prepends sheet / workbook only when they differ from the original
        formula's implicit context — Excel resolves bare A1 refs against
        the active sheet of the formula cell, so we only qualify when needed.

        Cross-wb refs must be quoted as '[Book.xlsx]Sheet2'!$D:$F  (single quotes
        wrapping the whole [wb]sheet part).  Same-file different-sheet refs
        just need 'Sheet Name'!$D:$F if the sheet has special chars.
        """
        cand_wb = cand.get("workbook", "") or ""
        cand_sheet = cand.get("sheet", "") or ""
        orig_wb = original_parsed.get("workbook", "") or ""
        orig_sheet = original_parsed.get("sheet", "") or ""

        need_wb = bool(cand_wb and cand_wb != orig_wb)
        need_sheet = bool(
            cand_sheet and (cand_sheet != orig_sheet or cand_wb != orig_wb)
        )

        if not need_wb and not need_sheet:
            return inner_range

        if need_wb:
            # Cross-file: whole '[Book.xlsx]Sheet2' must be quoted
            raw = f"[{cand_wb}]{cand_sheet}" if cand_sheet else f"[{cand_wb}]"
            return f"'{raw}'!{inner_range}"
        else:
            # Same file, different sheet
            if cand_sheet.isalnum():
                return f"{cand_sheet}!{inner_range}"
            return f"'{cand_sheet}'!{inner_range}"

    @staticmethod
    def _resolve_cell_value(bridge, ref: str):
        """Turn a VLOOKUP lookup arg into a plain Python value.

        Handles three common shapes — in this EXACT order, because a wildcard
        pattern like '*'&A2&'*' happens to start AND end with a double quote
        and would otherwise be misread as a quoted literal.
        """
        import re

        r = ref.strip()

        # ① Wildcard wrap: "*"&A2&"*"  or  "*"&Sheet2!B2&"*"  → extract the
        #    middle cell ref and read its value from Excel.
        #    The pattern is: optional '&', optional sheet prefix like Sheet2!
        #    (or '[Book.xlsx]Sheet2'! or quoted 'Sheet Name'!), then A1 cell,
        #    optionally followed by another '&'.
        m_wc = re.search(
            r'&?((\'?\[[^\]]+\]?[A-Z0-9_\-\s]*\'?!)?(\'?[A-Z0-9_\-\s]+\'?!)?\$?[A-Z]+\$?\d+)&?',
            r.upper(),
        )
        if r.upper().startswith('"*"&') and m_wc:
            cell_ref = m_wc.group(1)  # the full qualified cell, e.g. SHEET2!B2
            try:
                return bridge.read_cell_value(cell_ref)
            except Exception:
                return None

        # ② Literal wrapped in quotes: "hello"  → strip quotes
        if (r.startswith('"') and r.endswith('"')) or (
            r.startswith("'") and r.endswith("'")
        ):
            inner = r[1:-1]
            # Make sure there is no "&" operator inside — if there is, it's a
            # string concatenation, not a plain literal.
            if "&" not in inner:
                return inner

        # ③ Plain cell reference → read value via COM
        if re.match(r"^\$?[A-Z]+\$?\d+$", r) or "!" in r:
            try:
                return bridge.read_cell_value(r)
            except Exception:
                return None

        # else treat as literal
        return r

    @staticmethod
    def _first_col_ref(table_ref: str) -> str:
        """Turn 'Sheet2!$D:$D' or 'D:D' into a 1000-row scan we can read.

        Works across-sheet and cross-file too:
          D:D                         → $D$1:$D$1000
          Sheet2!$D:$D                → Sheet2!$D$1:$D$1000
          '[Book.xlsx]Sheet2'!$G:$L   → '[Book.xlsx]Sheet2'!$G$1:$G$1000
        """
        import re

        t = table_ref.strip()
        # Whole-column refs like $D:$D  (sheet/workbook prefix optional)
        # NOTE: the prefix must appear only ONCE — "Sheet2!$G$1:Sheet2!$G$1000"
        # is an invalid A1 address and makes Excel throw.
        m = re.match(r"^(.*?)(\$?)([A-Z]+):(\$?)([A-Z]+)$", t)
        if m:
            prefix, _, left_col, _, _ = m.groups()
            return f"{prefix}${left_col}$1:${left_col}$3000"
        # Finite range like $D$10:$F$300 — scan the leftmost column only
        m2 = re.match(r"^(.*?)(\$?)([A-Z]+)\$?\d+:(\$?)([A-Z]+)\$?\d+$", t)
        if m2:
            prefix, _, left_col, _, _ = m2.groups()
            return f"{prefix}${left_col}$1:${left_col}$3000"
        return None

    @staticmethod
    def _read_col_values(bridge, scan_ref: str) -> list | None:
        """Read a small vertical slice of cells into a list of plain Python values."""
        try:
            result = bridge.read_range_values(scan_ref)
            # COM typically returns 2D tuple ((v,), (v,), ...) for single column
            flat: list = []
            if result is None:
                return None
            for row in result:
                if isinstance(row, (tuple, list)):
                    for v in row:
                        flat.append(v)
                else:
                    flat.append(row)
            return flat
        except Exception:
            return None

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error is None:
            return []

        def _parse() -> tuple[str, str, str, str]:
            """Pull the 4 args out of 'VLOOKUP(L, T, I, M)' — tolerant of nesting."""
            body = formula.lstrip("=").strip()
            if not body.upper().startswith("VLOOKUP("):
                return ("", "", "", "")
            args_list = probe.split_args(body)
            while len(args_list) < 4:
                args_list.append("")
            return tuple(args_list[:4])

        L, T, idx, M = _parse()
        try:
            idx_num = int(idx) if idx.isdigit() else None
        except Exception:
            idx_num = None

        def _plan_zh() -> str:
            base = f"用 {L or '查找值'} 作为查找对象，去 {T or '查找表'} 的第一列里找"
            ret = f"，找到后返回该行第 {idx} 列的值" if idx else ""
            return f"{base}{ret}"

        def _plan_en() -> str:
            base = (
                f"Use {L or 'lookup value'} to search the first column of "
                f"{T or 'table'}"
            )
            ret = f", return column {idx} of the same row" if idx else ""
            return f"{base}{ret}"

        if error == "#N/A":
            suggestions = self._structure_cards(formula, T, idx)

            # Active Excel probe — 无论写入前还是写入后，都主动全工作簿搜候选列。
            # 只有 bridge 可用、精确匹配、且已经确认原查找表第一列真的找不到时才跑。
            is_approx = ("TRUE" in (M or "").upper()) or ("1" == (M or "").strip())
            if bridge is not None and not is_approx and L and T:
                missing = self._check_lookup_exists(bridge, L, T)
                if missing is True:
                    suggestions.extend(probe.value_shape_cards(formula, bridge, L, T))
                    cand_fix = self._build_candidate_fix(bridge, L, T, idx, idx_num)
                    if cand_fix is not None:
                        suggestions.append(cand_fix)

            # 兜底 1：通配符模糊匹配（如果原 lookup 还不是通配模式的话）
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

            # 兜底 2：IFERROR 套壳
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

            # 纯提示（最后）
            suggestions.append(
                Suggestion(
                    zh_title="第一列里找不到和查找值匹配的行",
                    en_title="No matching row in the first column of the table",
                    zh_detail=f"检查查找值 {L} 的拼写 / 大小写，以及查找表 {T} 是否选对了。",
                    en_detail=f"Double-check {L} spelling/case and whether {T} covers the right range.",
                    zh_plan=_plan_zh(),
                    en_plan=_plan_en(),
                ),
            )
            return suggestions
        if error == "#REF!":
            structural = self._structure_cards(formula, T, idx, check_match=False)
            if structural:
                return structural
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
