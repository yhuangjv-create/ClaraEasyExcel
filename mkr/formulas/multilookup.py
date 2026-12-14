"""MULTILOOKUP — 多条件查找 / 反向查找（两个条件 + 返回区域可在查找列左边）。"""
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

_ENGINE_XLOOKUP = "XLOOKUP（Office 365 / 2021）"
_ENGINE_INDEX = "INDEX+MATCH / LOOKUP（所有版本通用）"


@register("MULTILOOKUP")
class MultiLookup(FormulaBase):
    name = "MULTILOOKUP"
    popularity = 65
    zh_name = "多条件查找 / 反向查找向导"
    en_name = "Multi-condition and reverse lookup wizard"
    zh_desc = (
        "两个条件同时相等才算找到；返回列放在查找列左边也能查（VLOOKUP 做不到）。"
        "可选 XLOOKUP 或兼容旧版的 INDEX+MATCH。"
    )
    en_desc = (
        "Two conditions must match at the same time, and the return column may sit to the "
        "left of the lookup column. Works with XLOOKUP or INDEX+MATCH for older Excel."
    )
    zh_tips = [
        "第二个条件可以留空：只留一个条件就是普通查找，返回值在查找列左边就是反向查找。",
        "拼接查找时两个区域必须高度一致：$D:$D 配 $E:$E，$D$2:$D$100 配 $E$2:$E$100。",
        "返回区域不要太长：下拉填充时它必须跟着同一行，建议用 $ 锁定，如 $F$2:$F$100。",
        "多条件拼接要求两边类型一致：一边是文本 001、一边是数字 1 时找不到。",
        "Excel 2019 及更早版本没有 XLOOKUP，请选 INDEX+MATCH。",
        "旧版兼容模式：单条件用 INDEX+MATCH；两个条件改写成 LOOKUP(2,1/(…))，"
        "2007 以后都不需要按 Ctrl+Shift+Enter，键唯一时结果与 INDEX+MATCH 相同。",
        '找不到时显示的值要带英文引号，如 "未找到"。',
    ]
    en_tips = [
        "The second condition is optional: one condition is a normal lookup, and a return "
        "column on the left is a reverse lookup.",
        "Concatenated arrays must be the same height: $D:$D with $E:$E, $D$2:$D$100 with $E$2:$E$100.",
        "Keep the return range anchored ($F$2:$F$100) so it stays on the same row when filled.",
        "Both sides of the concatenation must share a type: text 001 never matches number 1.",
        "Excel 2019 and earlier have no XLOOKUP; choose the INDEX+MATCH engine.",
        "Legacy engine: one condition uses INDEX+MATCH; two conditions become "
        "LOOKUP(2,1/(...)), which needs no Ctrl+Shift+Enter and matches the same row for unique keys.",
        'Quote the not-found text, e.g. "未找到".',
    ]
    zh_syntax = "XLOOKUP(条件1&条件2, 区域1&区域2, 返回列, [未找到值])"
    en_syntax = "XLOOKUP(key1&key2, array1&array2, return_array, [if_not_found])"
    zh_example = '=XLOOKUP(A2&B2, $D:$D&$E:$E, $F:$F, "未找到")'
    en_example = '=XLOOKUP(A2&B2, $D:$D&$E:$E, $F:$F, "Not found")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="key1",
                zh_label="② 条件 1（单元格）",
                en_label="② Condition 1 (cell)",
                zh_hint="第一个条件的值，一般写当前行的单元格，如 A2",
                en_hint="Value of the first condition, usually a cell such as A2",
                default="A2",
                kind="cell",
                validator=_not_empty,
            ),
            ArgStep(
                key="range1",
                zh_label="③ 条件 1 所在列",
                en_label="③ Column of condition 1",
                zh_hint="数据表里保存条件 1 的那一列，如 $D:$D",
                en_hint="The column in the data table that holds condition 1, e.g. $D:$D",
                default="$D:$D",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="key2",
                zh_label="④ 条件 2（可留空）",
                en_label="④ Condition 2 (optional)",
                zh_hint="留空表示单条件；多条件时写另一列的当前行，如 B2",
                en_hint="Leave empty for a single condition; otherwise a cell such as B2",
                default="B2",
                kind="cell",
            ),
            ArgStep(
                key="range2",
                zh_label="⑤ 条件 2 所在列（可留空）",
                en_label="⑤ Column of condition 2 (optional)",
                zh_hint="与条件 2 配套，如 $E:$E；两个条件要一起填",
                en_hint="Pairs with condition 2, e.g. $E:$E; fill both or neither",
                default="$E:$E",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="result",
                zh_label="⑥ 要返回的列",
                en_label="⑥ Column to return",
                zh_hint="找到后取这一列的值；可以在查找列的左边（反向查找）",
                en_hint="Value taken from this column; it may sit left of the key column",
                default="$F:$F",
                kind="range",
                validator=_looks_like_range,
            ),
            ArgStep(
                key="engine",
                zh_label="⑦ 用哪个函数",
                en_label="⑦ Which function",
                zh_hint="新版 Excel 选 XLOOKUP；需要发给旧版同事时选 INDEX+MATCH",
                en_hint="Pick XLOOKUP for modern Excel; INDEX+MATCH for older copies",
                default=_ENGINE_XLOOKUP,
                kind="choice",
                choices=[
                    (_ENGINE_XLOOKUP, "XLOOKUP (Office 365 / 2021)"),
                    (_ENGINE_INDEX, "INDEX+MATCH (any version)"),
                ],
            ),
            ArgStep(
                key="not_found",
                zh_label="⑧ 找不到时显示",
                en_label="⑧ Value when not found",
                zh_hint='留空则不加回退值；可填 "未找到"、"" 等',
                en_hint='Leave empty for no fallback; try "Not found" or ""',
                default='"未找到"',
                kind="text",
            ),
        ]

    def build(self, **kwargs) -> str:
        key1 = str(kwargs.get("key1", "")).strip()
        range1 = probe.auto_abs(str(kwargs.get("range1", "")).strip())
        key2 = str(kwargs.get("key2", "")).strip()
        range2 = probe.auto_abs(str(kwargs.get("range2", "")).strip())
        result = probe.auto_abs(str(kwargs.get("result", "")).strip())
        engine = str(kwargs.get("engine", "")).strip() or _ENGINE_XLOOKUP
        not_found = str(kwargs.get("not_found", "")).strip()

        multi = bool(key2) and bool(range2)
        key_part = f"{key1}&{key2}" if multi else key1
        range_part = f"{range1}&{range2}" if multi else range1

        if "INDEX" in engine.upper():
            # Excel 2019 and earlier: the two-condition INDEX+MATCH needs
            # Ctrl+Shift+Enter and the concatenated-whole-column form returns
            # #N/A, so the legacy engine uses LOOKUP(2, 1/(...)) there.  It is
            # an ordinary formula and returns the LAST matching row.
            if multi:
                body = f"LOOKUP(2, 1/(({range1}={key1})*({range2}={key2})), {result})"
            else:
                body = f"INDEX({result}, MATCH({key1}, {range1}, 0))"
            return f"IFERROR({body}, {not_found})" if not_found else body
        if not_found:
            return f"XLOOKUP({key_part}, {range_part}, {result}, {not_found})"
        return f"XLOOKUP({key_part}, {range_part}, {result})"

    def suggest(self, formula: str, *, bridge=None, **args) -> list[Suggestion]:
        cards: list[Suggestion] = []
        try:
            key1 = str(args.get("key1", "")).strip()
            range1 = str(args.get("range1", "")).strip()
            key2 = str(args.get("key2", "")).strip()
            range2 = str(args.get("range2", "")).strip()
            result = str(args.get("result", "")).strip()

            if bool(key1) and bool(key2) and not bool(range2):
                cards.append(
                    Suggestion(
                        zh_title="填了条件 2，却没填条件 2 所在的列",
                        en_title="Condition 2 has a value but no column",
                        zh_detail=(
                            f"条件 2 是 {key2}，但它的列还空着，公式会退化成单条件查找。"
                            "把条件 2 所在的那一列补上，两个条件才会一起生效。"
                        ),
                        en_detail=(
                            f"Condition 2 is {key2} but its column is empty, so the formula "
                            "falls back to a single condition."
                        ),
                        zh_plan=f"在「条件 2 所在列」填入 {key2} 对应的数据列，例如 $E:$E。",
                        en_plan=f"Fill the condition-2 column, e.g. $E:$E for {key2}.",
                    )
                )
            if bool(range2) and not bool(key2):
                cards.append(
                    Suggestion(
                        zh_title="填了条件 2 的列，却没填条件 2 的值",
                        en_title="Condition 2 column given without a value",
                        zh_detail=(
                            f"条件 2 的列是 {range2}，但当前行没有对应的值，"
                            "公式只会按条件 1 查找。"
                        ),
                        en_detail=(
                            f"The column {range2} is set but no condition-2 value is given, "
                            "so only condition 1 is used."
                        ),
                        zh_plan="补上条件 2 的单元格（如 B2），或把条件 2 的列清空。",
                        en_plan="Add the condition-2 cell (for example B2) or clear its column.",
                    )
                )

            info1 = probe.parse_ref(probe.auto_abs(range1))
            info2 = probe.parse_ref(probe.auto_abs(range2)) if range2 else None
            info_r = probe.parse_ref(probe.auto_abs(result))
            sizes = {
                "①": (info1["start_row"], info1["end_row"]),
                "②": ((info2 or {}).get("start_row"), (info2 or {}).get("end_row")),
                "返回": (info_r["start_row"], info_r["end_row"]),
            }
            rows = {
                name: (end - start + 1)
                for name, (start, end) in sizes.items()
                if start is not None and end is not None
            }
            if len(set(rows.values())) > 1:
                detail = "，".join(f"{name} {count} 行" for name, count in rows.items())
                cards.append(
                    Suggestion(
                        zh_title="几个区域的高度不一致，结果会错位",
                        en_title="The ranges have different heights and will misalign",
                        zh_detail=(
                            f"{detail}。多条件拼接和返回都按行对齐，"
                            "高度不同会返回 #N/A 或取到别的行。"
                        ),
                        en_detail=(
                            f"{detail}. Concatenated keys and returned values align by row, "
                            "so unequal heights give #N/A or the wrong row."
                        ),
                        zh_plan="把条件列和返回列改成相同的起止行，或都使用整列。",
                        en_plan="Give every range the same start and end row, or use whole columns.",
                    )
                )

            if info1["start_col"] and info_r["start_col"] and info1["sheet"] == info_r["sheet"]:
                if probe.col_to_idx(info1["start_col"]) > probe.col_to_idx(info_r["start_col"]):
                    cards.append(
                        Suggestion(
                            zh_title="反向查找：返回值在查找列左侧，这样写是对的",
                            en_title="Reverse lookup: the returned column is left of the key",
                            zh_detail=(
                                f"条件 1 在 {info1['start_col']} 列，返回值取 {info_r['start_col']} 列。"
                                "XLOOKUP 与 INDEX+MATCH 都支持，VLOOKUP 不能改成这种写法。"
                            ),
                            en_detail=(
                                f"Condition 1 is in column {info1['start_col']} while the result "
                                f"comes from column {info_r['start_col']}. Both XLOOKUP and "
                                "INDEX+MATCH support this; VLOOKUP cannot."
                            ),
                            zh_plan="保持现在写法即可，不用为了反向查找调整列顺序。",
                            en_plan="Keep this formula; no need to reorder the columns.",
                        )
                    )
        except Exception:
            return cards
        return super().suggest(formula, bridge=bridge, **args) + cards

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error is None:
            return []
        extra: list[Suggestion] = []
        if error == "#N/A":
            multi = "&" in str(formula)
            extra.append(
                Suggestion(
                    zh_title="两个条件必须同时相等才算命中" if multi else "没有找到匹配行",
                    en_title="Both conditions must match" if multi else "No matching row",
                    zh_detail=(
                        "① 逐个条件单独查，确认哪一列不匹配；"
                        "② 文本和数字混用会查不到（001 ≠ 1）；"
                        "③ 检查条件列里是否有看不见的空格。"
                        if multi
                        else "① 检查拼写与首尾空格；② 确认查找列和返回列是同一张表；③ 加未找到回退值。"
                    ),
                    en_detail=(
                        "① Look up each condition on its own; ② text 001 never matches number 1; "
                        "③ check for invisible spaces in the key columns."
                        if multi
                        else "① Check spelling and trailing spaces; ② confirm both ranges are on "
                        "the same sheet; ③ add a not-found fallback."
                    ),
                )
            )
        if error == "#VALUE!":
            extra.append(
                Suggestion(
                    zh_title="两个条件区域的高度不一致",
                    en_title="The two condition ranges differ in height",
                    zh_detail=(
                        "拼接 区域1&区域2 时，两个区域必须行数相同、起始行相同，"
                        "例如 $D$2:$D$100 配 $E$2:$E$100。"
                    ),
                    en_detail=(
                        "When concatenating array1&array2 both must have the same start row "
                        "and the same height, e.g. $D$2:$D$100 with $E$2:$E$100."
                    ),
                )
            )
        if error == "#NAME?" and "XLOOKUP" in str(formula).upper():
            extra.append(
                Suggestion(
                    zh_title="当前 Excel 版本没有 XLOOKUP",
                    en_title="This Excel version has no XLOOKUP",
                    zh_detail="把函数换成 INDEX+MATCH 向导即可，公式结果一致。",
                    en_detail="Switch the engine to INDEX+MATCH; the result is identical.",
                )
            )
        return extra + super().diagnose(formula, error)
