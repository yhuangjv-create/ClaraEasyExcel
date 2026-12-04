"""CONCAT / CONCATENATE — join multiple text items."""
from __future__ import annotations

from mkr.formulas import probe
from mkr.formulas.base import ArgStep, FormulaBase, Suggestion, register


@register("CONCATENATE")   # alias → bottom-up: CONCAT applies first (canonical), CONCATENATE becomes alias
@register("CONCAT")        # canonical (modern Excel 2019+ name)
class Concatenate(FormulaBase):
    name = "CONCAT"
    zh_name = "CONCAT 拼接文本"
    en_name = "CONCAT — Concatenate text"
    zh_desc = "把多个文本或单元格内容拼成一个字符串（新版 Excel 推荐用 CONCAT）。"
    en_desc = "Joins multiple text items / cell values into one string (CONCAT is modern, CONCATENATE works too)."
    zh_tips = [
        "要插入分隔符（如空格、逗号），把分隔符也加引号作为一个参数",
        "Excel 2019 之前版本用 CONCATENATE；CONCATENATE 兼容所有版本",
        "也可用 \"&\" 运算符：=A2&\" \"&B2，和 CONCAT(A2,\" \",B2) 效果一样",
    ]
    en_tips = [
        "To insert a separator (space, comma), add it as a quoted extra argument",
        "Excel < 2019 uses CONCATENATE instead; CONCATENATE is universally compatible",
        "Equivalent with the & operator: =A2&\" \"&B2",
    ]
    zh_syntax = "CONCAT(项1, 项2, 项3, ...)"
    en_syntax = "CONCAT(text1, text2, text3, ...)"
    zh_example = '=CONCAT(A2, "-", B2)'
    en_example = '=CONCAT(A2, "-", B2)'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="items",
                zh_label="② 要拼接的各项",
                en_label="② Items to join",
                zh_hint='多个项用英文逗号分隔；单元格直接写；文本加双引号。例：A2, " ", B2',
                en_hint='Comma-separated; cells as-is; text in quotes. Example: A2, " ", B2',
                default='A2, " ", B2',
                kind="text",
                validator=lambda v: None if v.strip() else "请至少填写一个项 / Provide at least one item",
            ),
        ]

    def build(self, **kwargs) -> str:
        items = kwargs["items"].strip()
        return f"CONCAT({items})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        body = formula.strip().lstrip("=")
        upper = body.upper()
        if not upper.startswith(("CONCAT(", "CONCATENATE(")):
            return tips
        cards: list[Suggestion] = []
        separator_fix, changes = _concat_separator_fix(formula)
        if separator_fix is not None:
            cards.append(
                Suggestion(
                    zh_title="拼接分隔符未加引号，一键补为文本",
                    en_title="Quote unquoted concatenation separators",
                    zh_detail=(
                        "独立分隔符不是有效的单元格、数字或表达式，Excel 无法识别。"
                        f"本次修正：{'、'.join(changes)}。"
                    ),
                    en_detail=(
                        "Standalone separators are not valid cells, numbers, or expressions. "
                        f"Changes: {', '.join(changes)}."
                    ),
                    zh_fix=separator_fix,
                    en_fix=separator_fix,
                    zh_plan="只给纯符号分隔符补英文双引号；名称、引用、区域和表达式保持不变。",
                    en_plan=(
                        "Quote symbol-only separators only; names, references, ranges, "
                        "and expressions stay unchanged."
                    ),
                )
            )
        if not upper.startswith("CONCAT("):
            return cards + tips
        fix = _concatenate_fix(formula)
        if fix is not None:
            cards.append(
                Suggestion(
                    zh_title="兼容旧版 Excel：改用 CONCATENATE",
                    en_title="Use CONCATENATE for older Excel compatibility",
                    zh_detail=(
                        "当前参数都是单元格或单值，CONCATENATE 与 CONCAT 的结果一致，"
                        "且可用于不支持 CONCAT 的旧版 Excel。"
                    ),
                    en_detail=(
                        "Every argument is a cell or scalar, so CONCATENATE returns the "
                        "same result and also works in older Excel versions."
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan="只把函数名 CONCAT 改成 CONCATENATE，所有拼接项保持不变。",
                    en_plan="Change only CONCAT to CONCATENATE; keep every item unchanged.",
                )
            )
        elif any(probe.parse_ref(arg)["start_col"] for arg in probe.split_args(body)):
            cards.append(
                Suggestion(
                    zh_title="包含区域的 CONCAT 不能直接改成 CONCATENATE",
                    en_title="A ranged CONCAT cannot be converted directly",
                    zh_detail="旧版 CONCATENATE 不保证展开整个区域；请改为逐项列出单元格，避免结果变化。",
                    en_detail=(
                        "Older CONCATENATE does not reliably expand a whole range. List the "
                        "cells individually to preserve the result."
                    ),
                )
            )
        return cards + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error is None:
            return []
        if error == "#NAME?":
            return [
                Suggestion(
                    zh_title="旧版 Excel 不支持 CONCAT",
                    en_title="CONCAT not supported in older Excel",
                    zh_detail="把 CONCAT 改成 CONCATENATE 即可，完全兼容。",
                    en_detail="Replace CONCAT with CONCATENATE — fully compatible.",
                    zh_fix=_concatenate_fix(formula),
                    en_fix=_concatenate_fix(formula),
                ),
            ]
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="引号写多/写少了",
                    en_title="Quotes mismatch",
                    zh_detail="检查每个文本片段的双引号是否成对。不要混用中文引号。",
                    en_detail="Make sure every text literal has a matched pair of English double quotes.",
                ),
            ]
        return super().diagnose(formula, error)


def _concat_separator_fix(formula: str) -> tuple[str | None, list[str]]:
    """Quote only symbol-only arguments that cannot be names or expressions."""
    fixed = formula
    changes: list[str] = []
    for index, part in enumerate(probe.split_args(formula)):
        candidate = part.strip()
        if not candidate or any(
            ch.isalnum() or ch in "_\\\"'()," for ch in candidate
        ):
            continue
        quoted = f'"{candidate}"'
        updated = probe.replace_arg(fixed, index, quoted)
        if updated is None:
            continue
        fixed = updated
        changes.append(f"{candidate} → {quoted}")
    return (fixed if changes else None), changes


def _concatenate_fix(formula: str) -> str | None:
    """Convert scalar-only CONCAT without changing range semantics."""
    text = formula.strip()
    leading = "=" if text.startswith("=") else ""
    body = text[1:] if leading else text
    if not body.upper().startswith("CONCAT("):
        return None
    args = probe.split_args(body)
    if not args or not any(args) or any(probe.parse_ref(arg)["start_col"] for arg in args):
        return None
    return f"{leading}CONCATENATE({body[len('CONCAT('):]}"
