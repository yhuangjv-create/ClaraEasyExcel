"""FIND / SEARCH — locate one text inside another."""
from __future__ import annotations

import re

from mkr.formulas import probe
from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _not_empty,
    register,
)


@register("FIND")
class Find(FormulaBase):
    name = "FIND"
    zh_name = "FIND / SEARCH 查找文本位置"
    en_name = "FIND / SEARCH — Find text position"
    zh_desc = "返回一个文本在另一个文本中出现的位置（从 1 起算）。FIND 区分大小写，SEARCH 不区分。"
    en_desc = "Returns the position of one text inside another (1-based). FIND is case-sensitive; SEARCH ignores case."
    zh_tips = [
        "FIND 区分大小写；SEARCH 不区分大小写，更常用",
        "找不到时返回 #VALUE!，套 IFERROR 容错",
        "返回值可以给 MID 当起始位置使用",
    ]
    en_tips = [
        "FIND is case-sensitive; SEARCH ignores case (usually preferred)",
        "#VALUE! when not found — wrap with IFERROR",
        "The result can feed MID as a start position",
    ]
    zh_syntax = "FIND(要找的文本, 在哪找, [起始位置]) / SEARCH(要找的文本, 在哪找, [起始位置])"
    en_syntax = "FIND(find_text, within_text, [start_num]) / SEARCH(find_text, within_text, [start_num])"
    zh_example = '=SEARCH("@", A2)'
    en_example = '=SEARCH("@", A2)'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="fn",
                zh_label="② 选择函数",
                en_label="② Choose function",
                zh_hint="FIND 区分大小写；SEARCH 不区分大小写，更常用",
                en_hint="FIND = case-sensitive; SEARCH = ignore case (recommended)",
                default="SEARCH",
                kind="choice",
                choices=[
                    ("SEARCH 不区分大小写", "SEARCH — ignore case"),
                    ("FIND 区分大小写", "FIND — case-sensitive"),
                ],
                validator=_not_empty,
            ),
            ArgStep(
                key="find_text",
                zh_label="③ 要找的文本",
                en_label="③ Text to look for",
                zh_hint='文本加引号；也可以填单元格引用如 A2',
                en_hint='Quote text literals; cell refs also work',
                default='"@"',
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="within",
                zh_label="④ 在哪找（被搜索的文本）",
                en_label="④ Where to search (host text)",
                zh_hint="通常是单元格引用，如 A2",
                en_hint="Usually a cell reference like A2",
                default="A2",
                kind="cell",
                validator=_not_empty,
            ),
            ArgStep(
                key="start",
                zh_label="⑤ 起始位置（可选）",
                en_label="⑤ Start position (optional)",
                zh_hint="从第几个字符开始找；留空则从第 1 个开始",
                en_hint="Which character to start from; leave empty → position 1",
                default="",
                kind="number",
            ),
        ]

    def build(self, **kwargs) -> str:
        fn_raw = kwargs["fn"].strip().upper()
        fn = "SEARCH" if "SEARCH" in fn_raw else "FIND"
        f = kwargs["find_text"].strip()
        w = kwargs["within"].strip()
        s = kwargs["start"].strip()
        if s:
            return f"{fn}({f}, {w}, {s})"
        return f"{fn}({f}, {w})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        cards: list[Suggestion] = []
        match = re.match(r"^(\s*=?\s*)(FIND|SEARCH)\s*\(", formula, re.IGNORECASE)
        parts = probe.split_args(formula)
        if match is None or len(parts) not in (2, 3):
            return cards + tips

        quoted = probe.quote_text_value(parts[0])
        if quoted is not None:
            fix = probe.replace_arg(formula, 0, quoted)
            cards.append(
                Suggestion(
                    zh_title="要找的裸文本需要加双引号",
                    en_title="Quote the bare text to find",
                    zh_detail=f"查找文本 {parts[0]} 应写成 {quoted}，否则可能被 Excel 当作名称。",
                    en_detail=f"Find text {parts[0]} must be {quoted}, not a bare name.",
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan=f"只把第 1 参数改为 {quoted}，目标文本和起始位置不变。",
                    en_plan=f"Change only the first argument to {quoted}.",
                )
            )

        start = 1
        if len(parts) == 3 and re.fullmatch(r"[+-]?\d+(?:\.\d+)?", parts[2]):
            start_value = float(parts[2])
            if start_value < 1:
                fix = probe.replace_arg(formula, 2, "1")
                cards.append(
                    Suggestion(
                        zh_title=f"起始位置 {parts[2]} 无效，改为 1",
                        en_title=f"Start position {parts[2]} is invalid — use 1",
                        zh_detail="FIND/SEARCH 从 1 起算；起始位置小于 1 会返回 #VALUE!。",
                        en_detail="FIND/SEARCH are 1-based; a start below 1 returns #VALUE!.",
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan="只把第 3 参数改成 1，从第一个字符开始查找。",
                        en_plan="Change only the third argument to 1.",
                    )
                )
            else:
                start = int(start_value)
        if match.group(2).upper() != "FIND" or bridge is None:
            return cards + tips

        find_value = probe.resolve_value(bridge, parts[0])
        within_value = probe.resolve_value(bridge, parts[1])
        if not isinstance(find_value, str) or not isinstance(within_value, str):
            return cards + tips
        offset = max(start, 1) - 1
        exact_pos = within_value.find(find_value, offset)
        folded_pos = within_value.casefold().find(find_value.casefold(), offset)
        if exact_pos < 0 <= folded_pos:
            fix = re.sub(
                r"^(\s*=?\s*)FIND\s*\(",
                r"\1SEARCH(",
                formula,
                count=1,
                flags=re.IGNORECASE,
            )
            cards.append(
                Suggestion(
                    zh_title="实际文本仅大小写不同，FIND 改为 SEARCH 即可命中",
                    en_title="Only letter case differs — SEARCH will find it",
                    zh_detail=(
                        f"已读取实际单元格：FIND 找不到，但忽略大小写后位于第 {folded_pos + 1} 个字符。"
                    ),
                    en_detail=(
                        f"Live values confirm FIND misses; ignoring case matches at position {folded_pos + 1}."
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan="只把 FIND 换成 SEARCH，所有参数保持不变。",
                    en_plan="Swap FIND for SEARCH; leave every argument unchanged.",
                )
            )
        return cards + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="找不到要找的文本",
                    en_title="Text not found",
                    zh_detail="① 检查要找的文本和目标文本的拼写 / ② 把 FIND 换成 SEARCH 忽略大小写 / ③ 套 IFERROR",
                    en_detail="① Check spelling / ② Use SEARCH for case-insensitive / ③ Wrap with IFERROR",
                ),
            ]
        return super().diagnose(formula, error)
