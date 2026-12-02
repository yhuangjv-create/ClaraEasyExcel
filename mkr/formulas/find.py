"""FIND / SEARCH — locate one text inside another."""
from __future__ import annotations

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

    def diagnose(self, formula: str, error: str | None) -> list[Suggestion]:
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
