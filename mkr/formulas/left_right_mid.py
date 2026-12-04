"""LEFT / RIGHT / MID — extract substrings from text."""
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


@register("LEFT")
class Left(FormulaBase):
    name = "LEFT"
    zh_name = "LEFT / RIGHT / MID 截取子串"
    en_name = "LEFT / RIGHT / MID — Substring extractors"
    zh_desc = "LEFT 从左侧截、RIGHT 从右侧截、MID 从中间指定位置截。三者可一键切换。"
    en_desc = "LEFT extracts from the start, RIGHT from the end, MID from the middle. Quick switch between the three."
    zh_tips = [
        "LEFT(文本, 字符数) — 从左截 N 个字符",
        "RIGHT(文本, 字符数) — 从右截 N 个字符",
        "MID(文本, 起始位, 字符数) — 从第 N 位开始截",
        "中文/英文在 Excel 里都算 1 个字符",
    ]
    en_tips = [
        "LEFT(text, n chars from start)",
        "RIGHT(text, n chars from end)",
        "MID(text, start_pos, n chars)",
        "Every CJK/ASCII character counts as 1",
    ]
    zh_syntax = "LEFT(文本, 字符数) / RIGHT(文本, 字符数) / MID(文本, 起始位, 字符数)"
    en_syntax = "LEFT(text, n) / RIGHT(text, n) / MID(text, start, n)"
    zh_example = "=LEFT(A2, 3) / =MID(A2, 5, 2)"
    en_example = "=LEFT(A2, 3) / =MID(A2, 5, 2)"

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="fn",
                zh_label="② 选择函数",
                en_label="② Choose function",
                zh_hint="LEFT / RIGHT / MID 三个都在这里",
                en_hint="LEFT / RIGHT / MID available here",
                default="LEFT",
                kind="choice",
                choices=[
                    ("LEFT 从左截", "LEFT — from start"),
                    ("RIGHT 从右截", "RIGHT — from end"),
                    ("MID 从中间截", "MID — from middle"),
                ],
                validator=_not_empty,
            ),
            ArgStep(
                key="text",
                zh_label="③ 要截取的文本",
                en_label="③ Text to extract from",
                zh_hint="可以是单元格引用或加引号的文本",
                en_hint="Cell reference or quoted literal",
                default="A2",
                kind="cell",
                validator=_not_empty,
            ),
            ArgStep(
                key="start",
                zh_label="④ 起始位置（仅 MID 用）",
                en_label="④ Start position (MID only)",
                zh_hint="MID 专属：从第几个字符开始截（从 1 起算）；LEFT/RIGHT 自动忽略此步",
                en_hint="MID only: which character to start from (1-based); ignored by LEFT/RIGHT",
                default="1",
                kind="number",
            ),
            ArgStep(
                key="length",
                zh_label="⑤ 截取字符数",
                en_label="⑤ Number of characters to take",
                zh_hint="要截取多少个字符",
                en_hint="How many characters to extract",
                default="3",
                kind="number",
                validator=_not_empty,
            ),
        ]

    def build(self, **kwargs) -> str:
        fn_raw = kwargs["fn"].strip().upper()
        text = kwargs["text"].strip()
        length = kwargs["length"].strip()
        fn = "LEFT"
        if "RIGHT" in fn_raw:
            fn = "RIGHT"
        elif "MID" in fn_raw:
            fn = "MID"
        if fn == "MID":
            start = kwargs["start"].strip() or "1"
            return f"MID({text}, {start}, {length})"
        return f"{fn}({text}, {length})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        cards: list[Suggestion] = []
        match = re.match(r"^\s*=?\s*(LEFT|RIGHT|MID)\s*\(", formula, re.IGNORECASE)
        parts = probe.split_args(formula)
        if match is None:
            return cards + tips
        fn = match.group(1).upper()
        expected = 3 if fn == "MID" else 2
        if len(parts) != expected:
            return cards + tips

        quoted = probe.quote_text_value(parts[0])
        if quoted is not None:
            fix = probe.replace_arg(formula, 0, quoted)
            cards.append(
                Suggestion(
                    zh_title="要截取的裸文本需要加双引号",
                    en_title="Quote the bare text to extract",
                    zh_detail=f"文本 {parts[0]} 应写成 {quoted}，否则可能被 Excel 当作名称。",
                    en_detail=f"Text {parts[0]} must be {quoted}, not a bare name.",
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan=f"只把第 1 参数改为 {quoted}，位置参数不变。",
                    en_plan=f"Change only the first argument to {quoted}.",
                )
            )

        numeric_indexes = (1, 2) if fn == "MID" else (1,)
        length_index = 2 if fn == "MID" else 1
        for index in numeric_indexes:
            quoted_number = re.fullmatch(r'"([+-]?\d+(?:\.\d+)?)"', parts[index])
            if quoted_number is None:
                continue
            number = quoted_number.group(1)
            if fn == "MID" and index == 1 and float(number) < 1:
                continue  # The start-position fix below writes 1 directly.
            if index == length_index and float(number) < 0:
                continue  # Removing quotes cannot repair a negative length.
            fix = probe.replace_arg(formula, index, number)
            cards.append(
                Suggestion(
                    zh_title=f"数字文本 {parts[index]} 改为数值参数",
                    en_title=f"Convert numeric text {parts[index]} to a number",
                    zh_detail="位置和字符数应是数值；去掉多余引号可避免依赖文本转数字。",
                    en_detail="Position and length are numeric; remove quotes instead of relying on coercion.",
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan=f"只把第 {index + 1} 参数从 {parts[index]} 改成 {number}。",
                    en_plan=f"Change only argument {index + 1} from {parts[index]} to {number}.",
                )
            )

        start_number = parts[1][1:-1] if re.fullmatch(
            r'"[+-]?\d+(?:\.\d+)?"', parts[1]
        ) else parts[1]
        if fn == "MID" and re.fullmatch(r"[+-]?\d+(?:\.\d+)?", start_number):
            if float(start_number) < 1:
                fix = probe.replace_arg(formula, 1, "1")
                cards.append(
                    Suggestion(
                        zh_title=f"MID 的起始位置 {parts[1]} 无效，改为 1",
                        en_title=f"MID start {parts[1]} is invalid — use 1",
                        zh_detail="起始位置小于 1 会返回 #VALUE!。从第一个字符开始请填 1。",
                        en_detail="A start below 1 returns #VALUE!. Use 1 for the first character.",
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan="只把第 2 参数改成 1，文本和字符数不变。",
                        en_plan="Change only the second argument to 1.",
                    )
                )

        raw_length = parts[length_index]
        length_number = raw_length[1:-1] if re.fullmatch(
            r'"[+-]?\d+(?:\.\d+)?"', raw_length
        ) else raw_length
        if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", length_number) and float(length_number) < 0:
            cards.append(
                Suggestion(
                    zh_title=f"字符数 {raw_length} 为负数，需要明确要取多少字符",
                    en_title=f"Negative length {raw_length} needs an explicit character count",
                    zh_detail="负字符数会返回 #VALUE!。请填写 0 或正整数；工具不猜测应截取多少字符。",
                    en_detail=(
                        "A negative length returns #VALUE!. Enter zero or a positive "
                        "integer; no count is guessed."
                    ),
                )
            )
        return cards + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="字符数参数不是数字",
                    en_title="Length argument must be a number",
                    zh_detail="请把字符数改成正整数。",
                    en_detail="Length must be a positive integer.",
                ),
            ]
        return super().diagnose(formula, error)
