"""SUBTOTAL — summary that ignores hidden rows (great for filtered lists)."""
from __future__ import annotations

import re

from mkr.formulas import probe
from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _looks_like_range,
    _not_empty,
    register,
)


@register("SUBTOTAL")
class Subtotal(FormulaBase):
    name = "SUBTOTAL"
    zh_name = "SUBTOTAL 忽略隐藏行的统计"
    en_name = "SUBTOTAL — Summary that ignores hidden rows"
    zh_desc = "在筛选或手动隐藏行时，SUBTOTAL 只统计可见行，不像 SUM / COUNT 那样把隐藏行也加进去。"
    en_desc = (
        "Unlike SUM/COUNT, SUBTOTAL only counts visible rows — rows hidden "
        "by filters or manually are skipped automatically."
    )
    zh_tips = [
        (
            "函数代码 11 种：1=AVERAGE, 2=COUNT, 3=COUNTA, 4=MAX, 5=MIN, "
            "6=PRODUCT, 7=STDEV, 8=STDEVP, 9=SUM, 10=VAR, 11=VARP"
        ),
        "如果要连手动隐藏行也忽略，代码前加 10 倍：101=AVERAGE 忽略手动隐藏；3 倍的 103=COUNTA",
        "只对列方向生效；隐藏列不会被跳过",
    ]
    en_tips = [
        (
            "Function codes: 1=AVERAGE, 2=COUNT, 3=COUNTA, 4=MAX, 5=MIN, "
            "6=PRODUCT, 7=STDEV, 8=STDEVP, 9=SUM, 10=VAR, 11=VARP"
        ),
        "Multiply by 10 to also skip manually hidden rows: 101=AVERAGE, 109=SUM",
        "Only skips hidden ROWS; hidden columns are still included",
    ]
    zh_syntax = "SUBTOTAL(函数代码, 区域1, [区域2, ...])"
    en_syntax = "SUBTOTAL(function_num, ref1, [ref2, ...])"
    zh_example = "=SUBTOTAL(109, F:F)"
    en_example = "=SUBTOTAL(109, F:F)"

    _FN_MAP = {
        "1": "AVERAGE",
        "101": "AVERAGE (ignore hidden)",
        "2": "COUNT",
        "102": "COUNT (ignore hidden)",
        "3": "COUNTA",
        "103": "COUNTA (ignore hidden)",
        "4": "MAX",
        "104": "MAX (ignore hidden)",
        "5": "MIN",
        "105": "MIN (ignore hidden)",
        "6": "PRODUCT",
        "106": "PRODUCT (ignore hidden)",
        "7": "STDEV",
        "107": "STDEV (ignore hidden)",
        "8": "STDEVP",
        "108": "STDEVP (ignore hidden)",
        "9": "SUM",
        "109": "SUM (ignore hidden)",
        "10": "VAR",
        "110": "VAR (ignore hidden)",
        "11": "VARP",
        "111": "VARP (ignore hidden)",
    }

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="fn_num",
                zh_label="② 函数代码",
                en_label="② Function number",
                zh_hint="选要做什么统计；带 (ignore hidden) 的版本会连手动隐藏的行也跳过",
                en_hint="Choose what to compute; versions with '(ignore hidden)' also skip manually hidden rows",
                default="109",
                kind="choice",
                choices=[
                    ("109 SUM 忽略隐藏行", "109 — SUM, skip hidden rows"),
                    ("9 SUM 仅忽略筛选隐藏", "9 — SUM, filter hidden only"),
                    ("103 COUNTA 忽略隐藏行", "103 — COUNTA, skip hidden"),
                    ("102 COUNT 忽略隐藏行", "102 — COUNT, skip hidden"),
                    ("101 AVERAGE 忽略隐藏行", "101 — AVERAGE, skip hidden"),
                    ("104 MAX 忽略隐藏行", "104 — MAX, skip hidden"),
                    ("105 MIN 忽略隐藏行", "105 — MIN, skip hidden"),
                    ("9 SUM", "9 — SUM"),
                    ("3 COUNTA", "3 — COUNTA"),
                    ("2 COUNT", "2 — COUNT"),
                ],
                validator=_not_empty,
            ),
            ArgStep(
                key="range",
                zh_label="③ 要统计的区域",
                en_label="③ Range to aggregate",
                zh_hint="SUBTOTAL 的第一个区域，可填整列",
                en_hint="First range — whole columns are fine",
                default="F:F",
                kind="range",
                validator=_looks_like_range,
            ),
        ]

    def build(self, **kwargs) -> str:
        fn_raw = kwargs["fn_num"].strip()
        # extract the leading number
        num = ""
        for ch in fn_raw:
            if ch.isdigit():
                num += ch
            else:
                break
        num = num or "109"
        r = _auto_abs(kwargs["range"].strip())
        return f"SUBTOTAL({num}, {r})"

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        cards: list[Suggestion] = []
        parts = probe.split_args(formula)
        raw = parts[0] if parts else str(kwargs.get("fn_num", "")).strip()
        match = re.fullmatch(r"[+-]?\d+", raw)
        if match is None:
            return cards + tips
        num = int(raw)
        if 1 <= num <= 11:
            fix = probe.replace_arg(formula, 0, str(num + 100))
            cards.append(
                Suggestion(
                    zh_title=f"改用 {num + 100} 可同时跳过手动隐藏行",
                    en_title=f"Use {num + 100} to also skip manually hidden rows",
                    zh_detail=(
                        f"当前 {num} 只忽略筛选隐藏的行。若表格里有手动隐藏的行，"
                        f"统计会把它算进去；{num + 100} 会一起跳过。"
                    ),
                    en_detail=(
                        f"{num} only ignores filter-hidden rows. {num + 100} also "
                        "skips rows you hid by hand."
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan=f"只把第 1 参数 {num} 换成 {num + 100}，统计区域不变。",
                    en_plan=f"Change only function number {num} to {num + 100}; keep ranges unchanged.",
                )
            )
        elif not (101 <= num <= 111):
            cards.append(
                Suggestion(
                    zh_title=f"函数代码 {num} 无效",
                    en_title=f"Function number {num} is invalid",
                    zh_detail=(
                        "有效代码只有 1–11 或 101–111。不同代码代表不同统计方式，"
                        "请先选择 AVERAGE、COUNT、SUM 等目标；工具不会替你猜。"
                    ),
                    en_detail=(
                        "Valid codes are 1–11 or 101–111. Choose the intended "
                        "aggregation explicitly; it is never guessed."
                    ),
                    zh_plan="从参数面板选择需要的统计方式，再生成带正确代码的公式。",
                    en_plan="Choose the intended aggregation in the wizard and regenerate the formula.",
                )
            )
        return cards + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#VALUE!":
            return [
                Suggestion(
                    zh_title="函数代码不是有效数字",
                    en_title="Invalid function number",
                    zh_detail="有效代码是 1–11 或 101–111。",
                    en_detail="Valid codes are 1–11 or 101–111.",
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
