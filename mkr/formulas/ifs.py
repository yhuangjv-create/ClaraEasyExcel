"""IFS — test multiple conditions in order, return the first TRUE match."""
from __future__ import annotations

from mkr.formulas import probe
from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    Suggestion,
    _not_empty,
    register,
)


@register("IFS")
class Ifs(FormulaBase):
    name = "IFS"
    zh_name = "IFS 多条件多返回值"
    en_name = "IFS — Multiple conditions, multiple results"
    zh_desc = "按顺序检查多组条件，返回第一个 TRUE 条件对应的结果。比嵌套 IF 更清晰。"
    en_desc = (
        "Checks multiple conditions in order and returns the value for the "
        "first TRUE one. Cleaner than nested IFs."
    )
    zh_tips = [
        "Excel 2016 及以上支持；旧版本请用嵌套 IF",
        "条件数量不限（IFS 最多 127 对），顺序很重要——先命中先返回",
        "最后一组条件可以用 TRUE 作为「兜底」",
    ]
    en_tips = [
        "Excel 2016+ only; older versions nest IF",
        "Order matters — first TRUE wins",
        "Use TRUE as the final pair for a catch-all",
    ]
    zh_syntax = "IFS(条件1, 返回值1, 条件2, 返回值2, ...)"
    en_syntax = "IFS(logical_test1, value1, logical_test2, value2, ...)"
    zh_example = '=IFS(A2>=90, "优秀", A2>=60, "及格", TRUE, "不及格")'
    en_example = '=IFS(A2>=90, "A", A2>=60, "Pass", TRUE, "Fail")'

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="cond1",
                zh_label="② 条件 1",
                en_label="② Condition 1",
                zh_hint="第 1 个要判断的逻辑表达式（如 A2>=90）",
                en_hint="First logical expression, e.g. A2>=90",
                default="A2>=90",
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="val1",
                zh_label="③ 返回值 1（条件 1 为真时）",
                en_label="③ Value 1 (if cond1 is TRUE)",
                zh_hint='条件 1 成立时返回的文本/数字；文本请加引号',
                en_hint='Text/number to return; quote text values',
                default='"优秀"',
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="cond2",
                zh_label="④ 条件 2",
                en_label="④ Condition 2",
                zh_hint="第 2 个要判断的逻辑表达式",
                en_hint="Second logical expression",
                default="A2>=60",
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="val2",
                zh_label="⑤ 返回值 2（条件 2 为真时）",
                en_label="⑤ Value 2 (if cond2 is TRUE)",
                zh_hint='条件 2 成立时返回的文本/数字',
                en_hint='Text/number to return',
                default='"及格"',
                kind="text",
                validator=_not_empty,
            ),
            ArgStep(
                key="default",
                zh_label="⑥ 兜底返回值（所有条件都不满足时）",
                en_label="⑥ Catch-all value (when no condition matches)",
                zh_hint="留空则所有条件都不满足时返回 #N/A；通常填最后一个显示值",
                en_hint="If empty, no matching condition returns #N/A; usually enter the final display value",
                default='"不及格"',
                kind="text",
            ),
        ]

    def build(self, **kwargs) -> str:
        c1 = kwargs["cond1"].strip()
        v1 = kwargs["val1"].strip()
        c2 = kwargs["cond2"].strip()
        v2 = kwargs["val2"].strip()
        parts = [f"IFS({c1}, {v1}, {c2}, {v2}"]
        default = kwargs["default"].strip()
        if default:
            parts.append(f", TRUE, {default}")
        parts.append(")")
        return "".join(parts)

    def suggest(self, formula: str, *, bridge=None, **kwargs) -> list[Suggestion]:
        tips = super().suggest(formula, bridge=bridge, **kwargs)
        cards: list[Suggestion] = []
        fixed = formula
        changes: list[tuple[str, str]] = []
        for key, index in (("val1", 1), ("val2", 3), ("default", 5)):
            value = str(kwargs.get(key, "")).strip()
            quoted = probe.quote_text_value(value)
            if quoted is None:
                continue
            updated = probe.replace_arg(fixed, index, quoted)
            if updated is None:
                continue
            fixed = updated
            changes.append((value, quoted))
        if changes:
            changes_text = "、".join(f"{old} → {new}" for old, new in changes)
            cards.append(
                Suggestion(
                    zh_title="返回的文本需要加双引号",
                    en_title="Text results need double quotes",
                    zh_detail=(
                        "Excel 会把没加引号的文字当成名称，因而报 #NAME?。"
                        f"本次同时修正：{changes_text}。"
                    ),
                    en_detail=(
                        "Excel treats unquoted text as a name and returns #NAME?. "
                        + ", ".join(f"{old} → {new}" for old, new in changes)
                    ),
                    zh_fix=fixed,
                    en_fix=fixed,
                    zh_plan="一次性给所有裸文本返回值加英文双引号，条件保持不变。",
                    en_plan="Quote every bare text result at once; leave conditions unchanged.",
                )
            )

        compatibility = _nested_if_compatibility(formula)
        if compatibility is not None:
            cards.append(
                Suggestion(
                    zh_title="旧版 Excel 可改用嵌套 IF",
                    en_title="Use nested IF for older Excel versions",
                    zh_detail=(
                        "条件和返回值会按原顺序保留，仍是第一个 TRUE 条件生效。"
                        '没有 TRUE 兜底时，末尾用 NA() 保留原来的 #N/A，而不是伪造“其他”。'
                    ),
                    en_detail=(
                        "Conditions and results keep their original order and first-TRUE-wins "
                        "behavior. Without a TRUE catch-all, NA() preserves the original #N/A."
                    ),
                    zh_fix=compatibility,
                    en_fix=compatibility,
                    zh_plan="逐对展开为嵌套 IF；所有条件不成立且无兜底时返回 NA()。",
                    en_plan="Expand each pair into nested IF; unmatched cases without a fallback return NA().",
                )
            )

        if not str(kwargs.get("default", "")).strip():
            body = formula.strip()
            fix = f'{body[:-1]}, TRUE, "其他")' if body.endswith(")") else None
            cards.append(
                Suggestion(
                    zh_title="所有条件都不满足时会返回 #N/A",
                    en_title="IFS returns #N/A when no condition matches",
                    zh_detail=(
                        "IFS 需要最后一组 TRUE 作为兜底，否则没有条件成立时会返回 #N/A。"
                        '一键补上 TRUE, "其他"。'
                    ),
                    en_detail=(
                        "IFS needs a final TRUE pair as a catch-all; otherwise it returns #N/A "
                        'when nothing matches. Add TRUE, "其他" with one click.'
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan='在公式末尾补上 , TRUE, "其他"，让所有未命中的情况返回“其他”。',
                    en_plan='Append , TRUE, "其他" so unmatched cases return "其他".',
                )
            )
        return cards + tips

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        if error == "#NAME?":
            fix = _nested_if_compatibility(formula)
            return [
                Suggestion(
                    zh_title="当前 Excel 版本不支持 IFS",
                    en_title="IFS not supported in this Excel version",
                    zh_detail="需要 Excel 2016 或更高版本。可直接换成等价的嵌套 IF。",
                    en_detail="Needs Excel 2016+. Use the equivalent nested IF formula.",
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan="保持条件和结果顺序；无兜底时以 NA() 保留 #N/A。",
                    en_plan="Keep condition/result order; NA() preserves #N/A without a fallback.",
                ),
            ]
        return super().diagnose(formula, error)


def _nested_if_compatibility(formula: str) -> str | None:
    """Convert complete IFS condition/value pairs without changing their semantics."""
    parts = probe.split_args(formula)
    if len(parts) < 2 or len(parts) % 2 or len(parts) > 128 or any(not p for p in parts):
        return None
    nested = "NA()"
    for index in range(len(parts) - 2, -1, -2):
        nested = f"IF({parts[index]}, {parts[index + 1]}, {nested})"
    leading = "=" if formula.strip().startswith("=") else ""
    return leading + nested
