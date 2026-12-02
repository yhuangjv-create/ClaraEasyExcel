"""NOW / TODAY — insert the current time or date (volatile, auto-refresh)."""
from __future__ import annotations

from mkr.formulas.base import (
    ArgStep,
    FormulaBase,
    register,
)


@register("NOW_TODAY")
class NowToday(FormulaBase):
    name = "NOW / TODAY"
    zh_name = "NOW / TODAY 当前时间 / 日期"
    en_name = "NOW / TODAY — Current time or date"
    zh_desc = "NOW 返回当前日期+时间；TODAY 只返回今天的日期。公式会自动刷新。"
    en_desc = "NOW returns today + time; TODAY returns today's date only. Both refresh automatically."
    zh_tips = [
        "NOW() 和 TODAY() 都是无参函数，不需要任何括号内的内容",
        "每次 Excel 重算时都会刷新（打开文件、修改单元格等）",
        "如果要固定值，按 F9 复制 → 粘贴成值即可",
        "用 TEXT 函数可格式化，如 TEXT(NOW(), \"yyyy-mm-dd hh:mm\")",
    ]
    en_tips = [
        "NOW() and TODAY() take NO arguments",
        "They re-evaluate every time Excel recalculates",
        "Copy → Paste as Values to freeze the result",
        "Format with TEXT(NOW(), \"yyyy-mm-dd hh:mm\")",
    ]
    zh_syntax = "NOW() / TODAY()"
    en_syntax = "NOW() / TODAY()"
    zh_example = "=NOW() 或 =TODAY()"
    en_example = "=NOW() or =TODAY()"

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="fn",
                zh_label="② 选 NOW 还是 TODAY",
                en_label="② Choose NOW or TODAY",
                zh_hint="NOW = 日期+时间；TODAY = 仅日期",
                en_hint="NOW = date+time; TODAY = date only",
                default="NOW",
                kind="choice",
                choices=[
                    ("NOW 日期+时间", "NOW — date + time"),
                    ("TODAY 仅日期", "TODAY — date only"),
                ],
            ),
        ]

    def build(self, **kwargs) -> str:
        fn_raw = kwargs["fn"].strip().upper()
        if "TODAY" in fn_raw:
            return "TODAY()"
        return "NOW()"
