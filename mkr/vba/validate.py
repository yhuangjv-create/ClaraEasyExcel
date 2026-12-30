"""Static checks that run before generated VBA is allowed into a workbook.

The validator is deliberately conservative: it blocks code that would hang an
unattended run (modal dialogs), delete files, leave Excel in a broken state,
fail to compile (unbalanced blocks, VBA keywords used as variable names), or
otherwise not run.  It never rewrites code.
"""
from __future__ import annotations

import re

from mkr.vba.base import VbaIssue

_ERROR = "error"
_WARNING = "warning"

_DANGEROUS = [
    (re.compile(r"\bShell\s*\(", re.I), _ERROR,
     "会启动外部程序，工具不生成此类代码。",
     "Starts an external program; this tool never generates such code."),
    (re.compile(r"WScript\.Shell", re.I), _ERROR,
     "会调用系统外壳执行命令，工具不生成此类代码。",
     "Calls the Windows shell; this tool never generates such code."),
    (re.compile(r"\.DeleteFile\b|\.DeleteFolder\b", re.I), _ERROR,
     "会删除文件或文件夹，工具不生成此类代码。",
     "Deletes files or folders; this tool never generates such code."),
    (re.compile(r"\bKill\s+", re.I), _ERROR,
     "Kill 会直接删除文件，工具不生成此类代码。",
     "Kill deletes a file; this tool never generates such code."),
    (re.compile(r"\bMsgBox\b", re.I), _ERROR,
     "MsgBox 会弹窗并卡住直接运行，请改用状态栏或日志。",
     "MsgBox blocks an automated run; use the status bar or a log instead."),
    (re.compile(r"\bInputBox\b", re.I), _ERROR,
     "InputBox 需要人工输入，无法自动验证。",
     "InputBox requires manual input and cannot be verified automatically."),
    (re.compile(r"\bSendKeys\b", re.I), _ERROR,
     "SendKeys 依赖当前焦点，结果不可靠。",
     "SendKeys depends on focus and is unreliable."),
    (re.compile(r"\bApplication\.Run\b", re.I), _WARNING,
     "生成代码通常不需要再次 Run 其他宏。",
     "Generated code normally does not need to run another macro."),
    (re.compile(r"(?<![\w.])[A-Za-z]:\\"), _WARNING,
     "检测到写死的盘符路径，换电脑后可能失效。",
     "A hard-coded drive path may break on another computer."),
    (re.compile(r"\bOpen\s+.+\bFor\s+(Input|Output|Append|Binary)\b", re.I), _WARNING,
     "直接读写文件前请确认路径和编码。",
     "Review the path and encoding before reading or writing files."),
]

# Words VBA refuses as a variable name: "Dim local As String" is a compile
# error ("Expected: identifier"), and a compile error kills the whole module,
# so the macro never even starts.  Only true reserved words are listed —
# contextual keywords such as Name, Date or Format are legal identifiers, and
# flagging them would block working code.
_RESERVED_WORDS = {
    "addressof", "alias", "as", "byref", "byval", "call", "case", "const",
    "declare", "dim", "do", "each", "else", "elseif", "end", "enum", "erase",
    "event", "exit", "false", "for", "friend", "function", "global", "gosub",
    "goto", "if", "implements", "in", "is", "let", "lib", "local", "loop",
    "lset", "me", "mod", "new", "next", "nothing", "not", "null", "on",
    "option", "optional", "paramarray", "preserve", "private", "property",
    "public", "raiseevent", "redim", "resume", "return", "rset", "select",
    "static", "step", "stop", "sub", "then", "to", "true", "type", "typeof",
    "until", "wend", "while", "with", "withevents", "xor",
}

_DECLARED_NAME = re.compile(r"(?:^|[(,\s])([A-Za-z_]\w*)\s+As\s+", re.I)

_BLOCK_OPEN = [
    (re.compile(r"^\s*(?:(?:public|private|friend)\s+)?(?:static\s+)?sub\b", re.I), "sub"),
    (re.compile(r"^\s*(?:(?:public|private|friend)\s+)?(?:static\s+)?function\b", re.I), "function"),
    (re.compile(r"^\s*(?:(?:public|private|friend)\s+)?property\s+(?:get|let|set)\b", re.I), "property"),
    (re.compile(r"^\s*for\b", re.I), "for"),
    (re.compile(r"^\s*do\b", re.I), "do"),
    (re.compile(r"^\s*with\b", re.I), "with"),
    (re.compile(r"^\s*select\s+case\b", re.I), "select"),
]

_BLOCK_CLOSE = [
    (re.compile(r"^end sub\b", re.I), "sub"),
    (re.compile(r"^end function\b", re.I), "function"),
    (re.compile(r"^end property\b", re.I), "property"),
    (re.compile(r"^next\b", re.I), "for"),
    (re.compile(r"^loop\b", re.I), "do"),
    (re.compile(r"^end with\b", re.I), "with"),
    (re.compile(r"^end select\b", re.I), "select"),
    (re.compile(r"^end if\b", re.I), "if"),
]


def _close_kind(text: str) -> str | None:
    for pattern, kind in _BLOCK_CLOSE:
        if pattern.match(text):
            return kind
    return None


def _strip_noise(line: str) -> str:
    """Remove comments and string literals so keywords are not miscounted."""
    out: list[str] = []
    in_string = False
    index = 0
    while index < len(line):
        char = line[index]
        if char == '"':
            if in_string and index + 1 < len(line) and line[index + 1] == '"':
                index += 2
                continue
            in_string = not in_string
            index += 1
            continue
        if not in_string and char == "'":
            break
        if not in_string:
            out.append(char)
        index += 1
    return "".join(out)


def _block_issues(lines: list[str]) -> list[VbaIssue]:
    stack: list[tuple[str, int]] = []
    issues: list[VbaIssue] = []

    for number, raw in enumerate(lines, start=1):
        text = _strip_noise(raw).strip()
        if not text or text.startswith("#"):
            continue
        lowered = re.sub(r"\s+", " ", text.lower())

        close_kind = _close_kind(lowered)
        if close_kind is not None:
            if not stack:
                issues.append(
                    VbaIssue(
                        _ERROR,
                        f"第 {number} 行有 End/Next，但没有对应的开始语句。",
                        f"Line {number} closes a block that was never opened.",
                        number,
                    )
                )
                continue
            opened, opened_at = stack.pop()
            if opened != close_kind:
                issues.append(
                    VbaIssue(
                        _ERROR,
                        f"第 {number} 行关闭的是 {close_kind}，但当前打开的是 {opened}（第 {opened_at} 行）。",
                        f"Line {number} closes {close_kind}, but {opened} was opened on line {opened_at}.",
                        number,
                    )
                )
            continue

        if re.match(r"^\s*if\b.*\bthen\s*$", text, re.I):
            stack.append(("if", number))
            continue

        for pattern, kind in _BLOCK_OPEN:
            if pattern.match(text):
                stack.append((kind, number))
                break

    for kind, number in stack:
        issues.append(
            VbaIssue(
                _ERROR,
                f"第 {number} 行打开的 {kind} 没有对应的结束语句。",
                f"The {kind} block opened on line {number} is never closed.",
                number,
            )
        )
    return issues


def check_code(code: str) -> list[VbaIssue]:
    """Return blocking errors and advisory warnings for a module body."""
    issues: list[VbaIssue] = []
    text = str(code or "")
    if not text.strip():
        return [
            VbaIssue(_ERROR, "生成的代码为空。", "Generated code is empty.", None)
        ]

    lines = text.splitlines()
    if not re.search(r"^\s*Option\s+Explicit\b", text, re.I | re.M):
        issues.append(
            VbaIssue(
                _WARNING,
                "缺少 Option Explicit，变量拼写错误时不会被发现。",
                "Option Explicit is missing, so misspelled variables go unnoticed.",
                1,
            )
        )

    for number, line in enumerate(lines, start=1):
        for pattern, severity, zh, en in _DANGEROUS:
            if pattern.search(line):
                issues.append(VbaIssue(severity, zh, en, number))

    for number, raw in enumerate(lines, start=1):
        for match in _DECLARED_NAME.finditer(_strip_noise(raw)):
            if match.group(1).lower() in _RESERVED_WORDS:
                issues.append(
                    VbaIssue(
                        _ERROR,
                        f"第 {number} 行把 VBA 保留字“{match.group(1)}”当变量名，宏会编译失败。",
                        f"Line {number} uses the VBA keyword “{match.group(1)}” as a "
                        "variable name, so the module cannot compile.",
                        number,
                    )
                )

    for flag, zh, en in (
        ("EnableEvents", "事件开关", "event handling"),
        ("ScreenUpdating", "屏幕刷新", "screen updating"),
        ("DisplayAlerts", "警告弹窗", "alert display"),
    ):
        if re.search(rf"Application\.{flag}\s*=\s*False", text, re.I) and not re.search(
            rf"Application\.{flag}\s*=\s*True", text, re.I
        ):
            issues.append(
                VbaIssue(
                    _ERROR,
                    f"关闭了{zh}但没有恢复，宏结束后 Excel 会保持异常状态。",
                    f"{en.capitalize()} is turned off but never restored.",
                    None,
                )
            )

    if re.search(r"On\s+Error\s+Resume\s+Next", text, re.I) and not re.search(
        r"On\s+Error\s+GoTo\s+(?:0|[A-Za-z_]\w*)", text, re.I
    ):
        issues.append(
            VbaIssue(
                _WARNING,
                "On Error Resume Next 会吞掉所有错误，建议同时恢复 On Error GoTo 0。",
                "On Error Resume Next swallows every error; restore On Error GoTo 0 afterwards.",
                None,
            )
        )

    issues.extend(_block_issues(lines))
    issues.sort(key=lambda item: (item.line if item.line is not None else 0))
    return issues


def has_blocking_errors(issues: list[VbaIssue]) -> bool:
    return any(issue.severity == _ERROR for issue in issues)
