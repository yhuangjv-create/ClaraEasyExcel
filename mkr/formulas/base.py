"""Formula engine — base class + registry.

Each concrete formula inherits FormulaBase and implements 4 things:
  1. Static metadata (names, description, tips, syntax, example)
  2. args()       — ordered wizard steps
  3. build(...)   — turn filled args into a formula string (without leading '=')
  4. diagnose(...) — given an Excel error string, return fix suggestions
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable


# ---------- wizard step definition ----------
@dataclass
class ArgStep:
    """One parameter step in the formula wizard."""
    key: str
    zh_label: str
    en_label: str
    zh_hint: str = ""
    en_hint: str = ""
    zh_warning: str = ""
    en_warning: str = ""
    default: str = ""
    # "cell" | "range" | "text" | "number" | "choice"
    kind: str = "cell"
    # for kind="choice"
    choices: list[tuple[str, str]] = field(default_factory=list)  # (zh, en)
    # returns None if ok, or error string
    validator: Callable[[str], str | None] = lambda v: None


# ---------- suggestion from diagnose ----------
@dataclass
class Suggestion:
    zh_title: str
    en_title: str
    zh_detail: str = ""
    en_detail: str = ""
    # optional ready-to-apply replacement formula (WITHOUT leading '=')
    zh_fix: str | None = None
    en_fix: str | None = None
    # Plain-language walkthrough of what the fixed formula DOES — e.g.
    # "用 B2 作为查找对象，去 Sheet2 的 D:D 列里找，找到后返回同行 F 列，写到 R2"
    zh_plan: str | None = None
    en_plan: str | None = None


# ---------- base class ----------
class FormulaBase:
    # metadata (override in subclass)
    name: str = ""  # canonical formula name, e.g. "VLOOKUP"
    is_generic: bool = False
    popularity: int | None = None
    zh_name: str = ""
    en_name: str = ""
    zh_desc: str = ""
    en_desc: str = ""
    zh_tips: list[str] = []
    en_tips: list[str] = []
    zh_syntax: str = ""
    en_syntax: str = ""
    zh_example: str = ""
    en_example: str = ""

    def args(self) -> list[ArgStep]:
        raise NotImplementedError

    def build(self, **kwargs) -> str:
        """Return formula body WITHOUT leading '='."""
        raise NotImplementedError

    def diagnose(self, formula: str, error: str | None, *, bridge=None, **args) -> list[Suggestion]:
        """Return fix suggestions given the formula string and Excel error value.

        Called AFTER the formula has been written to Excel and recalculated.
        If error is None (formula computes fine), this returns an empty list
        — it is the role of suggest() to give pre-write hints.
        """
        _ = formula
        if error is None:
            return []
        common = {
            "#DIV/0!": (
                "除数为零或空白",
                "Division by zero or an empty cell",
                "请检查除数；没有有效数据时应先补齐数据或明确空值规则，不要直接掩盖错误。",
                "Check the divisor. Fill missing data or define an explicit empty-data rule "
                "instead of masking the error.",
            ),
            "#N/A": (
                "没有找到可用结果",
                "No matching result is available",
                "请核对查找值、查找区域和匹配方式；确实不存在时不应伪造匹配结果。",
                "Check the lookup value, range, and match mode; do not invent a match when none exists.",
            ),
            "#NAME?": (
                "函数名、名称或文本引号无法识别",
                "Excel cannot recognize a function, defined name, or unquoted text",
                "请核对函数拼写、当前 Excel 版本、已定义名称，以及文本是否使用英文双引号。",
                "Check function spelling, Excel-version support, defined names, and ASCII double quotes around text.",
            ),
            "#NULL!": (
                "区域交集或区域运算符有误",
                "Invalid range intersection or range operator",
                "请检查是否用空格连接了不相交的区域，或区域漏写冒号；交集意图不明时不自动改。",
                "Check spaces between non-intersecting ranges and missing colons. "
                "Ambiguous intersections are not auto-fixed.",
            ),
            "#NUM!": (
                "数值或迭代参数无效",
                "Invalid numeric value or iteration arguments",
                "请核对数值范围、日期/金额写法和迭代设置；没有唯一正确值时不自动猜改。",
                "Check numeric limits, date/currency literals, and iteration settings. No value is guessed.",
            ),
            "#REF!": (
                "引用的单元格或区域已失效",
                "A referenced cell or range is no longer valid",
                "请重新选择有效引用；删除行列造成的原位置无法可靠推断，因此不自动修复。",
                "Select a valid reference again. Deleted rows/columns cannot be reconstructed reliably.",
            ),
            "#VALUE!": (
                "参数类型或数据格式不受支持",
                "An argument type or data format is not supported",
                "请核对数字、文本、日期和区域参数；只有已确认的格式问题才应一键转换。",
                "Check number, text, date, and range arguments; convert only confirmed format problems.",
            ),
            "#SPILL!": (
                "动态数组结果无法写入网格",
                "A dynamic array cannot spill into the grid",
                "请检查溢出区域是否非空、含合并单元格、位于表格内或越过工作表边界；不自动清除数据。",
                "Check for blocking values, merged cells, table placement, or sheet bounds. "
                "Data is never cleared automatically.",
            ),
            "#CALC!": (
                "计算引擎无法完成该数组或嵌套计算",
                "The calculation engine cannot complete this array or nested calculation",
                "请按函数文档调整数组或 LAMBDA；该错误通常没有唯一的一键修复。",
                "Adjust the array or LAMBDA according to the function documentation; "
                "there is usually no unique automatic fix.",
            ),
        }
        zh_title, en_title, zh_detail, en_detail = common.get(
            error,
            (
                f"Excel 返回了 {error}",
                f"Excel returned {error}",
                "请检查参数和数据；无法确定意图时只提示，不自动修改公式。",
                "Check arguments and data. The formula is not changed when intent is unclear.",
            ),
        )
        return [
            Suggestion(
                zh_title=zh_title,
                en_title=en_title,
                zh_detail=zh_detail,
                en_detail=en_detail,
            )
        ]

    def suggest(self, formula: str, *, bridge=None, **args) -> list[Suggestion]:
        """Pre-write hints based on formula shape alone (no Excel round-trip).

        Called as soon as the formula body is generated on the Preview page,
        BEFORE the user clicks Write.  Subclasses override to flag common
        pitfalls (wrong relative vs absolute, match mode, reference direction,
        ...) that Excel won't complain about but that produce wrong results.

        `bridge` is the live ExcelComBridge — subclasses can use it to
        PROACTIVELY check whether e.g. the lookup value actually exists in
        the lookup column, instead of waiting for #N/A after write.
        Base implementation ignores `bridge` and only offers universal fixes:
        a cross-file warning and an optional one-click IFERROR wrapper.
        """
        _ = bridge, args
        from mkr.formulas import probe

        tips: list[Suggestion] = []
        body = (formula or "").strip()
        if not body:
            return tips

        normalized_body = body
        punctuation = probe.fullwidth_punctuation_fix(body)
        if punctuation is not None:
            normalized_body, changes = punctuation
            tips.append(
                Suggestion(
                    zh_title="检测到中文/全角标点，一键转成英文公式语法",
                    en_title="Chinese/full-width punctuation detected — normalize it",
                    zh_detail=(
                        "公式的逗号、括号、冒号和引号必须使用英文半角字符；"
                        f"检测到：{'、'.join(changes)}。字符串内部的内容保持不变。"
                    ),
                    en_detail=(
                        "Formula separators, brackets, colons, and quotes must use ASCII "
                        f"characters. Changes: {', '.join(changes)}. Literal text is preserved."
                    ),
                    zh_fix=normalized_body,
                    en_fix=normalized_body,
                    zh_plan="只修正公式语法标点，不改单元格、条件或返回内容。",
                    en_plan="Normalize syntax punctuation only; references and returned values stay unchanged.",
                )
            )

        parentheses = probe.missing_function_parentheses_fix(normalized_body)
        if parentheses is not None:
            normalized_body = parentheses
            tips.append(
                Suggestion(
                    zh_title="函数括号未闭合，一键补齐",
                    en_title="Function parentheses are unclosed — complete them",
                    zh_detail=(
                        "检测到函数调用的右括号都在末尾缺失，且字符串引号已经配对。"
                        "只补齐确定缺失的右括号；表达式括号或多/少参数不会被猜改。"
                    ),
                    en_detail=(
                        "Only function-call closing parentheses missing at the end are added; "
                        "strings are already balanced. Expression parentheses and argument counts are not guessed."
                    ),
                    zh_fix=normalized_body,
                    en_fix=normalized_body,
                    zh_plan="仅在公式末尾补齐缺失的函数右括号，其他参数保持不变。",
                    en_plan=(
                        "Append only the missing function-call closing parentheses; "
                        "leave every argument unchanged."
                    ),
                )
            )

        # ① Cross-file source: Excel keeps the link, but moves/renames break it.
        if "[" in body and "]" in body:
            tips.append(
                Suggestion(
                    zh_title="查找表来自另一个 Excel 文件",
                    en_title="Another workbook is referenced",
                    zh_detail=(
                        "引用的数据源在另一个工作簿里。对方文件被改名、移动或关闭时，"
                        "公式会变成 #REF! 或 #N/A。"
                    ),
                    en_detail=(
                        "The source lives in another workbook. Renaming, moving "
                        "or closing it turns the formula into #REF!/#N/A."
                    ),
                    zh_plan=(
                        "建议把被引用的数据复制到当前工作簿，"
                        "或确保对方文件始终与当前文件放在同一目录。"
                    ),
                    en_plan=(
                        "Copy the referenced data into this workbook, or keep the "
                        "other file beside this one and always open."
                    ),
                )
            )

        # ② Error-proofing: one-click IFERROR wrapper for error-prone formulas.
        risky = (
            "VLOOKUP",
            "XLOOKUP",
            "INDEX",
            "MATCH",
            "SUMIF",
            "SUMIFS",
            "COUNTIF",
            "COUNTIFS",
            "AVERAGEIF",
            "IFS",
            "FIND",
            "SEARCH",
            "LEFT",
            "RIGHT",
            "MID",
            "VALUE",
            "CONCAT",
        )
        upper = body.upper()
        if any(tok in upper for tok in risky) and "IFERROR(" not in upper:
            fix = f'IFERROR({normalized_body}, "")'
            tips.append(
                Suggestion(
                    zh_title="建议套一层 IFERROR 容错",
                    en_title="Wrap with IFERROR for safety",
                    zh_detail=(
                        "公式遇到找不到的值或格式问题时，整列会显示 #N/A / #VALUE!。"
                        "套上 IFERROR 后出错位置显示空白，正常结果完全不变。"
                    ),
                    en_detail=(
                        "A missing value makes the whole column show #N/A / #VALUE!. "
                        "IFERROR shows a blank there and leaves normal results untouched."
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan='用 IFERROR 包住整条公式：正常时返回原结果，出错时显示 ""（空白）。',
                    en_plan='Wrap the whole formula with IFERROR: original result on success, "" on error.',
                )
            )
        return tips


# ---------- simple validators shared by multiple formulas ----------
def _not_empty(v: str) -> str | None:
    return None if v.strip() else "请输入值 / Please provide a value"


def _looks_like_range(v: str) -> str | None:
    """Loose check: either a cell 'A1' or range 'A1:B3' (optional $ signs and sheet prefix)."""
    v = v.strip().replace("$", "")
    if not v:
        return "请输入单元格或区域 / Provide a cell or range"
    # Allow single cell or range
    if ":" in v:
        parts = v.split(":")
        if len(parts) != 2:
            return "区域格式应为 A1:B3 / Range format should be A1:B3"
    return None


# ---------- registry ----------
# Editorial frequency bands, not fabricated global usage percentages. Sources:
# Microsoft Excel's essential-formula collection plus Exceljet, Spreadsheeto and
# Ablebits common-function guides (reviewed 2026-12-04). Guided formulas in the
# same band are ordered by beginner-task coverage; the long tail is alphabetical.
_POPULARITY = {
    "SUM": 10,
    "AVERAGE": 20,
    "COUNT": 30,
    "IF": 40,
    "VLOOKUP": 50,
    "XLOOKUP": 60,
    "SUMIF": 70,
    "COUNTIF": 80,
    "COUNTA": 90,
    "MAX": 100,
    "MIN": 110,
    "INDEX_MATCH": 120,
    "SUMIFS": 130,
    "COUNTIFS": 140,
    "AVERAGEIF": 150,
    "LEFT": 160,
    "CONCAT": 170,
    "TEXT": 180,
    "ROUND": 190,
    "IFERROR": 200,
    "TRIM": 210,
    "LEN": 220,
    "SUBTOTAL": 230,
    "IFS": 240,
    "AND": 250,
    "OR": 260,
    "SUMPRODUCT": 270,
    "DATE": 280,
    "NOW_TODAY": 290,
    "FIND": 300,
    "ROUNDUP": 310,
    "ROUNDDOWN": 320,
    "VALUE": 330,
    "YEAR": 340,
    "MONTH": 350,
    "DAY": 360,
    "UPPER": 370,
    "LOWER": 380,
    "PROPER": 390,
    "CLEAN": 400,
    "NOT": 410,
    # Common long-tail tasks from the same editorial sources. Unranked specialist
    # functions remain alphabetical instead of receiving fabricated usage ranks.
    "TEXTJOIN": 420,
    "SUBSTITUTE": 430,
    "MEDIAN": 440,
    "DATEDIF": 450,
    "EOMONTH": 460,
    "WEEKDAY": 470,
    "IFNA": 480,
    "UNIQUE": 490,
    "FILTER": 500,
    "SORT": 510,
    "XMATCH": 520,
    "HLOOKUP": 530,
    "LOOKUP": 540,
    "CHOOSE": 550,
    "INDIRECT": 560,
    "OFFSET": 570,
    "ROW": 580,
    "COLUMN": 590,
    "ROWS": 600,
    "COLUMNS": 610,
    "ISBLANK": 620,
    "ISNUMBER": 630,
    "ISTEXT": 640,
    "ABS": 650,
    "INT": 660,
    "MOD": 670,
    "POWER": 680,
    "SQRT": 690,
    "PRODUCT": 700,
    "RAND": 710,
    "RANDBETWEEN": 720,
    "PMT": 730,
    "NPV": 740,
    "IRR": 750,
    "EDATE": 760,
    "NETWORKDAYS": 770,
    "WORKDAY": 780,
    "TIME": 790,
    "HOUR": 800,
    "MINUTE": 810,
    "SECOND": 820,
    "TEXTBEFORE": 830,
    "TEXTAFTER": 840,
    "TEXTSPLIT": 850,
    "SEQUENCE": 860,
    "LARGE": 870,
    "SMALL": 880,
    "RANK": 890,
    "RANK.EQ": 900,
    "COUNTBLANK": 910,
    "AVERAGEIFS": 920,
    "MAXIFS": 930,
    "MINIFS": 940,
    "STDEV": 950,
    "STDEV.S": 960,
    "VAR": 970,
    "VAR.S": 980,
}

_REGISTRY: dict[str, FormulaBase] = {}
# alias → canonical name.  e.g. "CONCATENATE" → "CONCAT"
_ALIASES: dict[str, str] = {}
# reverse map: instance id → canonical name, so register() can detect duplicates
_INSTANCE_TO_NAME: dict[int, str] = {}


def register_alias(alias: str, canonical: str) -> None:
    """Expose an Excel function name through an existing guided formula card."""
    if alias not in _REGISTRY:
        _ALIASES[alias] = canonical


def register(name: str):
    """Class decorator — registers a FormulaBase subclass under `name`.

    Multi-registering (e.g. CONCAT + CONCATENATE on the same class) only
    keeps the FIRST name as the canonical key in `_REGISTRY`; subsequent
    names go into `_ALIASES`.  This prevents duplicate cards on the home
    screen while still letting intent-matching hit any alias.

        @register("CONCAT")
        @register("CONCATENATE")
        class Concatenate(FormulaBase): ...

    _REGISTRY = {"CONCAT": <instance>}
    _ALIASES  = {"CONCATENATE": "CONCAT"}
    """

    def _decorator(cls: type) -> type:
        # Multi-decorator safety: if a previous @register on the SAME class
        # already instantiated, reuse that instance so `id()` stays identical.
        existing = getattr(cls, "_formula_instance", None)
        if existing is not None:
            instance = existing
        elif not isinstance(cls, FormulaBase):
            instance = cls()  # type: ignore[call-arg]
            cls._formula_instance = instance  # stash for sibling decorators
        else:
            instance = cls

        iid = id(instance)
        if iid in _INSTANCE_TO_NAME:
            # Duplicate class → this is an ALIAS, not a new formula
            canonical = _INSTANCE_TO_NAME[iid]
            _ALIASES[name] = canonical
            return cls

        # First time we see this instance → canonical registration
        _REGISTRY[name] = instance
        _INSTANCE_TO_NAME[iid] = name
        return cls

    return _decorator


def get_formula(name: str) -> FormulaBase | None:
    """Lookup by canonical name OR alias, case-insensitively."""
    key = str(name).strip().upper()
    if key in _REGISTRY:
        return _REGISTRY[key]
    canonical = _ALIASES.get(key)
    if canonical is not None:
        return _REGISTRY.get(canonical)
    return None


def all_formula_names(*, include_generic: bool = False) -> list[str]:
    """Canonical cards in evidence-informed frequency order, never import order."""
    names = [
        name
        for name, formula in _REGISTRY.items()
        if include_generic or not formula.is_generic
    ]
    return sorted(
        names,
        key=lambda name: (
            _REGISTRY[name].popularity
            if _REGISTRY[name].popularity is not None
            else _POPULARITY.get(name, 10_000),
            name,
        ),
    )
