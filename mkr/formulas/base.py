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
        return [
            Suggestion(
                zh_title=f"Excel 返回了 {error}",
                en_title=f"Excel returned {error}",
                zh_detail="请检查参数是否合理，或用 IFERROR 套一层容错。",
                en_detail="Check parameters or wrap with IFERROR.",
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
_REGISTRY: dict[str, FormulaBase] = {}
# alias → canonical name.  e.g. "CONCATENATE" → "CONCAT"
_ALIASES: dict[str, str] = {}
# reverse map: instance id → canonical name, so register() can detect duplicates
_INSTANCE_TO_NAME: dict[int, str] = {}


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
    """Lookup by canonical name OR alias."""
    if name in _REGISTRY:
        return _REGISTRY[name]
    canonical = _ALIASES.get(name)
    if canonical is not None:
        return _REGISTRY.get(canonical)
    return None


def all_formula_names() -> list[str]:
    """Only canonical names (no duplicates from aliases)."""
    return list(_REGISTRY.keys())
