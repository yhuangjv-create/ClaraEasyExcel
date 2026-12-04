"""Shared Excel-probing helpers for pre-write "one-click fix" suggestions.

All formulas that can be checked against live data (VLOOKUP-style lookups,
SUMIF/COUNTIF-style criteria, text extraction, ...) use these helpers so the
behaviour is identical everywhere:

  * resolve a reference into the actual value in Excel
  * read a whole column quickly
  * confirm whether a value exists in a range (True = missing, as VLOOKUP)
  * search every open workbook for the column that DOES contain the value
  * rebuild a reference keeping workbook/sheet prefixes and row extents
"""
from __future__ import annotations

import re

# ---------------------------------------------------------------------------
# A1 helpers
# ---------------------------------------------------------------------------


def col_to_idx(letters: str) -> int:
    """D → 4, AA → 27."""
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def idx_to_col(n: int) -> str:
    """4 → D, 27 → AA."""
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def auto_abs(ref: str) -> str:
    """Anchor columns (and rows when present): A2 → $A$2, B:B → $B:$B."""
    r = ref.strip()
    if not r:
        return r

    def _anchor(cell: str) -> str:
        if "!" in cell:
            sheet, inner = cell.rsplit("!", 1)
            return f"{sheet}!{_anchor(inner)}"
        m = re.match(r"^(\$?)([A-Z]+)(\$?)(\d+)$", cell)
        if m:
            _, letters, row_d, digits = m.groups()
            return f"${letters}${digits}"
        m2 = re.match(r"^(\$?)([A-Z]+)$", cell)
        if m2:
            return f"${m2.group(2).upper()}"
        return cell

    if ":" not in r:
        return _anchor(r)
    a, b = r.split(":", 1)
    return f"{_anchor(a)}:{_anchor(b)}"


def split_prefix(ref: str) -> tuple[str, str]:
    """'[Book]Sheet2'!$D:$F → ("'[Book]Sheet2'!", "$D:$F")."""
    t = ref.strip()
    if "!" in t:
        prefix, inner = t.rsplit("!", 1)
        return prefix + "!", inner
    return "", t


def parse_ref(ref: str) -> dict:
    """Parse any A1 reference into its pieces.

    "$D:$D"                     → {workbook:'', sheet:'', start_col:'D', end_col:'D',
                                    start_row:None, end_row:None}
    "Sheet2!$D$2:$F$300"        → {sheet:'Sheet2', start_col:'D', end_col:'F',
                                    start_row:2, end_row:300}
    "'[Book.xlsx]Sheet2'!$G:$L" → {workbook:'Book.xlsx', sheet:'Sheet2', ...}
    """
    t = ref.strip()
    info = {
        "workbook": "",
        "sheet": "",
        "start_col": "",
        "end_col": "",
        "start_row": None,
        "end_row": None,
    }
    m = re.search(r"\[([^\]]+)\]", t)
    if m:
        info["workbook"] = m.group(1)
        t = t[: m.start()] + t[m.end() :]
    if "!" in t:
        sheet_part, t = t.rsplit("!", 1)
        info["sheet"] = sheet_part.strip("'").strip()

    m = re.match(r"^\$?([A-Z]+)(\$?)(\d+)?\s*:\s*\$?([A-Z]+)(\$?)(\d+)?$", t.upper())
    if m:
        info["start_col"] = m.group(1)
        info["end_col"] = m.group(4)
        if m.group(3):
            info["start_row"] = int(m.group(3))
        if m.group(6):
            info["end_row"] = int(m.group(6))
    return info


def first_col_scan_ref(ref: str, scan_rows: int = 3000) -> str | None:
    """Whole/finite range → a readable N-row single-column scan of its first col."""
    info = parse_ref(ref)
    if not info["start_col"]:
        return None
    prefix, _ = split_prefix(ref)
    col = info["start_col"]
    return f"{prefix}${col}$1:${col}${scan_rows}"


def with_col(ref: str, new_col: str) -> str:
    """Swap the column in a reference, keeping prefix and row extents.

    "$D:$D"           → "$C:$C"
    "Sheet2!$D$2:$F$9"→ "Sheet2!$C$2:$F$9"
    """
    new_col = new_col.upper()
    info = parse_ref(ref)
    if not info["start_col"]:
        return ref
    prefix, inner = split_prefix(ref)
    cols = inner.split(":")
    if len(cols) == 1:
        return f"{prefix}${new_col}"
    a, b = cols
    a_new = re.sub(r"[A-Z]+", new_col, a.upper())
    b_new = re.sub(r"[A-Z]+", new_col, b.upper()) if len(cols) > 1 else b
    return f"{prefix}{a_new}:{b_new}"


def single_col_ref(ref: str, new_col: str) -> str:
    """Turn any reference into a single-column reference of `new_col`."""
    info = parse_ref(ref)
    prefix, _ = split_prefix(ref)
    col = new_col.upper()
    if info["start_row"] is not None and info["end_row"] is not None:
        return f"{prefix}${col}${info['start_row']}:${col}${info['end_row']}"
    if info["start_row"] is not None:
        return f"{prefix}${col}${info['start_row']}:${col}$1048576"
    return f"{prefix}${col}:${col}"


def compose_ref(workbook: str, sheet: str, inner: str, original: dict) -> str:
    """Build a reference to (workbook, sheet, inner), omitting parts that match."""
    need_wb = bool(workbook) and workbook != original.get("workbook", "")
    need_sheet = bool(sheet) and sheet != original.get("sheet", "")
    if not need_wb and not need_sheet:
        return inner
    if need_wb:
        raw = f"[{workbook}]{sheet}" if sheet else f"[{workbook}]"
        return f"'{raw}'!{inner}"
    if sheet.isalnum():
        return f"{sheet}!{inner}"
    return f"'{sheet}'!{inner}"


# ---------------------------------------------------------------------------
# Live-Excel reads
# ---------------------------------------------------------------------------


def norm(v) -> str:
    """Loose normalization used by data-cleanup and candidate searches."""
    if isinstance(v, str):
        return v.strip()
    return str(v)


def exact_match(left, right) -> bool:
    """Excel-like exact lookup equality: ignore case, not spaces or value type."""
    if isinstance(left, str) or isinstance(right, str):
        return (
            isinstance(left, str)
            and isinstance(right, str)
            and left.casefold() == right.casefold()
        )
    if isinstance(left, bool) or isinstance(right, bool):
        return isinstance(left, bool) and isinstance(right, bool) and left == right
    return left == right


def resolve_value(bridge, ref: str):
    """Turn a formula argument into a plain Python value."""
    r = str(ref).strip()
    # Resolve the cell inside a wildcard expression before checking whether the
    # whole argument is quoted: "*"&Sheet2!B2&"*" also starts/ends with quotes.
    if r.upper().startswith('"*"&'):
        inner = r[4:]
        if inner.upper().endswith('&"*"'):
            inner = inner[:-4]
        if is_cell_ref(inner):
            r = inner
    if (r.startswith('"') and r.endswith('"')) or (
        r.startswith("'") and r.endswith("'")
    ):
        inner = r[1:-1]
        # A quoted literal may itself contain '&' ("A&B").  A composite
        # expression such as "A"&B2 cannot be resolved by reading one cell.
        if '"' not in inner:
            return inner
        return None
    if is_cell_ref(r) or "!" in r:
        try:
            return bridge.read_cell_value(r)
        except Exception:
            return None
    return r


def read_column(bridge, scan_ref: str) -> list | None:
    try:
        return bridge.read_range_values(scan_ref)
    except Exception:
        return None


def value_in_range(
    bridge, value_ref: str, range_ref: str, *, exact: bool = True
) -> bool | None:
    """True = value confirmed missing; False = found; None = cannot tell.

    Lookup functions use exact type-sensitive matching. Criteria functions pass
    exact=False because Excel coerces numeric criteria strings differently.
    """
    try:
        value = resolve_value(bridge, value_ref)
        if value is None:
            return None
        scan = first_col_scan_ref(range_ref)
        if not scan:
            return None
        values = read_column(bridge, scan)
        if values is None:
            return None
        if exact:
            for v in values:
                if v is not None and exact_match(value, v):
                    return False
        else:
            target = norm(value)
            for v in values:
                if v is not None and norm(v) == target:
                    return False
        return True
    except Exception:
        return None


def find_columns(bridge, value) -> list[dict]:
    try:
        return bridge.find_lookup_candidates(
            value, exclude_workbook="", exclude_sheet="", exclude_col=""
        )
    except Exception:
        return []


def prefer_candidate(candidates: list[dict], original: dict) -> dict | None:
    """Prefer same workbook+sheet, then same workbook, then anything."""
    if not candidates:
        return None

    def _rank(c: dict) -> int:
        same_wb = (c.get("workbook") or "") == original.get("workbook", "")
        same_sheet = (c.get("sheet") or "") == original.get("sheet", "")
        if same_wb and same_sheet:
            return 0
        if same_wb:
            return 1
        return 2

    return sorted(candidates, key=_rank)[0]


def same_place(cand: dict, original: dict) -> bool:
    return (cand.get("workbook") or "") == original.get("workbook", "") and (
        cand.get("sheet") or ""
    ) == original.get("sheet", "")


def candidate_location(cand: dict) -> str:
    wb = f"{cand.get('workbook')} / " if cand.get("workbook") else ""
    return f"{wb}{cand.get('sheet', '')} {cand.get('col_letter', '')} 列"


# ---------------------------------------------------------------------------
# Static formula-shape helpers (no Excel needed)
# ---------------------------------------------------------------------------


def split_args(body: str) -> list[str]:
    """Split a formula body into its OUTERMOST function's top-level args.

    'VLOOKUP(A1, B:C, 2, FALSE)' → ['A1', 'B:C', '2', 'FALSE']
    Quotes and nested parentheses are respected.
    """
    t = str(body).strip().lstrip("=")
    if "(" not in t:
        return []
    inner = t[t.find("(") + 1 : t.rfind(")")] if ")" in t else t[t.find("(") + 1 :]
    args, cur, depth, in_str = [], "", 0, False
    for ch in inner + ",":
        if ch == '"':
            in_str = not in_str
        if not in_str:
            if ch in "([{":
                depth += 1
            elif ch in ")]}":
                depth -= 1
        if ch == "," and depth == 0 and not in_str:
            args.append(cur.strip())
            cur = ""
        else:
            cur += ch
    return args


def replace_arg(formula: str, index: int, replacement: str) -> str | None:
    """Replace one top-level argument without touching function names or strings."""
    text = str(formula).strip()
    leading = "=" if text.startswith("=") else ""
    body = text[1:] if leading else text
    opening = body.find("(")
    if opening < 0 or not body.endswith(")"):
        return None
    parts = split_args(body)
    if not 0 <= index < len(parts):
        return None
    parts[index] = str(replacement).strip()
    return f"{leading}{body[:opening]}({', '.join(parts)})"


def replace_arg_path(
    formula: str, path: tuple[int, ...], replacement: str
) -> str | None:
    """Replace an argument at a nested path such as (1, 0) for INDEX+MATCH."""
    if not path:
        return None
    if len(path) == 1:
        return replace_arg(formula, path[0], replacement)
    parts = split_args(formula)
    if not 0 <= path[0] < len(parts):
        return None
    nested = replace_arg_path(parts[path[0]], path[1:], replacement)
    if nested is None:
        return None
    return replace_arg(formula, path[0], nested)


def fullwidth_punctuation_fix(formula: str) -> tuple[str, list[str]] | None:
    """Normalize Chinese/full-width formula syntax without changing literals."""
    punctuation = {
        "，": ",",
        "、": ",",
        "（": "(",
        "）": ")",
        "：": ":",
        "＝": "=",
        "＞": ">",
        "＜": "<",
    }
    text = str(formula).strip()
    output: list[str] = []
    changes: list[str] = []
    quote: str | None = None
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == '"':
            output.append(ch)
            if quote == "straight" and i + 1 < len(text) and text[i + 1] == '"':
                output.append('"')
                i += 2
                continue
            if quote is None:
                quote = "straight"
            elif quote == "straight":
                quote = None
            i += 1
            continue
        if ch in "“”＂":
            if quote == "straight":
                output.append(ch)
                i += 1
                continue
            output.append('"')
            changes.append(f"{ch} → \"")
            quote = "curly" if quote is None else None
            i += 1
            continue
        replacement = punctuation.get(ch) if quote is None else None
        if replacement is not None:
            output.append(replacement)
            changes.append(f"{ch} → {replacement}")
        else:
            output.append(ch)
        i += 1
    if not changes:
        return None
    return "".join(output), changes


def missing_function_parentheses_fix(formula: str) -> str | None:
    """Append only definitely missing FUNCTION closing parentheses.

    Arithmetic/grouping parentheses, unterminated strings, and excess closing
    parentheses are deliberately left alone because their intended fix is not
    unique. Every opening parenthesis accepted here follows a function name.
    """
    text = str(formula).strip()
    balance = 0
    in_string = False
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == '"':
            if in_string and i + 1 < len(text) and text[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
            i += 1
            continue
        if not in_string:
            if ch == "(":
                prefix = text[:i].rstrip()
                if re.search(r"[A-Za-z_][A-Za-z0-9_.]*$", prefix) is None:
                    return None
                balance += 1
            elif ch == ")":
                balance -= 1
                if balance < 0:
                    return None
        i += 1
    if in_string or balance <= 0:
        return None
    return text + ")" * balance


_CELL_ONLY_RE = re.compile(r"^('[^']+'!|[A-Za-z0-9_一-鿿]+!)?\$?[A-Z]{1,3}\$?\d+$")


def is_cell_ref(text: str) -> bool:
    return bool(_CELL_ONLY_RE.match(str(text).strip()))


def quote_criteria(criteria: str) -> str | None:
    """Return the properly quoted criterion, or None when already fine.

    >100        → ">100"        (operator + number needs quotes)
    >A2         → ">"&A2        (operator + cell must concatenate)
    苹果        → "苹果"        (bare text needs quotes)
    ">=100"     → None          (already quoted)
    A2 / 100    → None          (cell ref / plain number are valid as-is)
    """
    c = str(criteria).strip()
    if not c or c.startswith('"'):
        return None
    m = re.match(r"^(>=|<=|<>|>|<|=)(.+)$", c)
    if m:
        op, rest = m.group(1), m.group(2).strip()
        if not rest:
            return None
        if is_cell_ref(rest) or "(" in rest:
            return f'"{op}"&{rest}'
        return f'"{op}{rest}"'
    if c.upper() in ("TRUE", "FALSE"):
        return None
    try:
        float(c)
        return None
    except ValueError:
        pass
    if is_cell_ref(c):
        return None
    if any(ch in c for ch in '",()'):
        return None
    return f'"{c}"'


def quote_text_value(value: str) -> str | None:
    """IF/IFS return values: bare text like 及格 → "及格"; refs/numbers stay."""
    v = str(value).strip()
    if not v or v.startswith('"') or v.upper() in ("TRUE", "FALSE"):
        return None
    try:
        float(v)
        return None
    except ValueError:
        pass
    if is_cell_ref(v) or "(" in v or any(ch in v for ch in '",'):
        return None
    return f'"{v}"'


def numeric_argument_cards(
    formula: str,
    indexes: tuple[int, ...],
    bridge=None,
) -> list:
    """Repair quoted numeric literals and CONFIRMED numeric-text cells.

    No cell is converted without reading its actual value first. Non-numeric
    text, dates, names, formulas, and ambiguous expressions stay unchanged.
    """
    from mkr.formulas.base import Suggestion

    parts = split_args(formula)
    fixed = formula
    changes: list[tuple[str, str]] = []
    for index in indexes:
        if index >= len(parts):
            continue
        raw = parts[index].strip()
        replacement = None
        if re.fullmatch(
            r'"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?"',
            raw,
        ):
            replacement = raw[1:-1]
        elif bridge is not None and is_cell_ref(raw):
            try:
                value = resolve_value(bridge, raw)
            except Exception:
                value = None
            if isinstance(value, str):
                cleaned = value.replace("\u00a0", " ").strip()
                try:
                    float(cleaned)
                except ValueError:
                    cleaned = ""
                if cleaned:
                    replacement = (
                        f'VALUE(TRIM(SUBSTITUTE({raw}, UNICHAR(160), " ")))'
                    )
        if replacement is None:
            continue
        updated = replace_arg(fixed, index, replacement)
        if updated is not None:
            fixed = updated
            changes.append((raw, replacement))
    if not changes:
        return []
    changes_zh = "、".join(f"{old} → {new}" for old, new in changes)
    changes_en = ", ".join(f"{old} → {new}" for old, new in changes)
    return [
        Suggestion(
            zh_title="数字参数被写成了文本，一键转成数值",
            en_title="Numeric arguments stored as text — convert them",
            zh_detail=(
                "已确认参数是可转换的数字文本；继续在原位置保留引号可能依赖 Excel 的隐式转换。"
                f"本次修正：{changes_zh}。"
            ),
            en_detail=(
                "The arguments were confirmed to be numeric text; relying on implicit coercion is fragile. "
                f"Changes: {changes_en}."
            ),
            zh_fix=fixed,
            en_fix=fixed,
            zh_plan="只转换已确认的数字参数，其他条件和引用保持不变。",
            en_plan="Convert only confirmed numeric arguments; all other conditions and references stay unchanged.",
        )
    ]


def bounded_single_col_scan(ref: str, scan_rows: int = 3000) -> str | None:
    """Preserve a finite range's row bounds and cap whole-column live scans."""
    info = parse_ref(ref)
    if not info["start_col"] or info["start_col"] != info["end_col"]:
        return None
    prefix, _ = split_prefix(ref)
    col = info["start_col"]
    start = info["start_row"] or 1
    requested_end = info["end_row"] or (start + scan_rows - 1)
    end = min(requested_end, start + scan_rows - 1)
    return f"{prefix}${col}${start}:${col}${end}"


def criteria_quote_cards(formula: str, criteria_args: list[tuple[int, str]]) -> list:
    """Quote every bare criterion in one fix, by top-level argument position."""
    from mkr.formulas.base import Suggestion

    fix = formula
    changes: list[tuple[str, str]] = []
    for index, raw in criteria_args:
        criteria = str(raw).strip()
        quoted = quote_criteria(criteria)
        if quoted is None:
            continue
        updated = replace_arg(fix, index, quoted)
        if updated is None:
            continue
        fix = updated
        changes.append((criteria, quoted))
    if not changes:
        return []
    changes_zh = "、".join(f"{old} → {new}" for old, new in changes)
    changes_en = ", ".join(f"{old} → {new}" for old, new in changes)
    return [
        Suggestion(
            zh_title="条件写法不规范，一键修正引号",
            en_title="Criteria are not quoted correctly — fix them",
            zh_detail=(
                '比较运算 + 单元格引用必须写成 ">"&A2；纯文本条件必须加英文双引号。'
                f"本次同时修正：{changes_zh}。"
            ),
            en_detail=(
                'Comparisons with cell references use ">"&A2 and plain text uses double quotes. '
                f"Changes: {changes_en}."
            ),
            zh_fix=fix,
            en_fix=fix,
            zh_plan="一次性修正所有条件的引号，区域和其他参数保持不变。",
            en_plan="Quote every affected criterion at once; leave ranges and other arguments unchanged.",
        )
    ]


_RANGE_TOKEN_RE = re.compile(
    r"((?:'[^']+'|[A-Za-z0-9_一-鿿]+)!)?\$?[A-Z]{1,3}\$?\d*\s*:\s*\$?[A-Z]{1,3}\$?\d*"
)


def abs_range_fix(formula: str) -> tuple[str, list[str]] | None:
    """Find UNANCHORED range refs (A1:B9, C:I, Sheet2!D2:D9) and lock them.

    Returns (fixed_formula, [refs...]) or None when everything is anchored.
    Matches inside quoted strings are ignored.
    """
    body = str(formula).strip()
    targets: list[str] = []
    replacements: list[tuple[int, int, str]] = []
    for m in _RANGE_TOKEN_RE.finditer(body):
        if body.count('"', 0, m.start()) % 2 == 1:
            continue  # inside a string literal
        token = m.group(0)
        inner = token.rsplit("!", 1)[-1]
        parts = [part.strip() for part in inner.split(":")]
        if all(re.match(r"^\$[A-Z]{1,3}(?:\$\d+)?$", part) for part in parts):
            continue
        targets.append(token)
        replacements.append((m.start(), m.end(), auto_abs(token)))
    if not targets:
        return None
    fix = body
    for start, end, replacement in reversed(replacements):
        fix = fix[:start] + replacement + fix[end:]
    return fix, targets


# ---------------------------------------------------------------------------
# Live value-shape checks: numbers stored as text, stray spaces
# ---------------------------------------------------------------------------


def _number_texts(raw) -> set[str]:
    """Texts that would represent the same number: 20260929.0 → {'20260929', ...}."""
    texts = {str(raw).strip()}
    try:
        f = float(raw)
        if f.is_integer():
            texts.add(str(int(f)))
    except (TypeError, ValueError):
        pass
    return texts


def value_shape_cards(
    formula: str,
    bridge,
    lookup_ref: str,
    range_ref: str,
    *,
    lookup_path: tuple[int, ...] = (0,),
) -> list:
    """One-click fixes when the value EXISTS in the column but never matches
    because of a number/text type mismatch or invisible spaces.

    Called only after value_in_range() confirmed an exact-match miss.
    """
    from mkr.formulas.base import Suggestion

    cards: list = []
    if not bridge or not lookup_ref or not range_ref:
        return cards
    raw = resolve_value(bridge, lookup_ref)
    if raw is None:
        return cards
    scan = first_col_scan_ref(range_ref)
    if not scan:
        return cards
    values = read_column(bridge, scan)
    if not values:
        return cards
    cells = [v for v in values if v is not None]
    raw_ref = str(lookup_ref).strip()
    target_ref = raw_ref
    wildcard = raw_ref.upper().startswith('"*"&') and raw_ref.upper().endswith('&"*"')
    if wildcard:
        target_ref = raw_ref[4:-4]
    is_ref = is_cell_ref(target_ref)

    def _expr(template: str) -> str:
        expr = template.format(ref=target_ref)
        return f'"*"&{expr}&"*"' if wildcard else expr

    def _wrap(expr: str) -> str | None:
        return replace_arg_path(formula, lookup_path, expr)

    def _card(title_zh, title_en, detail_zh, detail_en, expr, plan_zh, plan_en):
        fix = _wrap(expr) if is_ref else None
        cards.append(
            Suggestion(
                zh_title=title_zh, en_title=title_en,
                zh_detail=detail_zh, en_detail=detail_en,
                zh_fix=fix, en_fix=fix, zh_plan=plan_zh, en_plan=plan_en,
            )
        )

    # ① Lookup value itself carries stray spaces → TRIM it.
    if isinstance(raw, str) and raw != raw.strip():
        target = raw.strip()
        if any(isinstance(v, str) and exact_match(v, target) for v in cells):
            _card(
                "查找值首尾有空格，去空格后就能匹配",
                "Lookup value has stray spaces — TRIM fixes it",
                f"查找值实际是「{raw}」，去掉首尾空格后与查找列里的值一致。",
                f"The lookup value is literally '{raw}'; trimmed it matches a cell.",
                _expr("TRIM({ref})"),
                f"把查找值改成 TRIM({lookup_ref})，先去掉首尾空格再查找。",
                f"Wrap the lookup in TRIM({lookup_ref}) to strip spaces first.",
            )
            return cards

    # ② Number lookup vs text column → convert lookup to text.
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        texts = _number_texts(raw)
        if any(isinstance(v, str) and v in texts for v in cells):
            _card(
                "查找值是数字，查找列里是文本 — 转成文本就能匹配",
                "Number lookup vs text column — convert to text",
                "查找列里的数字是以文本形式存放的（常有绿色小三角），"
                "数字和文本在 Excel 里不相等。",
                "The column stores numbers as text; a number never equals text.",
                _expr('{ref}&""'),
                f'把查找值改成 {lookup_ref}&""，转成文本后再匹配。',
                'Append &"" to the lookup to compare as text.',
            )
            return cards

    # ③ Text lookup vs numeric column → VALUE() the lookup.
    if isinstance(raw, str):
        try:
            num = float(raw.strip())
        except ValueError:
            num = None
        if num is not None and any(
            isinstance(v, (int, float)) and not isinstance(v, bool) and float(v) == num
            for v in cells
        ):
            _card(
                "查找值是文本，查找列里是数字 — 用 VALUE 转数字",
                "Text lookup vs numeric column — VALUE() fixes it",
                "查找值被当成文本，而查找列里是真正的数字。",
                "The lookup is text but the column holds real numbers.",
                _expr("VALUE({ref})"),
                f"把查找值改成 VALUE({lookup_ref})，转成数字后再匹配。",
                f"Wrap the lookup in VALUE({lookup_ref}) to compare as a number.",
            )
            return cards

    # ④ Column cells carry stray spaces → cannot fix from the lookup side.
    target = norm(raw)
    if not any(exact_match(raw, v) for v in cells) and any(
        isinstance(v, str) and v.strip() == target and v != v.strip() for v in cells
    ):
        cards.append(
            Suggestion(
                zh_title="查找列里的值带有多余空格",
                en_title="Column values contain stray spaces",
                zh_detail=(
                    "查找列里存在去掉空格后与查找值相同的单元格。"
                    "这是数据本身的问题：请先在该列用「查找替换」删除空格，"
                    "或加辅助列 =TRIM(单元格) 后再对辅助列查找。"
                ),
                en_detail=(
                    "A cell equals the lookup once spaces are stripped. Clean the "
                    "column first (Find & Replace) or look up against a TRIM helper column."
                ),
            )
        )
    return cards


# ---------------------------------------------------------------------------
# Criteria helpers (SUMIF / COUNTIF family)
# ---------------------------------------------------------------------------


def plain_text_criteria(criteria: str) -> str | None:
    """Return the literal text of a criterion, or None when not checkable.

    Checkable: "已完成", "=张三", 已完成 (bare text)
    Not checkable: ">=100", "<>0", "a*b", "", "=A1"
    """
    c = str(criteria).strip()
    if not c:
        return None
    if c.startswith('"') and c.endswith('"') and len(c) >= 2:
        c = c[1:-1].strip()
    if not c:
        return None
    if c[0] in "<>=!" or "*" in c or "?" in c:
        return None
    # A bare number is handled by value comparison, not text criteria.
    try:
        float(c)
        return None
    except ValueError:
        pass
    return c


def wildcard_criterion(criteria: str) -> str | None:
    """'"苹果"' → '"*苹果*"'  (contains-match), skipping already-wildcarded."""
    text = plain_text_criteria(criteria)
    if text is None:
        return None
    return f'"*{text}*"'


def rewrite_criteria(formula_body: str, old: str, new: str) -> str:
    """Replace the top-level argument whose complete text is the criterion."""
    for index, arg in enumerate(split_args(formula_body)):
        if arg == str(old).strip():
            fixed = replace_arg(formula_body, index, new)
            if fixed is not None:
                return fixed
    return formula_body


def criteria_cards(
    formula: str,
    bridge,
    pairs: list[tuple[str, str]],
    func_name: str,
) -> list:
    """Build one-click fixes for SUMIF/COUNTIF-family criteria.

    `pairs` is [(range_ref, criteria_literal), ...] in build order.
    Only plain text criteria are probed (numbers/operators are not errors).
    Returns [] when every checkable criterion has at least one match.
    """
    from mkr.formulas.base import Suggestion

    if not bridge:
        return []
    for range_ref, criteria in pairs:
        if not range_ref or not criteria:
            continue
        text = plain_text_criteria(criteria)
        if text is None:
            continue
        try:
            missing = value_in_range(bridge, f'"{text}"', range_ref, exact=False)
        except Exception:
            continue
        if missing is not True:
            continue

        cards: list = []
        # 1) Column actually contains the text → point the range at it.
        info = parse_ref(range_ref)
        value = resolve_value(bridge, f'"{text}"')
        cand = prefer_candidate(find_columns(bridge, value), info)
        if cand and same_place(cand, info):
            old_abs = auto_abs(range_ref)
            new_range = with_col(old_abs, cand["col_letter"])
            if old_abs in formula:
                fix = formula.replace(old_abs, new_range, 1)
                cards.append(
                    Suggestion(
                        zh_title=(
                            f"🔍 条件值在 {cand['sheet']} 的 {cand['col_letter']} 列，"
                            f"不在当前条件列"
                        ),
                        en_title=(
                            f"🔍 Criterion lives in column {cand['col_letter']} "
                            f"of {cand['sheet']}, not the selected column"
                        ),
                        zh_detail=(
                            f"直接扫 Excel：{candidate_location(cand)}里能找到「{text}」，"
                            f"但当前条件区域 {range_ref} 里没有。"
                        ),
                        en_detail=(
                            f"Excel-wide scan finds \"{text}\" in {candidate_location(cand)} "
                            f"but not in {range_ref}."
                        ),
                        zh_fix=fix,
                        en_fix=fix,
                        zh_plan=(
                            f"把 {func_name} 的条件区域从 {range_ref} 换成 {new_range}，"
                            f"条件值不变。"
                        ),
                        en_plan=(
                            f"Point the {func_name} criteria range to {new_range} "
                            f"instead of {range_ref}; keep the criterion unchanged."
                        ),
                    )
                )
        # 2) Partial match intended → wildcard criterion.
        wc = wildcard_criterion(criteria)
        if wc and wc != criteria and criteria in formula:
            fix = rewrite_criteria(formula, criteria, wc)
            cards.append(
                Suggestion(
                    zh_title="条件改通配符（包含匹配）",
                    en_title="Use a wildcard (contains) criterion",
                    zh_detail=(
                        f"当前条件 {criteria} 在条件区域里一个都没有。"
                        "如果只想模糊匹配，可改成通配符。"
                    ),
                    en_detail=(
                        f"No cell equals {criteria}. If a partial match is intended, "
                        "switch to a wildcard criterion."
                    ),
                    zh_fix=fix,
                    en_fix=fix,
                    zh_plan=f"把条件 {criteria} 改成 {wc}，只统计包含「{text}」的行。",
                    en_plan=f"Change {criteria} to {wc} so rows containing \"{text}\" are counted.",
                )
            )
        return cards
    return []
