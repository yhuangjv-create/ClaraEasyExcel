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
    """Exact-match normalization: strings stripped, numbers → str()."""
    if isinstance(v, str):
        return v.strip()
    return str(v)


def resolve_value(bridge, ref: str):
    """Turn a formula argument into a plain Python value."""
    r = str(ref).strip()
    if (r.startswith('"') and r.endswith('"')) or (
        r.startswith("'") and r.endswith("'")
    ):
        return r[1:-1]
    m = re.search(r"&?\$?[A-Z]+\$?\d+&?", r.upper())
    if m and r.upper().startswith('"*"&'):
        r = m.group(0).strip("&")
    if re.match(r"^\$?[A-Z]+\$?\d+$", r) or "!" in r:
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


def value_in_range(bridge, value_ref: str, range_ref: str) -> bool | None:
    """True = value confirmed missing; False = found; None = cannot tell."""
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
    """Replace exactly one occurrence of a criteria literal in a formula."""
    return formula_body.replace(old, new, 1)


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
            missing = value_in_range(bridge, f'"{text}"', range_ref)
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
