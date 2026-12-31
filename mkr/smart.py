"""Plain-language → live formula engine (v2.0.x).

The user leaves the cursor in an Excel cell, types the ask into the sidecar
search box and presses Enter.  Instead of a keyword search, the formula is
built from the *real* data extent of the sheet and written straight into that
cell:

    "给A列求和"        → =SUM($A$2:$A$87)      (header in A1 is skipped)
    "求第8行最大值"     → =MAX($C$8:$H$8)       (row 8, real extent)
    "A列大于100的个数"  → =COUNTIF($A$2:$A$87,">100")
    "本列平均值"        → =AVERAGE($B$2:$B$40)  (the block above the cursor)

Three rules keep a wrong guess from landing in a spreadsheet:
  * Nothing runs unless the user names a column ("A列" / "column A"), a row
    ("第8行" / "row 8") or says "本列"/"本行" — a bare "求和" still only lists
    formula cards.
  * The range is the real used extent of that column/row, not a guessed
    A1:A10.
  * A formula is never written where it would reference itself: when the
    cursor sits inside the range being aggregated, only the block before the
    cursor is used, and the formula shows exactly that.

Deterministic by design: no network, no model — the same sentence over the
same data always produces the same formula.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from mkr.formulas.probe import col_to_idx, idx_to_col

# ---------- result shapes ----------


@dataclass(frozen=True)
class Ask:
    """What the sentence asked for, before the sheet is inspected."""

    function: str  # SUM / AVERAGE / … / SUMIF / COUNTIF / COUNTUNIQUE
    column: str = ""  # explicit column ("A"); "" = the cursor's own column
    end_column: str = ""  # only for an explicit rectangle like "A1:C9"
    start_row: int | None = None
    end_row: int | None = None
    row: int | None = None  # explicit row ("第8行"); the row axis when set
    relative: bool = False  # "本列" — aggregate the block above the cursor
    row_relative: bool = False  # "本行" — aggregate the block left of the cursor
    criteria: str = ""  # ready-to-use Excel criterion, e.g. ">100"


@dataclass(frozen=True)
class Plan:
    """A formula resolved against the live sheet, ready to write."""

    formula: str  # body without '='
    address: str  # cell it goes into ("C5")
    function: str
    ref: str  # the range the formula actually used ("$A$2:$A$87")


# ---------- sentence parsing ----------

# Longest phrase first, so "非空计数" is not eaten by "计数".
_AGGREGATES: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("SUM", ("求和", "合计", "加总", "总和", "总计", "累加", "加起来", "sum", "total")),
    ("AVERAGE", ("平均值", "平均数", "均值", "平均", "average", "mean")),
    ("COUNTA", ("非空计数", "非空个数", "非空数量", "counta", "non-empty")),
    ("COUNT", ("计数", "个数", "数量", "数字个数", "count")),
    ("MAX", ("最大值", "最高值", "最大", "最高", "max")),
    ("MIN", ("最小值", "最低值", "最小", "最低", "min")),
    ("MEDIAN", ("中位数", "median")),
    ("PRODUCT", ("乘积", "连乘", "product")),
    ("STDEV", ("标准差", "stdev")),
)

_UNIQUE_WORDS = (
    "去重计数",
    "不重复",
    "去重统计",
    "去掉重复后",
    "unique",
    "distinct",
)

_CRITERIA_FUNCTIONS = {
    "SUM": "SUMIF",
    "AVERAGE": "AVERAGEIF",
    "COUNT": "COUNTIF",
    "COUNTA": "COUNTIF",
}

# A1 range first: "A2:A100", "A:A", "A1:C9".
_RANGE_RE = re.compile(
    r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3})\$?(\d+)?\s*:\s*\$?([A-Za-z]{1,3})\$?(\d+)?"
)
# "第8行" / "第 8 行"
_ROW_SPEC_RE = re.compile(r"第\s*(\d{1,7})\s*行")
# "row 8"
_ROW_EN_RE = re.compile(r"\brow\s+(\d{1,7})\b", re.I)
# "A列" / "AB 列"
_COLUMN_RE = re.compile(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3})\s*列")
# "column A" / "col. B"
_COLUMN_EN_RE = re.compile(r"\b(?:column|col)\.?\s*([A-Za-z]{1,3})\b")
# "第 3 列"
_COLUMN_IDX_RE = re.compile(r"第\s*(\d{1,4})\s*列")
# "本列" / "this column"
_RELATIVE_RE = re.compile(r"(本列|这一列|这列|当前列|此列|同一列|this column|current column)")
# "本行" / "this row"
_RELATIVE_ROW_RE = re.compile(r"(本行|这一行|这行|当前行|此行|this row|current row)")

# operator + value; the value stops at the particles that follow it in a
# sentence ("大于100的求和" → "100").
_CRITERIA_RE = re.compile(
    r"(大于等于|小于等于|不等于|大于|小于|等于|包含|不含|>=|<=|!=|<>|>|<|=)"
    r"\s*([0-9]+(?:\.[0-9]+)?|\"[^\"]*\"|'[^']*'|[^\s，。；、,的时中里]*)"
)

_OPERATORS = {
    "大于等于": ">=",
    "小于等于": "<=",
    "不等于": "<>",
    "大于": ">",
    "小于": "<",
    "等于": "=",
    "包含": "",
    "不含": "<>",
    ">=": ">=",
    "<=": "<=",
    "!=": "<>",
    "<>": "<>",
    ">": ">",
    "<": "<",
    "=": "=",
}

_MAX_ROW = 1048576
_MAX_COL = 16384


def _criterion(match: re.Match[str]) -> str:
    """Turn "大于 100" into the Excel criterion '">100"'."""
    word, raw = match.group(1), match.group(2).strip().strip("\"'")
    op = _OPERATORS.get(word, "")
    if not raw:
        return ""
    if word == "包含":
        return f'"*{raw}*"'
    if word == "不含":
        return f'"<>*{raw}*"'
    return f'"{op}{raw}"'


def _aggregate(query: str) -> str:
    """The aggregate the sentence asks for, longest phrase wins."""
    best, best_len = "", 0
    for function, words in _AGGREGATES:
        for word in words:
            if word in query and len(word) > best_len:
                best, best_len = function, len(word)
    return best


def parse(query: str) -> Ask | None:
    """Sentence → Ask.  None when it is not a command we can execute."""
    text = (query or "").strip()
    if not text:
        return None
    lowered = text.lower()

    unique = any(word in lowered for word in _UNIQUE_WORDS)
    function = _aggregate(lowered)
    if not function and not unique:
        return None

    column = ""
    end_column = ""
    start_row: int | None = None
    end_row: int | None = None
    row: int | None = None
    relative = False
    row_relative = False

    range_hit = _RANGE_RE.search(text)
    if range_hit:
        column = range_hit.group(1).upper()
        end_column = range_hit.group(3).upper()
        start_row = int(range_hit.group(2)) if range_hit.group(2) else None
        end_row = int(range_hit.group(4)) if range_hit.group(4) else None
        if start_row and start_row == end_row and column != end_column:
            # "A8:C8" is a row range, not a column one
            row, end_column = start_row, end_column
    else:
        row_hit = _ROW_SPEC_RE.search(text) or _ROW_EN_RE.search(text)
        if row_hit:
            row = int(row_hit.group(1))
            if not 1 <= row <= _MAX_ROW:
                return None
            col_hit = _COLUMN_RE.search(text) or _COLUMN_EN_RE.search(text)
            if col_hit:
                column = col_hit.group(1).upper()
        else:
            col_hit = _COLUMN_RE.search(text) or _COLUMN_EN_RE.search(text)
            if col_hit:
                column = col_hit.group(1).upper()
            else:
                idx_hit = _COLUMN_IDX_RE.search(text)
                if idx_hit:
                    idx = int(idx_hit.group(1))
                    if 1 <= idx <= _MAX_COL:
                        column = idx_to_col(idx)
            if not column:
                if _RELATIVE_RE.search(lowered):
                    relative = True
                elif _RELATIVE_ROW_RE.search(lowered):
                    row_relative = True
    if not column and not relative and row is None and not row_relative:
        return None  # no target named → leave it to the card search

    criteria = ""
    if not unique:
        crit_hit = _CRITERIA_RE.search(text)
        if crit_hit:
            criteria = _criterion(crit_hit)
    if unique:
        function = "COUNTUNIQUE"
    elif criteria:
        function = _CRITERIA_FUNCTIONS.get(function, "")
        if not function:
            return None
    if not function:
        return None

    return Ask(
        function=function,
        column=column,
        end_column=end_column,
        start_row=start_row,
        end_row=end_row,
        row=row,
        relative=relative,
        row_relative=row_relative,
        criteria=criteria,
    )


# ---------- sheet context ----------


def _split_address(address: str) -> tuple[str, int]:
    """'C5' → ("C", 5)."""
    match = re.match(r"^\$?([A-Za-z]{1,3})\$?(\d+)$", str(address).strip())
    if not match:
        return "", 0
    return match.group(1).upper(), int(match.group(2))


def _used_extent(values: list) -> tuple[int, int] | None:
    """(first, last) 1-based index of the non-empty block; None if empty."""
    rows = [i + 1 for i, value in enumerate(values) if value is not None and value != ""]
    if not rows:
        return None
    return rows[0], rows[-1]


def _skip_header(values: list, first_row: int, last_row: int) -> int:
    """Treat a text first cell as a column header when more data follows.

    Spreadsheets label their columns, and a header would otherwise be counted
    by COUNTA / the distinct count (aggregates ignore text on their own).  A
    headerless text column therefore loses its first row — the written formula
    shows the range, so "Ctrl+Z" is one keystroke away.
    """
    head = values[first_row - 1] if first_row - 1 < len(values) else None
    if not isinstance(head, str) or not head.strip():
        return first_row
    below = values[first_row:last_row]
    if any(value is not None and value != "" for value in below):
        return first_row + 1
    return first_row


def _build(function: str, ref: str, criteria: str) -> str:
    if function == "COUNTUNIQUE":
        return f'SUMPRODUCT(({ref}<>"")/COUNTIF({ref},{ref}&""))'
    if criteria:
        return f"{function}({ref},{criteria})"
    return f"{function}({ref})"


def _make_plan(ask: Ask, address: str, ref: str) -> Plan:
    return Plan(
        formula=_build(ask.function, ref, ask.criteria),
        address=address,
        function=ask.function,
        ref=ref,
    )


def _plan_column(
    bridge, ask: Ask, address: str, target_col: str, target_row: int
) -> Plan | None:
    column = ask.column or target_col
    end_column = ask.end_column or column
    start_row, end_row = ask.start_row, ask.end_row

    if end_column != column:
        # Explicit rectangle, e.g. "A1:C9求和" — the user drew the box.
        if not (start_row and end_row):
            return None
        inside = (
            col_to_idx(column) <= col_to_idx(target_col) <= col_to_idx(end_column)
            and start_row <= target_row <= end_row
        )
        if inside:
            return None
        return _make_plan(
            ask, address, f"${column}${start_row}:${end_column}${end_row}"
        )

    if start_row is None and end_row is None:
        result = bridge.column_snapshot(column)
        if not isinstance(result, dict) or not result.get("ok"):
            return None
        values = list((result.get("data") or {}).get("values") or [])
        extent = _used_extent(values)
        if extent is None:
            # An empty column has nothing to aggregate — a whole-column ref
            # would also be circular when the cursor sits in that column.
            if column == target_col:
                return None
            return _make_plan(ask, address, f"${column}:${column}")
        start_row, end_row = extent
        if ask.relative:
            # "本列" aggregates what sits above the cursor.
            end_row = min(end_row, target_row - 1)
        if end_row < start_row:
            return None
        start_row = _skip_header(values, start_row, end_row)
    elif start_row is None:
        start_row = end_row
    elif end_row is None:
        end_row = start_row

    if column == target_col and start_row <= target_row <= end_row:
        if target_row > start_row:
            end_row = target_row - 1
        elif end_row > target_row:
            start_row = target_row + 1
        else:
            return None
    if start_row > end_row:
        return None
    return _make_plan(ask, address, f"${column}${start_row}:${column}${end_row}")


def _plan_row(
    bridge, ask: Ask, address: str, target_col: str, target_row: int
) -> Plan | None:
    row = ask.row if ask.row is not None else target_row
    if not 1 <= row <= _MAX_ROW:
        return None

    first, last = 1, _MAX_COL
    if ask.column or ask.end_column:
        first = col_to_idx(ask.column) if ask.column else 1
        last = col_to_idx(ask.end_column or ask.column)
        if first > last:
            first, last = last, first
    else:
        result = bridge.row_snapshot(row)
        if not isinstance(result, dict) or not result.get("ok"):
            return None
        values = list((result.get("data") or {}).get("values") or [])
        extent = _used_extent(values)
        if extent is None:
            if row == target_row:
                return None
            return _make_plan(ask, address, f"${row}:${row}")
        first, last = extent
        if ask.row_relative:
            last = min(last, col_to_idx(target_col) - 1)
        if last < first:
            return None

    if row == target_row:
        # Same rule as the column axis: never reference the cell we write into.
        idx = col_to_idx(target_col)
        if first <= idx <= last:
            if idx > first:
                last = idx - 1
            elif last > idx:
                first = idx + 1
            else:
                return None
    if first > last:
        return None
    ref = f"${idx_to_col(first)}${row}:${idx_to_col(last)}${row}"
    return _make_plan(ask, address, ref)


def plan(bridge, query: str) -> Plan | None:
    """Resolve the sentence against the live selection + sheet data.

    Returns None when the sentence is not a command, Excel is unreachable, or
    no safe target range exists (the GUI then falls back to the card search).
    """
    ask = parse(query)
    if ask is None:
        return None
    snapshot = bridge.read_selection("cell") or {}
    address = str(snapshot.get("address") or "")
    target_col, target_row = _split_address(address)
    if not target_col:
        return None

    if ask.row is not None or ask.row_relative:
        return _plan_row(bridge, ask, address, target_col, target_row)
    return _plan_column(bridge, ask, address, target_col, target_row)


def execute(bridge, query: str) -> dict | None:
    """Run one plain-language ask.

    None means "this was not a command" — the caller keeps the normal search.
    Otherwise a dict with ok/error plus the plan that was written.
    """
    try:
        resolved = plan(bridge, query)
    except Exception as exc:  # never let a COM hiccup kill the search box
        return {"ok": False, "error": str(exc), "plan": None}
    if resolved is None:
        return None
    result = bridge.set_formula(resolved.address, resolved.formula)
    if not isinstance(result, dict) or not result.get("ok"):
        error = str((result or {}).get("error") or "write failed")
        return {"ok": False, "error": error, "plan": resolved}
    return {"ok": True, "error": "", "plan": resolved}
