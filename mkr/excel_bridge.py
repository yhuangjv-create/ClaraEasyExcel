"""COM bridge — single-threaded on GUI thread, single proxy per session.
Connection strategy (deterministic, no guesswork):
  * We bind to the **visible Excel window** the user is actually working in,
    by enumerating top-level XLMAIN windows and asking MSAA for the native
    object behind its EXCEL7 sheet window (OBJID_NATIVEOM).  Excel started
    from Explorer / the Start menu usually does NOT appear in the COM ROT, so
    GetActiveObject alone cannot find it.
  * If several Excel windows exist we prefer, in order: the foreground one,
    the one we are already pinned to, any window with a real workbook file
    path, and only then a blank “工作簿1”.
  * GetActiveObject is a last-resort fallback and is trusted **only** when its
    `Application.Hwnd` is one of the visible windows.  A stale hidden instance
    (left over from older builds that used Dispatch) would otherwise hijack
    every write: its ActiveCell is A1, which is exactly the “it says it wrote
    to A1 but nothing appeared in my file” bug.
  * We never Dispatch while any Excel window exists.  In fact we never start
    Excel at all: launching the sidecar must not pop up a blank workbook, and a
    fresh blank instance would also steal the write target.  When no Excel is
    running `connect()` simply reports "excel_not_running" and the window keeps
    retrying in the background until the user opens Excel.

_rebind() policy (called before every read/write):
  * Keep the proxy pinned to the same Excel window, so the ActiveCell read and
    the following write always hit the SAME workbook.
  * Re-attach only when that window is gone, or the user switched to another
    Excel instance (foreground is a different Excel window).

CoInitialize / CoUninitialize:
  * Called ONCE at app start (co_init) and ONCE at app shutdown (co_uninit),
    both on the GUI thread.  We never own Excel, so co_uninit never Quits it.
"""
from __future__ import annotations

import ctypes
import os
import re
import shutil
import tempfile
import threading
import time
from typing import Any

from . import vbom

try:
    import pythoncom  # type: ignore[import-not-found]
    import win32com.client  # type: ignore[import-not-found]
    import win32com.client.dynamic  # type: ignore[import-not-found]
except ImportError:
    win32com = None  # type: ignore[assignment]
    pythoncom = None  # type: ignore[assignment]


class _GUID(ctypes.Structure):
    """Win32 GUID layout, used to pass IID_IDispatch to oleacc."""

    _fields_ = [
        ("Data1", ctypes.c_ulong),
        ("Data2", ctypes.c_ushort),
        ("Data3", ctypes.c_ushort),
        ("Data4", ctypes.c_ubyte * 8),
    ]


# Actual Excel 365 COM error codes — mapped by live `Range.Value` tests.
_XL_ERROR_CODES: dict[int, str] = {
    -2146826281: "#DIV/0!",
    -2146826246: "#N/A",
    -2146826259: "#NAME?",
    -2146826288: "#NULL!",
    -2146826252: "#NUM!",
    -2146826265: "#REF!",
    -2146826273: "#VALUE!",
}

# XlDirection: late-bound COM needs the numbers, not the constants.
_XL_UP = -4162
_XL_LEFT = -4159


def _col_letters(col: int) -> str:
    """1-based column number → spreadsheet letters (1 → A, 27 → AA)."""
    letters = ""
    n = col
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _col_number(letters: str) -> int:
    """Spreadsheet letters → 1-based column number (A → 1, AA → 27)."""
    n = 0
    for ch in str(letters).upper():
        if "A" <= ch <= "Z":
            n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _a1(cell) -> str:
    """Convert a COM Range to A1 address without dollar signs.

    We do NOT use Range.Address(False, False) because on current Excel
    (365) dynamic-dispatch proxies expose .Address as a STRING property
    (returns "$A$1" directly), not a callable.  Calling it throws
    TypeError.  Row + Column → A1 letters is deterministic across versions.
    """
    return f"{_col_letters(int(cell.Column))}{int(cell.Row)}"


def _quote_sheet(name: str) -> str:
    """Quote a worksheet name the way Excel formulas need it.

    Plain names (Sheet2, 汇总表) stay bare; names with spaces or leading
    digits become 'My Sheet'.
    """
    if not name:
        return "''"
    safe = all(c.isalnum() or c in "_." or ord(c) > 127 for c in name)
    if safe and not name[0].isdigit():
        return name
    return "'" + name.replace("'", "''") + "'"


class ExcelComBridge:
    """Sync COM wrapper.  Callers always run on the GUI thread."""

    def __init__(self) -> None:
        self._excel: Any = None
        self._hwnd: int | None = None  # main window of the Excel we are bound to
        self._co_inited = False
        # True once we restarted Excel to apply AccessVBOM; restarting twice
        # would loop forever when a policy keeps denying VBProject access.
        self._vbom_restart_attempted = False

    # ---------- apartment ----------
    def co_init(self) -> None:
        if pythoncom is not None and not self._co_inited:
            pythoncom.CoInitialize()
            self._co_inited = True

    def co_uninit(self) -> None:
        if pythoncom is not None and self._co_inited:
            # The user owns every Excel instance we attach to → never Quit().
            self._excel = None
            pythoncom.CoUninitialize()
            self._co_inited = False

    # ---------- attaching to the Excel the user is actually using ----------
    @staticmethod
    def _excel_hwnds() -> list[int]:
        """Top-level windows of class XLMAIN — one per running Excel."""
        try:
            import win32gui
        except Exception:
            return []
        found: list[int] = []

        def _cb(hwnd: int, _param: Any) -> bool:
            try:
                if (
                    win32gui.IsWindowVisible(hwnd)
                    and not win32gui.IsIconic(hwnd)
                    and win32gui.GetClassName(hwnd) == "XLMAIN"
                ):
                    found.append(int(hwnd))
            except Exception:
                pass
            return True

        try:
            win32gui.EnumWindows(_cb, None)
        except Exception:
            return []
        return found

    @staticmethod
    def _foreground_excel(windows: list[int]) -> int | None:
        """The Excel the user is looking at.

        When an Excel window has focus that is of course it.  But our own
        always-on-top sidecar often holds focus while the user reads it — in
        that case fall back to the topmost Excel in Z-order: EnumWindows
        enumerates windows from top to bottom, so `windows[0]` is the one
        drawn in front.  With several Excels open this keeps us bound to the
        front-most file instead of whichever one we happened to attach to
        first.
        """
        if not windows:
            return None
        try:
            import win32gui

            root = win32gui.GetAncestor(win32gui.GetForegroundWindow(), 2)  # GA_ROOT
            if root in windows:
                return int(root)
        except Exception:
            pass
        return int(windows[0])

    @staticmethod
    def _find_child_class(root: int, cls: str, max_depth: int = 5) -> int | None:
        """Depth-first search for a child window of the given class."""
        try:
            import win32gui
        except Exception:
            return None
        pending: list[tuple[int, int]] = []
        try:
            child = win32gui.GetWindow(root, 5)  # GW_CHILD
            while child:
                pending.append((int(child), 1))
                child = win32gui.GetWindow(child, 2)  # GW_HWNDNEXT
        except Exception:
            return None
        while pending:
            hwnd, depth = pending.pop(0)
            try:
                if win32gui.GetClassName(hwnd) == cls:
                    return hwnd
                if depth < max_depth:
                    kid = win32gui.GetWindow(hwnd, 5)
                    while kid:
                        pending.append((int(kid), depth + 1))
                        kid = win32gui.GetWindow(kid, 2)
            except Exception:
                continue
        return None

    def _attach_window(self, hwnd: int) -> Any:
        """Application of a running Excel, obtained from its main window.

        Works even when Excel never registered in the COM ROT (the usual case
        when Excel is started from Explorer / the Start menu): we ask MSAA for
        the native object behind the sheet window (OBJID_NATIVEOM) and turn
        that raw interface pointer into a usable COM proxy.
        """
        try:
            import ctypes
            import uuid

            child = self._find_child_class(hwnd, "EXCEL7")
            if not child:
                return None
            iid = _GUID.from_buffer_copy(uuid.UUID(str(pythoncom.IID_IDispatch)).bytes_le)
            ptr = ctypes.POINTER(ctypes.c_void_p)()
            ctypes.oledll.oleacc.AccessibleObjectFromWindow(
                ctypes.c_void_p(child),
                ctypes.c_ulong(0xFFFFFFF0),  # OBJID_NATIVEOM
                ctypes.byref(iid),
                ctypes.byref(ptr),
            )
            raw = ctypes.cast(ptr, ctypes.c_void_p).value
            if not raw:
                return None
            unk = pythoncom.ObjectFromAddress(raw, pythoncom.IID_IDispatch)
            return win32com.client.dynamic.Dispatch(unk).Application  # wraps an existing object
        except Exception:
            return None

    def _try_attach(self) -> bool:
        """Bind to the Excel the user is looking at.

        The front-most window always wins — even when its workbook is an
        unsaved "工作簿1" — because that is where the user expects the
        formula to land.  For the remaining windows, real files (path set)
        are preferred over blank leftovers from older versions.
        """
        windows = self._excel_hwnds()
        order: list[int] = []
        fg = self._foreground_excel(windows)
        if fg is not None:
            order.append(fg)
        if self._hwnd is not None and self._hwnd in windows:
            order.append(int(self._hwnd))
        order += [h for h in windows if h not in order]

        blanks: list[int] = []
        for hwnd in order:
            app = self._attach_window(hwnd)
            if app is None:
                continue
            try:
                wb = app.ActiveWorkbook
                if wb is None:
                    continue  # nothing to write into
                has_path = bool(str(wb.Path or ""))
            except Exception:
                continue
            if not has_path and hwnd != fg:
                blanks.append(hwnd)
                continue
            self._excel = app
            self._hwnd = hwnd
            self._started_standalone = False
            return True

        # Nothing but unsaved blank workbooks → use the first one.
        for hwnd in blanks:
            app = self._attach_window(hwnd)
            if app is None:
                continue
            try:
                if app.ActiveWorkbook is None:
                    continue
            except Exception:
                continue
            self._excel = app
            self._hwnd = hwnd
            self._started_standalone = False
            return True

        # Fallback: the instance registered itself in the COM ROT.  Only trust
        # it if its main window is one we can actually see — a stale hidden
        # instance (left over from old Dispatch code) otherwise hijacks writes.
        try:
            app = win32com.client.GetActiveObject("Excel.Application")
            hwnd = int(app.Hwnd)
            if hwnd in windows and app.ActiveWorkbook is not None:
                self._excel = app
                self._hwnd = hwnd
                self._started_standalone = False
                return True
        except Exception:
            pass
        return False

    def workbook_name(self) -> str:
        try:
            wb = self._excel.ActiveWorkbook
            return str(wb.Name) if wb is not None else ""
        except Exception:
            return ""

    def workbook_path(self) -> str:
        """Folder of the active workbook — distinguishes same-named files."""
        try:
            wb = self._excel.ActiveWorkbook
            return str(wb.Path) if wb is not None else ""
        except Exception:
            return ""

    def workbook_full_name(self) -> str:
        """Full path of the frontmost active workbook, or '' when unsaved.

        Unsaved books (Book1, …) have no folder and are skipped so the GUI
        does not offer to split/export a file that does not exist on disk.
        """
        try:
            wb = self._excel.ActiveWorkbook
            if wb is None:
                return ""
            if not str(wb.Path or ""):
                return ""
            return str(wb.FullName or "")
        except Exception:
            return ""

    # ---------- public connect ----------
    def connect(self) -> dict:
        self.co_init()
        if win32com is None:
            return {"ok": False, "error": "pywin32 not installed"}

        # 1) Attach to the Excel the user has open.  We must NEVER spawn a
        #    second instance while Excel is running: a fresh blank workbook
        #    has its ActiveCell in A1, which is exactly the “says it wrote to
        #    A1 but nothing appeared in my file” bug.
        for attempt in range(3):
            if self._try_attach():
                return {"ok": True, "data": self.workbook_name()}
            if attempt < 2:
                time.sleep(0.2)  # ride out an Excel that is still starting

        # 2) No Excel window → never launch one ourselves.  Starting the
        #    sidecar used to pop up a blank Excel (visible on a cold start,
        #    because the attach retries finished before the user's Excel
        #    appeared).  The window retries attaching every few seconds instead.
        if not self._excel_hwnds():
            return {"ok": False, "error": "excel_not_running"}

        # 3) Excel is up but unreachable (modal dialog, protected view, …).
        #    Say so instead of silently writing into some other workbook.
        return {"ok": False, "error": "excel_busy"}

    def is_connected(self) -> bool:
        if self._excel is None:
            return False
        try:
            return self._excel.ActiveWorkbook is not None
        except Exception:
            self._excel = None
            self._hwnd = None
            return False

    # ---------- _rebind: called before every COM access ----------
    def refresh_binding(self) -> bool:
        """Re-check which Excel window is in front; cheap when unchanged."""
        return self._rebind()

    def _rebind(self) -> bool:
        """Keep the proxy pinned to the Excel window the user is working in.

        - our window is gone (closed) or the user switched to another Excel
          instance → re-attach;
        - otherwise keep the existing proxy so a read (ActiveCell) and the
          following write always hit the SAME workbook.
        """
        if win32com is None or pythoncom is None:
            return bool(self._excel)
        windows = self._excel_hwnds()
        fg = self._foreground_excel(windows)
        if fg is not None and fg != self._hwnd:
            if not self._try_attach():
                return False
        elif self._hwnd is None or (windows and self._hwnd not in windows):
            if not self._try_attach():
                return False
        if self._excel is None:
            return False
        try:
            return self._excel.ActiveWorkbook is not None
        except Exception:
            self._excel = None
            self._hwnd = None
            return False

    # ---------- protected exec ----------
    def _with_protection(self, fn):
        if not self._rebind():
            return {"ok": False, "error": "Excel not connected. Please open Excel first."}

        old_su = old_ea = old_da = None
        try:
            try:
                old_su = self._excel.ScreenUpdating
                old_ea = self._excel.EnableEvents
                old_da = self._excel.DisplayAlerts
                self._excel.ScreenUpdating = False
                self._excel.EnableEvents = False
                self._excel.DisplayAlerts = False
            except Exception:
                pass
            return fn()
        except Exception as exc:
            return {"ok": False, "error": str(exc)}
        finally:
            for name, val in (
                ("ScreenUpdating", old_su),
                ("EnableEvents", old_ea),
                ("DisplayAlerts", old_da),
            ):
                if val is not None:
                    try:
                        setattr(self._excel, name, val)
                    except Exception:
                        pass

    # ---------- reads ----------
    def get_active_cell_address(self) -> dict:
        """Address of the active cell — unqualified, used as the write target."""
        return self._with_protection(
            lambda: {"ok": True, "data": _a1(self._excel.ActiveCell)}
        )

    def _selection_snapshot(self, mode: str) -> dict | None:
        """{'workbook', 'path', 'sheet', 'address', 'ref'} for the live selection.

        `address` is sheet-less and tidy: a whole-column drag over B:D comes
        back as "B:D" instead of "B1:D1048576", whole rows as "3:9".
        `ref` is what a formula needs to stay unambiguous across worksheets
        ("Sheet2!B:D").  `workbook` / `path` let the wizard add the
        `[Book.xlsx]` prefix when the picked cell lives in a different file
        than the one the formula is written into.
        """
        workbook = ""
        path = ""
        try:
            if mode == "range":
                sel = self._excel.Selection
                if sel is None:
                    return None
                rows = int(sel.Rows.Count)
                cols = int(sel.Columns.Count)
                first_row = int(sel.Row)
                first_col = int(sel.Column)
                try:
                    total_rows = int(sel.Worksheet.Rows.Count)
                    total_cols = int(sel.Worksheet.Columns.Count)
                except Exception:
                    total_rows, total_cols = 1048576, 16384
                last_row = first_row + rows - 1
                last_col = first_col + cols - 1
                if rows == 1 and cols == 1:
                    addr = f"{_col_letters(first_col)}{first_row}"
                elif rows >= total_rows and cols >= total_cols:
                    addr = f"A:{_col_letters(total_cols)}"
                elif rows >= total_rows:
                    addr = f"{_col_letters(first_col)}:{_col_letters(last_col)}"
                elif cols >= total_cols:
                    addr = f"{first_row}:{last_row}"
                else:
                    addr = (
                        f"{_col_letters(first_col)}{first_row}:"
                        f"{_col_letters(last_col)}{last_row}"
                    )
                sheet = str(sel.Worksheet.Name)
                try:
                    wb = sel.Worksheet.Parent
                    workbook = str(wb.Name)
                    path = str(wb.Path)
                except Exception:
                    pass
            else:
                cell = self._excel.ActiveCell
                if cell is None:
                    return None
                addr = _a1(cell)
                sheet = str(self._excel.ActiveSheet.Name)
                try:
                    wb = cell.Worksheet.Parent
                    workbook = str(wb.Name)
                    path = str(wb.Path)
                except Exception:
                    pass
        except Exception:
            return None
        return {
            "workbook": workbook,
            "path": path,
            "sheet": sheet,
            "address": addr,
            "ref": f"{_quote_sheet(sheet)}!{addr}",
        }

    def read_selection(self, mode: str = "cell") -> dict | None:
        """Silent selection snapshot — the wizard's live pick polling uses this.

        Deliberately skips _with_protection(): toggling ScreenUpdating /
        EnableEvents several times a second while the user drags a selection
        makes Excel flicker and stutter.
        """
        if not self._rebind():
            return None
        return self._selection_snapshot(mode)

    def read_selection_address(self, mode: str = "cell") -> str | None:
        """Silent, sheet-qualified reference of the current selection."""
        snap = self.read_selection(mode)
        return snap["ref"] if snap else None

    def _resolve_range(self, address: str):
        """Resolve ANY address form into a COM Range.

        Handles the three shapes callers actually pass us:
            A1                          → active sheet
            Sheet2!A1                   → named sheet (same workbook)
            '[Book.xlsx]Sheet2'!A1      → other workbook (must be open)

        Application.Range understands all of them; ActiveSheet.Range does NOT
        understand workbook-qualified ones (it silently rejects them), which is
        why proactive checks used to fail on cross-file formulas.
        """
        try:
            return self._excel.Range(address)
        except Exception:
            return self._excel.ActiveSheet.Range(address)

    def get_cell_value(self, address: str) -> dict:
        def _work() -> dict:
            val = self._resolve_range(address).Value
            if isinstance(val, int) and val in _XL_ERROR_CODES:
                return {"ok": True, "data": _XL_ERROR_CODES[val], "is_error": True}
            return {"ok": True, "data": val, "is_error": False}

        return self._with_protection(_work)

    def get_cell_error(self, address: str) -> str | None:
        result = self.get_cell_value(address)
        if not result.get("ok"):
            return None
        if result.get("is_error"):
            return str(result["data"])
        return None

    def read_cell_value(self, address: str):
        """Plain value of a single cell — str/int/float/None, or error string.

        Unlike get_cell_value (which returns a dict), this unwraps to the
        raw Python value so callers can do quick equality checks without
        dealing with {"ok", "data", "is_error"} boilerplate.
        Returns None if the cell is empty or unreachable.
        """
        result = self.get_cell_value(address)
        if not result.get("ok"):
            return None
        if result.get("is_error"):
            return None  # errors aren't useful for equality checks
        return result.get("data")

    def read_range_values(self, address: str) -> list | None:
        """Flat list of every cell value in a range (row-major, left-to-right).

        Used by VLOOKUP.suggest() to scan a column for pre-write #N/A checks.
        Returns None on any failure (disconnected, address invalid, ...).
        """

        def _work() -> list | None:
            values = self._resolve_range(address).Value
            # COM returns tuple-of-tuples (or a single scalar for 1x1)
            if values is None:
                return []
            flat: list = []
            if isinstance(values, (tuple, list)):
                for row in values:
                    if isinstance(row, (tuple, list)):
                        for v in row:
                            flat.append(_normalize_value(v))
                    else:
                        flat.append(_normalize_value(row))
            else:
                flat.append(_normalize_value(values))
            return flat

        out = self._with_protection(_work)
        # _with_protection returns fn()'s value on success, or an error dict
        if isinstance(out, dict) and not out.get("ok"):
            return None
        return out

    def column_snapshot(self, column: str, max_rows: int = 20000) -> dict:
        """Data extent + live values of one column on the active sheet.

        The smart engine needs the real extent of "A列" before it can write
        =SUM(...): a guessed A1:A10 would silently miss rows.  End(xlUp) finds
        the last used row in one COM call, then the block is read once.
        `values` is index 0 → row 1, so callers keep real row numbers without a
        second read; `truncated` says the scan window was capped.
        """

        def _work() -> dict:
            ws = self._excel.ActiveSheet
            idx = _col_number(column)
            if not idx:
                return {"ok": False, "error": f"invalid column: {column}"}
            last_row = int(ws.Cells(ws.Rows.Count, idx).End(_XL_UP).Row)
            head = ws.Cells(1, idx).Value
            head_empty = head is None or (isinstance(head, str) and not str(head).strip())
            if last_row <= 1 and head_empty:
                return {
                    "ok": True,
                    "data": {"last_row": 0, "values": [], "truncated": False},
                }
            last_row = max(last_row, 1)
            scan_end = min(last_row, max_rows)
            block = ws.Range(ws.Cells(1, idx), ws.Cells(scan_end, idx)).Value
            values: list = []
            if isinstance(block, (tuple, list)):
                for row in block:
                    if isinstance(row, (tuple, list)):
                        for value in row:
                            values.append(_normalize_value(value))
                    else:
                        values.append(_normalize_value(row))
            else:
                values.append(_normalize_value(block))
            return {
                "ok": True,
                "data": {
                    "last_row": last_row,
                    "values": values,
                    "truncated": last_row > max_rows,
                },
            }

        return self._with_protection(_work)

    def row_snapshot(self, row: int, max_cols: int = 512) -> dict:
        """Data extent + live values of one row on the active sheet.

        Mirror of column_snapshot() for asks like "求第8行最大值": End(xlToLeft)
        finds the last used column, then the strip is read once.  `values` is
        index 0 → column A, so callers keep real column numbers.
        """

        def _work() -> dict:
            ws = self._excel.ActiveSheet
            index = int(row)
            if index < 1 or index > 1048576:
                return {"ok": False, "error": f"invalid row: {row}"}
            last_col = int(ws.Cells(index, ws.Columns.Count).End(_XL_LEFT).Column)
            head = ws.Cells(index, 1).Value
            head_empty = head is None or (isinstance(head, str) and not str(head).strip())
            if last_col <= 1 and head_empty:
                return {
                    "ok": True,
                    "data": {"last_col": 0, "values": [], "truncated": False},
                }
            last_col = max(last_col, 1)
            scan_end = min(last_col, max_cols)
            block = ws.Range(ws.Cells(index, 1), ws.Cells(index, scan_end)).Value
            values: list = []
            if isinstance(block, (tuple, list)):
                strip = block[0] if block else None
                cells = strip if isinstance(strip, (tuple, list)) else block
                for value in cells:
                    values.append(_normalize_value(value))
            else:
                values.append(_normalize_value(block))
            return {
                "ok": True,
                "data": {
                    "last_col": last_col,
                    "values": values,
                    "truncated": last_col > max_cols,
                },
            }

        return self._with_protection(_work)

    # ---------- proactive search across all workbooks ----------
    def list_open_workbooks(self) -> list[dict]:
        """Every Excel workbook currently open: [{name, path, sheets}, ...].

        Used by suggest() to proactively hunt down which file/sheet actually
        holds the data the formula should have looked at.
        """

        def _work() -> list[dict]:
            result: list[dict] = []
            try:
                books = [w for w in self._excel.Workbooks]
            except Exception:
                return result
            for wb in books:
                try:
                    name = str(wb.Name)
                    path = str(wb.Path or "")
                    sheets: list[str] = []
                    try:
                        for ws in wb.Worksheets:
                            sheets.append(str(ws.Name))
                    except Exception:
                        pass
                    result.append({"name": name, "path": path, "sheets": sheets})
                except Exception:
                    continue
            return result

        out = self._with_protection(_work)
        if isinstance(out, dict) and not out.get("ok"):
            return []
        return out if isinstance(out, list) else []

    def find_lookup_candidates(
        self,
        lookup_val,
        exclude_workbook: str = "",
        exclude_sheet: str = "",
        exclude_col: str = "",
        max_scan_cols: int = 52,
        max_rows_per_col: int = 3000,
        max_total_scans: int = 120,
    ) -> list[dict]:
        """Search ALL open workbooks for `lookup_val`.

        Walks every workbook/sheet/column and returns the FIRST column in
        which an exact match for lookup_val appears — one entry per sheet
        (we assume each sheet needs at most one fix candidate).

        Args:
            lookup_val:        plain Python value (str/int/float) to search for.
            exclude_workbook:  skip this wb name (the one the formula targets now).
            exclude_sheet:     skip this sheet name (already checked — no match).
            exclude_col:       skip this column letter (the current lookup column).
            max_scan_cols:     how many columns per sheet to scan (A=1, ...).
            max_rows_per_col:  rows to read per column.
            max_total_scans:   hard cap on total column reads (prevents Excel freeze).

        Returns:
            [{"workbook", "path", "sheet", "col_letter", "col_index"}, ...]
        """
        lv_norm = self._norm_for_search(lookup_val)
        if lv_norm is None:
            return []

        results: list[dict] = []
        scan_count = 0

        def _work_inner():
            nonlocal scan_count
            try:
                books = [w for w in self._excel.Workbooks]
            except Exception:
                return
            for wb in books:
                if exclude_workbook:
                    try:
                        if str(wb.Name) == exclude_workbook:
                            continue
                    except Exception:
                        pass
                try:
                    wb_name = str(wb.Name)
                    wb_path = str(wb.Path or "")
                    for ws in wb.Worksheets:
                        try:
                            sheet_name = str(ws.Name)
                        except Exception:
                            continue
                        if exclude_sheet and sheet_name == exclude_sheet:
                            continue
                        # scan columns A..max
                        for col_idx in range(1, max_scan_cols + 1):
                            if scan_count >= max_total_scans:
                                return
                            col_letter = _col_letters(col_idx)
                            if exclude_col and col_letter.upper() == exclude_col.upper():
                                continue
                            scan_count += 1
                            addr = f"${col_letter}$1:${col_letter}${max_rows_per_col}"
                            try:
                                vals = ws.Range(addr).Value
                            except Exception:
                                continue
                            found = self._any_match_in_com_values(vals, lv_norm)
                            if found:
                                results.append({
                                    "workbook": wb_name,
                                    "path": wb_path,
                                    "sheet": sheet_name,
                                    "col_letter": col_letter,
                                    "col_index": col_idx,
                                })
                                # move to next sheet once we found one column
                                break
                        # end columns loop
                    # end worksheets loop
                except Exception:
                    continue

        out = self._with_protection(_work_inner)
        # _work_inner mutates `results` through closure — return value irrelevant;
        # only bail out if protection wrapped an error.
        if isinstance(out, dict) and not out.get("ok"):
            return []
        return results

    @staticmethod
    def _norm_for_search(v) -> str | None:
        if v is None:
            return None
        if isinstance(v, str):
            s = v.strip()
            return s.lower() if s else None
        return str(v).lower()

    def _any_match_in_com_values(self, com_values, lv_norm: str) -> bool:
        """Walk COM Range.Value output, return True if any cell matches."""
        if com_values is None:
            return False
        if not isinstance(com_values, (tuple, list)):
            # single scalar
            return self._cell_matches(com_values, lv_norm)
        for row in com_values:
            if isinstance(row, (tuple, list)):
                for v in row:
                    if self._cell_matches(v, lv_norm):
                        return True
            else:
                if self._cell_matches(row, lv_norm):
                    return True
        return False

    def _cell_matches(self, v, lv_norm: str) -> bool:
        nv = _normalize_value(v)
        if nv is None:
            return False
        # skip COM error codes
        if isinstance(nv, str) and nv.startswith("#"):
            return False
        if isinstance(nv, str):
            return nv.strip().lower() == lv_norm
        return str(nv).lower() == lv_norm

    # ---------- writes ----------
    def _resolve_workbook(self, name: str, path: str = ""):
        """The open Workbook called `name` (optionally in `path`), or None.

        Used so a formula goes into the file whose output cell was picked —
        not into whichever workbook happens to be active after the user
        switched between Excels.
        """
        try:
            active = self._excel.ActiveWorkbook
        except Exception:
            active = None
        if not name:
            return active
        try:
            books = [w for w in self._excel.Workbooks]
        except Exception:
            return None
        for wb in books:
            try:
                if str(wb.Name) == name and (
                    not path
                    or str(wb.Path or "").lower() == path.lower()
                ):
                    return wb
            except Exception:
                continue
        for wb in books:
            try:
                if str(wb.Name) == name:
                    return wb
            except Exception:
                continue
        return None

    def set_formula(
        self,
        address: str,
        formula: str,
        sheet: str = "",
        workbook: str = "",
        path: str = "",
    ) -> dict:
        if not formula.startswith("="):
            formula = "=" + formula

        def _work() -> dict:
            if workbook:
                wb = self._resolve_workbook(workbook, path)
                if wb is None:
                    return {
                        "ok": False,
                        "error": f"workbook not open: {workbook}",
                    }
            else:
                wb = self._excel.ActiveWorkbook
            if sheet:
                ws = wb.Worksheets(sheet)
            else:
                ws = wb.ActiveSheet
            cell = ws.Range(address)
            format_fixed = _write_formula_to_cell(cell, formula)
            return {"ok": True, "data": address, "format_fixed": format_fixed}

        return self._with_protection(_work)

    def set_value(self, address: str, value: Any) -> dict:
        def _work() -> dict:
            ws = self._excel.ActiveSheet
            ws.Range(address).Value = value
            return {"ok": True, "data": address}

        return self._with_protection(_work)

    # ---------- VBA project ----------
    def _vbom_ok(self) -> bool | None:
        """Can this Excel's VBProject be touched right now?  None = no workbook."""
        app = self._excel
        if app is None:
            return None
        workbook = None
        try:
            workbook = app.ActiveWorkbook
        except Exception:
            return None
        if workbook is None:
            try:
                workbook = app.Workbooks(1)
            except Exception:
                return None
        try:
            _ = workbook.VBProject.Name
        except Exception:
            return False
        return True

    def prepare_vba_access(self) -> dict:
        """Make VBA module insertion work on a machine that never ticked the box.

        Writing a module through COM needs "Trust access to the VBA project
        object model".  A new user has it off, so we turn it on ourselves
        (per-user registry, no admin rights) and, when the Excel we are bound
        to started before that, restart that one instance so it picks the value
        up — Excel reads it at start-up only and even writes its cached copy
        back on Quit.

        Returns ``{"ok", "changed", "restarted", "error"}``.  Never raises: a
        failure here only means the UI offers the manual Trust Center route.
        """
        if self._vbom_ok() is True:
            return {"ok": True, "changed": False, "restarted": False, "error": ""}
        if self._excel is None:
            state = vbom.enable_access_vbom()
            return {
                "ok": bool(state.get("ok")),
                "changed": bool(state.get("changed")),
                "restarted": False,
                "error": "" if state.get("ok") else str(state.get("error") or ""),
            }
        restarted = self._restart_excel_for_vbom()
        if restarted.get("ok"):
            data = restarted.get("data") or {}
            return {
                "ok": True,
                "changed": bool(data.get("changed")),
                "restarted": True,
                "error": "",
            }
        return {
            "ok": False,
            "changed": False,
            "restarted": False,
            "error": str(restarted.get("error") or "restart_failed"),
        }

    def _restart_excel_for_vbom(self) -> dict:
        """Close and reopen the bound Excel so it reads the new trust value.

        Every open workbook is saved before the restart and reopened after it,
        so the user ends up on the same file.  An untitled workbook with
        unsaved edits cannot be replayed that way, and quitting would throw
        that work away — there we stop and leave the manual route to the UI.
        """
        if win32com is None or pythoncom is None:
            return {"ok": False, "error": "pywin32_missing"}
        app = self._excel
        if app is None:
            return {"ok": False, "error": "restart_failed"}
        if self._vbom_restart_attempted:
            return {"ok": False, "error": "restart_failed"}
        self._vbom_restart_attempted = True

        try:
            books = [book for book in app.Workbooks]
        except Exception as exc:
            return {"ok": False, "error": "restart_failed", "detail": str(exc)}
        if not books:
            return {"ok": False, "error": "restart_failed"}

        try:
            target = os.path.normcase(str(app.ActiveWorkbook.FullName or ""))
        except Exception:
            target = ""

        paths: list[str] = []
        for book in books:
            try:
                full = str(book.FullName or "")
                read_only = bool(book.ReadOnly)
            except Exception:
                return {"ok": False, "error": "restart_failed"}
            if not full or not os.path.isfile(full):
                return {"ok": False, "error": "unsaved_workbook"}
            paths.append(full)
            if read_only:
                continue  # nothing can be changed in it, so nothing to save
            try:
                if not bool(book.Saved):
                    book.Save()
            except Exception as exc:
                return {"ok": False, "error": "save_failed", "detail": str(exc)}

        hwnd = self._hwnd
        started = bool(getattr(self, "_started_standalone", False))
        self._excel = None
        self._hwnd = None
        try:
            app.Quit()
        except Exception as exc:
            return {"ok": False, "error": "restart_failed", "detail": str(exc)}
        del books
        del app

        # Wait for the window to go away: reopening while the old process still
        # holds the files would fail or come up read-only.
        for _ in range(60):
            if hwnd is None or hwnd not in self._excel_hwnds():
                break
            time.sleep(0.2)

        # Only now may we touch the value — an Excel that is still alive writes
        # its own (old) copy back to the registry when it quits.
        state = vbom.enable_access_vbom()
        if not state.get("ok"):
            return {"ok": False, "error": str(state.get("error") or "registry_denied")}

        try:
            fresh = win32com.client.DispatchEx("Excel.Application")
            fresh.Visible = True
            fresh.DisplayAlerts = False
        except Exception as exc:
            return {"ok": False, "error": "restart_failed", "detail": str(exc)}
        for path in paths:
            try:
                fresh.Workbooks.Open(path)
            except Exception:
                continue
        if target:
            try:
                for book in fresh.Workbooks:
                    if os.path.normcase(str(book.FullName or "")) == target:
                        book.Activate()
                        break
            except Exception:
                pass
        self._excel = fresh
        self._started_standalone = started
        try:
            self._hwnd = int(fresh.Hwnd)
        except Exception:
            self._hwnd = None
        return {
            "ok": True,
            "data": {"reopened": len(paths), "changed": bool(state.get("changed"))},
        }

    def vba_status(self) -> dict:
        """Check the live workbook before offering VBA insertion.

        Returns `vbom_disabled` when the Trust Center setting is off and could
        not be turned on automatically, `vbom_pending_restart` when it is on
        but the running Excel still needs the restart that "Run now" performs,
        and `macro_workbook_required` when the file cannot store a module.
        """

        def _work() -> dict:
            wb = self._excel.ActiveWorkbook
            if wb is None:
                return {"ok": False, "error": "no_workbook"}
            try:
                _ = wb.VBProject.Name
            except Exception as exc:
                state = vbom.enable_access_vbom()
                try:
                    _ = wb.VBProject.Name
                except Exception:
                    # The value only applies on the next Excel start; the run
                    # itself does that restart, so this is not a dead end.
                    return {
                        "ok": False,
                        "error": "vbom_pending_restart" if state.get("ok") else "vbom_disabled",
                        "detail": str(exc),
                    }
            try:
                file_format = int(wb.FileFormat)
            except Exception:
                file_format = 0
            try:
                path = str(wb.Path or "")
            except Exception:
                path = ""
            return {
                "ok": True,
                "data": {
                    "workbook": str(wb.Name),
                    "path": path,
                    "file_format": file_format,
                    "saved": bool(path),
                    "macro_enabled": file_format in _VBA_MACRO_FORMATS,
                },
            }

        return self._with_protection(_work)

    def open_vba_trust_center(self) -> dict:
        """Open Excel's Trust Center so the user can enable VBOM access.

        The checkbox is a machine-level setting the user must tick, so this
        helper only brings up the dialog; it never edits the registry or
        lowers macro security.  It runs on a short-lived worker thread because
        a modal Office dialog can block the COM caller indefinitely.
        """
        if not self.is_connected():
            return {"ok": False, "error": "excel_not_connected"}
        if win32com is None or pythoncom is None:
            return {"ok": False, "error": "pywin32_missing"}

        outcome: dict = {}

        def _click(app: Any, ids: tuple[int, ...]) -> bool:
            """Execute a legacy menu item by its stable control id.

            Mso ids such as ``FileOptions`` are rejected by Excel 16 builds, but
            the hidden "Built-in Menus" bar still exposes Tools (30007),
            Macro (30017), Security… (3627) and Options… (522).
            """
            try:
                controls = app.CommandBars("Built-in Menus").Controls
            except Exception:
                return False
            for depth, target in enumerate(ids):
                found = None
                for control in controls:
                    if control.Id == target:
                        found = control
                        break
                if found is None:
                    return False
                if depth == len(ids) - 1:
                    try:
                        found.Execute()
                    except Exception:
                        return False
                    return True
                controls = found.Controls
            return False

        def _open_chain(app: Any) -> str | None:
            # Direct: Tools → Macro → Security… opens the Trust Center.
            if _click(app, (30007, 30017, 3627)):
                return "tools_macro_security"
            # Fallback: Tools → Options… (Trust Center tab lives there).
            if _click(app, (30007, 522)):
                return "tools_options"
            for mso in ("TrustCenterSettings", "TrustCenter", "FileOptions"):
                try:
                    app.CommandBars.ExecuteMso(mso)
                except Exception:
                    continue
                return mso
            return None

        def _worker() -> None:
            try:
                pythoncom.CoInitialize()
            except Exception as exc:
                outcome.update(ok=False, error="cannot_open", detail=str(exc))
                return
            try:
                # Excel rejects COM calls while a cell is being edited or a
                # dialog is open (RPC_E_CALL_REJECTED), so retry briefly.
                for _ in range(6):
                    try:
                        app = win32com.client.GetActiveObject("Excel.Application")
                        opened = _open_chain(app)
                    except Exception:
                        opened = None
                    if opened:
                        outcome.update(ok=True, data=opened)
                        return
                    time.sleep(0.4)
                outcome.update(ok=False, error="cannot_open")
            finally:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

        worker = threading.Thread(target=_worker, daemon=True)
        worker.start()
        worker.join(6.0)
        if not outcome:
            # The dialog is open and waiting for the user; don't block the
            # sidecar until it closes.
            return {"ok": True, "data": "dialog_open"}
        return outcome

    def prompt_save_as_macro(self) -> dict:
        """Open Excel's Save As dialog pre-filled with a .xlsm file name.

        A workbook saved as .xlsx cannot store a VBA module, so the UI offers
        a guided hop to "Save as .xlsm".  The dialog is modal and blocks the
        COM caller until the user closes it, hence the worker thread.  Nothing
        is written until the user confirms in Excel's own dialog.
        """
        if not self.is_connected():
            return {"ok": False, "error": "excel_not_connected"}
        if win32com is None or pythoncom is None:
            return {"ok": False, "error": "pywin32_missing"}

        expected = self._hwnd
        outcome: dict = {}

        def _worker() -> None:
            try:
                pythoncom.CoInitialize()
            except Exception as exc:
                outcome.update(ok=False, error="cannot_open", detail=str(exc))
                return
            try:
                # Excel rejects COM while a cell is edited or a dialog is open
                # (RPC_E_CALL_REJECTED), so retry briefly before giving up.
                for _ in range(6):
                    try:
                        app = win32com.client.GetActiveObject("Excel.Application")
                        # Make sure we drive the same instance the sidecar is
                        # bound to, not another Excel window on the desktop.
                        if expected is not None and int(app.Hwnd) != int(expected):
                            time.sleep(0.4)
                            continue
                        workbook = app.ActiveWorkbook
                        if workbook is None:
                            outcome.update(ok=False, error="no_workbook")
                            return
                        name = str(workbook.Name or "Workbook")
                        folder = str(workbook.Path or "")
                        target = os.path.splitext(name)[0] + ".xlsm"
                        if folder:
                            target = os.path.join(folder, target)
                        # xlDialogSaveAs (5), pre-filled with the .xlsm name
                        # and the macro-enabled file type (52).  Show()
                        # returns after the user saves or cancels and never
                        # edits the file itself.
                        app.Dialogs(5).Show(target, 52)
                        outcome.update(ok=True, data={"target": target})
                        return
                    except Exception:
                        time.sleep(0.4)
                outcome.update(ok=False, error="cannot_open")
            finally:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

        worker = threading.Thread(target=_worker, daemon=True)
        worker.start()
        worker.join(6.0)
        if not outcome:
            return {"ok": True, "data": "dialog_open"}
        return outcome

    def insert_vba_module(self, module_name: str, code: str) -> dict:
        """Create or replace one Clara_ module, exporting the old text first."""
        if not _VBA_MODULE_NAME.fullmatch(str(module_name or "")):
            return {"ok": False, "error": "invalid_module_name"}
        if not str(code or "").strip():
            return {"ok": False, "error": "empty_code"}

        def _work() -> dict:
            wb = self._excel.ActiveWorkbook
            if wb is None:
                return {"ok": False, "error": "no_workbook"}
            try:
                file_format = int(wb.FileFormat)
            except Exception:
                file_format = 0
            if file_format not in _VBA_MACRO_FORMATS:
                return {"ok": False, "error": "macro_workbook_required"}
            try:
                action, backup = _vba_insert_raw(wb, module_name, code)
            except Exception as exc:
                return {"ok": False, "error": "insert_failed", "detail": str(exc)}
            return {
                "ok": True,
                "data": {
                    "module": module_name,
                    "action": action,
                    "backup": backup,
                },
            }

        return self._with_protection(_work)

    def run_vba_macro(self, module_name: str) -> dict:
        """Run a macro only after the UI has asked the user for confirmation."""
        if not _VBA_MODULE_NAME.fullmatch(str(module_name or "")):
            return {"ok": False, "error": "invalid_module_name"}

        def _work() -> dict:
            self._excel.Run(_macro_run_name(module_name))
            return {"ok": True, "data": module_name}

        return self._with_protection(_work)

    def run_vba_module_live(self, module_name: str, code: str) -> dict:
        """Insert and run the macro directly in the user's live workbook.

        The saved file is copied first as an undo point, the workbook is saved
        so the undo copy matches it exactly, and only then is the macro run.
        ``undo_vba_run`` restores that copy and reopens the workbook.

        The macro always runs in the very file the user is looking at: a .xlsx
        is never turned into a separate .xlsm copy.  Our module is removed right
        after the run and the results are saved back into the same file.
        """
        if win32com is None or pythoncom is None:
            return {"ok": False, "error": "pywin32 not installed"}
        if not _VBA_MODULE_NAME.fullmatch(str(module_name or "")):
            return {"ok": False, "error": "invalid_module_name"}
        if not str(code or "").strip():
            return {"ok": False, "error": "empty_code"}
        if not self.is_connected():
            return {"ok": False, "error": "excel_not_connected"}

        # A new user has "Trust access to the VBA project object model" off;
        # turn it on (and restart this Excel once) so "Run now" just works.
        access = self.prepare_vba_access()

        def _work() -> dict:
            workbook = self._excel.ActiveWorkbook
            if workbook is None:
                return {"ok": False, "error": "no_workbook"}
            full_name = str(workbook.FullName or "")
            if not full_name or not os.path.isfile(full_name):
                return {"ok": False, "error": "save_workbook_first"}
            timings: dict[str, float] = {}
            mark = time.time()
            if not workbook.Saved:
                try:
                    workbook.Save()
                except Exception as exc:
                    return {"ok": False, "error": "save_failed", "detail": str(exc)}
            timings["save"] = round(time.time() - mark, 2)
            mark = time.time()

            try:
                file_format = int(workbook.FileFormat)
            except Exception:
                file_format = 0
            macro_enabled = file_format in _VBA_MACRO_FORMATS
            try:
                _ = workbook.VBProject.Name
            except Exception as exc:
                return {"ok": False, "error": "vbom_disabled", "detail": str(exc)}

            backup = _live_backup_path(full_name)
            try:
                shutil.copy2(full_name, backup)
            except OSError as exc:
                return {"ok": False, "error": "backup_failed", "detail": str(exc)}
            timings["backup"] = round(time.time() - mark, 2)
            mark = time.time()

            try:
                _vba_insert_raw(workbook, module_name, code)
                timings["insert"] = round(time.time() - mark, 2)
                started = time.time()
                self._excel.Run(_macro_run_name(module_name))
                elapsed = round(time.time() - started, 2)
                timings["macro"] = elapsed
            except Exception as exc:
                if not macro_enabled:
                    _vba_remove_raw(workbook, module_name)
                return {
                    "ok": False,
                    "error": "run_failed",
                    "detail": str(exc),
                    "data": {"backup": backup, "original": full_name},
                }
            saved = True
            if not macro_enabled:
                # A .xlsx cannot keep a module: drop ours so the results can be
                # written back to the very file the user is working in.
                _vba_remove_raw(workbook, module_name)
                try:
                    workbook.Save()
                except Exception:
                    saved = False
            return {
                "ok": True,
                "data": {
                    "module": module_name,
                    "elapsed": elapsed,
                    "backup": backup,
                    "original": full_name,
                    "workbook": str(workbook.Name),
                    "macro_enabled": macro_enabled,
                    "saved": saved,
                    "timings": timings,
                },
            }

        result = self._with_protection(_work)
        if not result.get("ok") and result.get("error") == "vbom_disabled":
            # The automatic route failed (policy-locked key, or an untitled
            # workbook we may not close) — the UI then offers the manual steps.
            if access.get("error"):
                return {"ok": False, "error": "vbom_restart_needed"}
        elif result.get("ok"):
            data = result.get("data") or {}
            if access.get("changed") or access.get("restarted"):
                data["vbom_prepared"] = True
                data["vbom_restarted"] = bool(access.get("restarted"))
        return result

    def run_vba_module_standalone(self, module_name: str, code: str) -> dict:
        """Run a macro that builds its own output file — no user workbook needed.

        Folder-level templates (merge every Excel file in a folder, …) write a
        new file next to the sources, so they must not depend on whatever the
        user happens to have open.  The module runs in a scratch workbook: an
        open workbook is left untouched (nothing is saved, no module stays
        behind), and when Excel is not running at all it is started for this
        one job — only after the user clicked Run now.
        """
        if win32com is None or pythoncom is None:
            return {"ok": False, "error": "pywin32 not installed"}
        if not _VBA_MODULE_NAME.fullmatch(str(module_name or "")):
            return {"ok": False, "error": "invalid_module_name"}
        if not str(code or "").strip():
            return {"ok": False, "error": "empty_code"}

        self.co_init()
        # No module can be inserted without VBOM access; set it before Excel is
        # started so a fresh instance already reads it at start-up.
        vbom.enable_access_vbom()
        try:
            app, started_excel = self._excel_for_standalone(trusted=True)
        except Exception as exc:
            return {"ok": False, "error": "run_failed", "detail": str(exc)}
        if app is None:
            return {"ok": False, "error": "excel_busy"}
        old_security = None
        scratch = None
        started = time.time()
        try:
            try:
                old_security = int(app.AutomationSecurity)
                # Never let Workbook_Open macros from the folder's files run.
                app.AutomationSecurity = 1  # msoAutomationSecurityForceDisable
            except Exception:
                old_security = None
            scratch = app.Workbooks.Add()
            _vba_insert_raw(scratch, module_name, code)
            app.Run(_macro_run_name(module_name))
            elapsed = round(time.time() - started, 2)
            return {
                "ok": True,
                "data": {
                    "module": module_name,
                    "elapsed": elapsed,
                    "started_excel": started_excel,
                },
            }
        except Exception as exc:
            return {"ok": False, "error": "run_failed", "detail": str(exc)}
        finally:
            if scratch is not None:
                try:
                    scratch.Close(SaveChanges=False)
                except Exception:
                    pass
            if old_security is not None:
                try:
                    app.AutomationSecurity = old_security
                except Exception:
                    pass

    def quit_standalone_excel(self) -> None:
        """Close the Excel started for this run when there is nothing to preview.

        Only an instance launched by the bridge is quit; an Excel the user had
        already opened is never touched.  Called after a successful standalone
        run of templates such as batch conversion, whose results are files the
        user opens later.
        """
        if not getattr(self, "_started_standalone", False):
            return
        app = self._excel
        self._excel = None
        self._hwnd = None
        self._started_standalone = False
        if app is None:
            return
        try:
            if app.Workbooks.Count == 0:
                app.Quit()
        except Exception:
            pass

    def _excel_for_standalone(self, trusted: bool = False) -> tuple[Any, bool]:
        """Excel instance for a folder-level run: reuse the open one, else start.

        Returns ``(None, False)`` when a window exists but cannot be reached
        (modal dialog, protected view) — starting a second instance there
        would silently work against a different desktop state.

        With ``trusted`` the instance must also accept a VBA module.  An Excel
        that was started before AccessVBOM was turned on does not, and a fresh
        instance reads the new value at start-up, so one is started instead of
        restarting the user's window for a job that does not need it.
        """
        if self._excel is not None:
            try:
                _ = self._excel.Workbooks.Count
            except Exception:
                self._excel = None
                self._hwnd = None
            else:
                if not trusted or self._vbom_ok() is not False:
                    self._started_standalone = False
                    return self._excel, False
        windows = self._excel_hwnds()
        if windows:
            if not self._try_attach():
                return None, False
            if not trusted or self._vbom_ok() is not False:
                return self._excel, False
            # The open Excel refuses VBProject; the brand-new instance below
            # reads the new value at start-up, so one is started for this job.
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = True
        app.DisplayAlerts = False
        self._excel = app
        self._started_standalone = True
        try:
            self._hwnd = int(app.Hwnd)
        except Exception:
            self._hwnd = None
        return app, True

    def present_active_workbook(self) -> dict:
        """Bring the workbook that just ran to the front (the result preview).

        Used after a .xlsx run hops to a new .xlsm copy: the copy only exists
        to show the result, so raising its window is the preview the user asked
        for.  The already-bound Excel instance is used directly — re-attaching
        would fail while the window is hidden or in the background.
        """
        app = getattr(self, "_excel", None)
        if app is None:
            return {"ok": False, "error": "excel_not_connected"}
        if pythoncom is not None:
            pythoncom.CoInitialize()
        try:
            workbook = app.ActiveWorkbook
            if workbook is None:
                return {"ok": False, "error": "no_workbook"}
            # Remember the user's window: raising the result must not resize Excel.
            state = width = height = top = left = None
            try:
                state = int(app.WindowState)
                width = int(app.Width)
                height = int(app.Height)
                top = int(app.Top)
                left = int(app.Left)
            except Exception:
                state = None
            try:
                app.Visible = True
            except Exception:
                pass
            if state == -4140:  # xlMinimized: un-minimise, Excel keeps its own size
                try:
                    app.WindowState = -4143
                except Exception:
                    pass
            try:
                workbook.Activate()
            except Exception:
                pass
            try:
                app.ActiveWindow.Activate()
            except Exception:
                pass
            if state is not None:
                try:
                    if state == -4132:  # xlMaximized
                        app.WindowState = -4132
                    elif state == -4140:
                        pass
                    elif width and height:
                        app.Width = width
                        app.Height = height
                        if top is not None and left is not None:
                            app.Top = top
                            app.Left = left
                except Exception:
                    pass
            return {"ok": True, "data": {"workbook": str(workbook.Name)}}
        except Exception as exc:
            return {"ok": False, "error": "preview_failed", "detail": str(exc)}

    def focus_workbook(self, path: str) -> dict:
        """Activate the given workbook (opening it if needed) for a live run.

        A workbook picked by the user must run even when several files are open,
        so later steps act on this one instead of whatever happens to be active.
        """
        if win32com is None or pythoncom is None:
            return {"ok": False, "error": "pywin32 not installed"}
        if not path or not os.path.isfile(path):
            return {"ok": False, "error": "file_not_found"}

        def _work() -> dict:
            app = self._excel
            if app is None:
                return {"ok": False, "error": "excel_not_connected"}
            target = os.path.normcase(os.path.abspath(path))
            workbook = None
            try:
                for book in app.Workbooks:
                    full = str(book.FullName or "")
                    if full and os.path.normcase(os.path.abspath(full)) == target:
                        workbook = book
                        break
            except Exception:
                workbook = None
            if workbook is None:
                try:
                    workbook = app.Workbooks.Open(os.path.abspath(path))
                except Exception as exc:
                    return {"ok": False, "error": "open_failed", "detail": str(exc)}
            try:
                workbook.Activate()
            except Exception:
                pass
            return {
                "ok": True,
                "data": {
                    "name": str(workbook.Name),
                    "path": str(workbook.FullName or path),
                },
            }

        return self._with_protection(_work)

    def undo_vba_run(self, backup_path: str, original_path: str) -> dict:
        """Restore the pre-run file copy, then reopen the workbook.

        Works without Excel too: if the app was closed, the file is simply
        restored on disk and the UI tells the user to reopen it.
        """
        if win32com is None or pythoncom is None:
            return {"ok": False, "error": "pywin32 not installed"}
        if not backup_path or not os.path.isfile(backup_path):
            return {"ok": False, "error": "backup_missing"}
        if not original_path:
            return {"ok": False, "error": "backup_missing"}

        def _restore() -> None:
            shutil.copy2(backup_path, original_path)
            try:
                os.remove(backup_path)
            except OSError:
                pass

        if not self.is_connected():
            try:
                _restore()
            except OSError as exc:
                return {"ok": False, "error": "undo_failed", "detail": str(exc)}
            return {
                "ok": True,
                "data": {"workbook": os.path.basename(original_path), "reopened": False},
            }

        def _work() -> dict:
            try:
                for workbook in self._excel.Workbooks:
                    if os.path.normcase(str(workbook.FullName or "")) == os.path.normcase(
                        original_path
                    ):
                        workbook.Close(SaveChanges=False)
                        break
                _restore()
                self._excel.Workbooks.Open(original_path)
            except OSError as exc:
                return {"ok": False, "error": "undo_failed", "detail": str(exc)}
            except Exception as exc:
                return {"ok": False, "error": "reopen_failed", "detail": str(exc)}
            return {
                "ok": True,
                "data": {"workbook": os.path.basename(original_path), "reopened": True},
            }

        return self._with_protection(_work)


# ---------- module-level helpers ----------
# xlExcel12 (.xlsb), xlOpenXMLWorkbookMacroEnabled (.xlsm), xlExcel8 (.xls)
_VBA_MACRO_FORMATS = (50, 52, 56)
_VBA_MODULE_NAME = re.compile(r"^Clara_[A-Za-z0-9_]{1,40}$")


def _live_backup_path(full_name: str) -> str:
    """Timestamped undo copy of a workbook, kept outside the workbook folder."""
    folder = os.path.join(tempfile.gettempdir(), "ClaraEasyExcel", "undo")
    os.makedirs(folder, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(full_name))
    stamp = time.strftime("%Y%m%d_%H%M%S") + f"_{int(time.time() * 1000) % 1000:03d}"
    return os.path.join(folder, f"{stamp}_{stem}{ext or '.xlsm'}")


def _vba_export_component(component, module_name: str) -> str:
    """Export a module to a timestamped .bas backup before replacing it."""
    folder = os.path.join(tempfile.gettempdir(), "ClaraEasyExcel", "vba_backup")
    os.makedirs(folder, exist_ok=True)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    path = os.path.join(folder, f"{stamp}_{module_name}.bas")
    component.Export(path)
    return path


def _macro_run_name(module_name: str) -> str:
    """Return the module-qualified name used to invoke a Clara_ macro.

    Excel sometimes reports a freshly inserted standard-module procedure as
    "macro not available" when it is called by its bare name through
    Application.Run; ``Module.Procedure`` resolves reliably.
    """
    return f"{module_name}.{module_name}"


def _vba_insert_raw(workbook, module_name: str, code: str) -> tuple[str, str | None]:
    """Insert or replace a standard module.  Returns (action, backup path)."""
    project = workbook.VBProject
    existing = None
    for component in project.VBComponents:
        if str(component.Name) == module_name:
            existing = component
            break

    if existing is not None:
        module = existing.CodeModule
        line_count = int(module.CountOfLines)
        if line_count > 0:
            current = str(module.Lines(1, line_count)).replace("\r\n", "\n").replace("\r", "\n")
            wanted = str(code).replace("\r\n", "\n").replace("\r", "\n")
            # Same code already in place: rewriting it costs a third of the run time.
            if current.strip() == wanted.strip():
                return "unchanged", None
        backup = _vba_export_component(existing, module_name)
        if line_count > 0:
            module.DeleteLines(1, line_count)
        module.AddFromString(code)
        return "replaced", backup

    component = project.VBComponents.Add(1)  # vbext_ct_StdModule
    component.Name = module_name
    component.CodeModule.AddFromString(code)
    return "created", None


def _vba_remove_raw(workbook, module_name: str) -> None:
    """Drop the module we inserted.

    A .xlsx cannot keep a VBA module, so it has to go before the results are
    saved back into the user's own file.  Failures are ignored: the macro has
    already run by the time this is called.
    """
    try:
        components = workbook.VBProject.VBComponents
    except Exception:
        return
    try:
        component = components.Item(module_name)
    except Exception:
        return
    try:
        components.Remove(component)
    except Exception:
        pass


def _set_general_number_format(cell) -> None:
    """Apply General in the Excel UI language (Chinese rejects "General").

    XlApplicationInternational.xlGeneralFormatName is 26. Dynamic COM exposes
    International as a zero-based tuple, whereas early binding exposes a call.
    """
    try:
        international = cell.Application.International
        if isinstance(international, (tuple, list)):
            general_name = international[25]
        else:
            general_name = international(26)
        cell.NumberFormatLocal = general_name
    except Exception:
        cell.NumberFormat = "General"


def _write_formula_to_cell(cell, formula: str) -> bool:
    """Write a calculable formula, repairing Excel's Text format first.

    Assigning Range.Formula while NumberFormat is "@" stores the '=...' text
    verbatim and HasFormula stays False. General must be applied BEFORE the
    formula assignment. Formula2 preserves dynamic-array behavior on current
    Excel; older versions fall back to Formula. The final HasFormula check
    prevents a protected or otherwise unwritable target from being reported as
    a successful write.
    """
    original_format = str(cell.NumberFormat or "")
    format_fixed = original_format.strip() == "@"
    if format_fixed:
        _set_general_number_format(cell)
    try:
        if hasattr(cell, "Formula2"):
            cell.Formula2 = formula
        else:
            cell.Formula = formula
        cell.Calculate()
        if not bool(cell.HasFormula):
            raise RuntimeError(
                "Target cell did not accept a calculable formula; "
                "choose a writable General-format cell."
            )
    except Exception:
        if format_fixed:
            try:
                cell.NumberFormat = original_format
            except Exception:
                pass
        raise
    return format_fixed


def _normalize_value(v):
    """Turn a COM cell value into a plain Python primitive."""
    if v is None:
        return None
    # COM error codes come through as ints
    if isinstance(v, int) and v in _XL_ERROR_CODES:
        return _XL_ERROR_CODES[v]
    return v
