"""Reviewed simple-level VBA templates (v1.15.0).

Ordering follows the beginner-task frequency seen in community discussions:
merge sheets → split by column → rename sheets → delete blank rows →
find & replace → export PDF.  Each template is a closed, readable procedure:
no MsgBox, no external programs, no file deletion, and state is always
restored before an error is re-raised.
"""
from __future__ import annotations

import re
from pathlib import Path

from mkr.vba.base import VbaArg, VbaTemplate, register
from mkr.vba.render import module_code, vba_literal

_BAD_SHEET_CHARS = set('\\/?*[]:')
_RANGE_PATTERN = (
    r"(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"
    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
    r"|\$?\d+:\$?\d+)"
)


def _bad_sheet_name(name: str) -> bool:
    return (
        not name
        or len(name) > 28
        or bool(_BAD_SHEET_CHARS.intersection(name))
        or name.strip() != name
    )


def _column_error(value: str) -> str | None:
    if not re.fullmatch(r"[A-Za-z]{1,3}", value.strip()):
        return "列请填字母，如 A / AB / Provide a column letter such as A or AB"
    return None


def _column_number(letters: str) -> int:
    value = 0
    for char in letters.upper():
        value = value * 26 + (ord(char) - 64)
    return value


def _column_numbers(text: str) -> list[int] | None:
    """'B,D' or 'B:D' → [2, 4] / [2, 3, 4]; None when the text is invalid."""
    parts = [part for part in re.split(r"[,，;；\s]+", text.strip()) if part]
    if not parts:
        return None
    numbers: list[int] = []
    for part in parts:
        match = re.fullmatch(r"([A-Za-z]{1,3})(?:[-:]([A-Za-z]{1,3}))?", part)
        if match is None:
            return None
        start = _column_number(match.group(1))
        end = _column_number(match.group(2)) if match.group(2) else start
        if start > end:
            return None
        numbers.extend(range(start, end + 1))
    return numbers


def _header_rows(value) -> int:
    """Header row count as an int in 0..10; anything odd falls back to 1."""
    try:
        number = int(str(value).strip() or "1")
    except ValueError:
        return 1
    return number if 0 <= number <= 10 else 1


def _skip_names(value) -> list[str]:
    """'汇总, 说明' → ['汇总', '说明']; blanks are dropped."""
    parts = re.split(r"[,，;；、\s]+", str(value or "").strip())
    return [part for part in parts if part]


def _yes(values: dict[str, str], key: str, default: str = "yes") -> bool:
    return str(values.get(key, default)).strip().lower() == "yes"


@register("MergeSheets")
class MergeSheets(VbaTemplate):
    name = "MergeSheets"
    level = "simple"
    popularity = 10
    zh_title = "合并所有Sheet工作表"
    en_title = "Merge every worksheet into one summary sheet"
    zh_desc = (
        "把当前工作簿里所有可见工作表的数据汇总到一张新表；"
        "可选择是否保留首行表头，以及只合并名字以指定前缀开头的工作表。"
    )
    en_desc = (
        "Copies data from every visible worksheet into one summary sheet. "
        "You can keep the first header row and optionally limit sheets by a name prefix."
    )
    zh_tips = [
        "汇总表保留原表的值和单元格格式，同时不改变来源工作表。",
        "目标表已存在时会先清空内容再写入。",
    ]
    en_tips = [
        "The summary keeps source values and cell formats; source sheets stay untouched.",
        "If the summary sheet exists, its contents are cleared first.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "target",
                "汇总表名称",
                "Summary sheet name",
                default="汇总",
                required=True,
            ),
            VbaArg(
                "keep_header",
                "表头处理",
                "Header handling",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "保留每张表的首行表头", "Keep the first header row"),
                    ("no", "全部当作数据", "Treat every row as data"),
                ],
            ),
            VbaArg(
                "prefix",
                "只合并指定前缀的工作表",
                "Only merge sheets starting with",
                zh_hint="留空表示合并全部工作表",
                en_hint="Leave blank to merge every worksheet",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        target = str(values.get("target", "")).strip()
        if _bad_sheet_name(target):
            return ["汇总表名称不能为空、不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                    "Use a non-empty name without \\ / ? * [ ] : and no more than 28 characters"]
        return []

    def build(self, **kwargs) -> str:
        target = str(kwargs.get("target", "")).strip() or "汇总"
        keep = _yes(kwargs, "keep_header")
        prefix = str(kwargs.get("prefix", "")).strip()
        body = rf'''Public Sub Clara_MergeSheets()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim dst As Worksheet
    Dim src As Range
    Dim dataRows As Long
    Dim dstRow As Long
    Dim headerFlag As Long
    Dim keepHeader As Boolean
    Dim targetName As String
    Dim prefixText As String
    Dim isFirst As Boolean
    Dim c As Long

    keepHeader = {keep}
    If keepHeader Then headerFlag = 1 Else headerFlag = 0
    targetName = {vba_literal(target)}
    prefixText = {vba_literal(prefix)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.CutCopyMode = False

    Set wb = ThisWorkbook
    Set dst = Nothing
    On Error Resume Next
    Set dst = wb.Worksheets(targetName)
    On Error GoTo Failed
    If dst Is Nothing Then
        Set dst = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        dst.Name = targetName
    End If
    dst.Cells.UnMerge
    dst.Cells.Clear
    dstRow = 1
    isFirst = True

    For Each ws In wb.Worksheets
        If ws.Name <> targetName Then
            If ws.Visible = xlSheetVisible Then
                If Len(prefixText) = 0 Or Left$(ws.Name, Len(prefixText)) = prefixText Then
                    Set src = ws.UsedRange
                    dataRows = src.Rows.Count
                    If isFirst Then
                        For c = 1 To src.Columns.Count
                            dst.Columns(c).ColumnWidth = ws.Columns(src.Column + c - 1).ColumnWidth
                        Next c
                    End If
                    If keepHeader Then
                        If isFirst Then
                            src.Rows(1).Copy Destination:=dst.Cells(dstRow, 1)
                            dst.Rows(dstRow).RowHeight = src.Rows(1).RowHeight
                            dstRow = dstRow + 1
                        End If
                        dataRows = dataRows - headerFlag
                    End If
                    If dataRows > 0 Then
                        src.Offset(headerFlag, 0).Resize(dataRows, src.Columns.Count).Copy
                        dst.Cells(dstRow, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
                        dst.Cells(dstRow, 1).PasteSpecial Paste:=xlPasteFormats
                        For c = 1 To dataRows
                            dst.Rows(dstRow + c - 1).RowHeight = _
                                ws.Rows(src.Row + headerFlag + c - 1).RowHeight
                        Next c
                        dstRow = dstRow + dataRows
                    End If
                    isFirst = False
                End If
            End If
        End If
    Next ws

    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    Dim message As String
    message = Err.Description
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 513, "Clara_MergeSheets", message
End Sub'''
        return module_code(
            subtitle_zh=f"把所有工作表汇总到「{target}」",
            subtitle_en=f"Merge all worksheets into {target}",
            procedure="Clara_MergeSheets",
            body=body,
        )


@register("SplitByColumn")
class SplitByColumn(VbaTemplate):
    name = "SplitByColumn"
    level = "simple"
    popularity = 20
    zh_title = "拆分Sheet工作表(按列内容)——变成：多Sheet工作表"
    en_title = "Split one sheet into worksheets by a column"
    zh_desc = (
        "读取指定工作表的数据，按某一列的不同取值分到多个新工作表。"
        "工作表名会自动清理 Excel 不允许的字符，并避免重名。"
    )
    en_desc = (
        "Reads one sheet and copies each group of rows into its own new worksheet. "
        "Sheet names are cleaned of illegal characters and de-duplicated."
    )
    zh_tips = [
        "数据量大时会创建较多工作表，请先确认拆分列的取值数量。",
        "重复执行会追加新工作表；需要重跑时请先删除旧的分表。",
        "结果表会保留原表的字体、边框、数字与文本格式。",
    ]
    en_tips = [
        "Many distinct values create many sheets — check the split column first.",
        "Re-running adds new sheets; delete old output sheets before a clean rerun.",
        "Output sheets keep the source fonts, borders, number formats, and text formats.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "源工作表名称",
                "Source worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "column",
                "拆分依据列",
                "Split by column",
                default="A",
                required=True,
                zh_hint="填列字母，如 A、B、AB",
                en_hint="Use a column letter such as A, B, or AB",
            ),
            VbaArg(
                "keep_header",
                "表头处理",
                "Header handling",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "每个新表都复制首行表头", "Copy the first header row into each sheet"),
                    ("no", "不复制表头", "Do not copy a header row"),
                ],
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        column = str(values.get("column", "")).strip()
        column_error = _column_error(column)
        if column_error:
            errors.append(column_error)
        sheet = str(values.get("sheet", "")).strip()
        if sheet and not re.fullmatch(r"[^\\/?*\[\]:]{1,31}", sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        column = str(kwargs.get("column", "")).strip().upper() or "A"
        keep = _yes(kwargs, "keep_header")
        body = rf'''Public Sub Clara_SplitByColumn()
    Dim wb As Workbook
    Dim src As Worksheet
    Dim dst As Worksheet
    Dim data As Variant
    Dim dict As Object
    Dim key As Variant
    Dim keyText As String
    Dim keyCol As Long
    Dim firstRow As Long
    Dim i As Long
    Dim c As Long
    Dim rowList As Collection
    Dim rowIndex As Variant
    Dim keepSet As Object
    Dim keepHeader As Boolean
    Dim sourceName As String
    Dim colLetter As String
    Dim baseName As String

    sourceName = {vba_literal(sheet)}
    colLetter = {vba_literal(column)}
    keepHeader = {keep}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set src = wb.ActiveSheet
    Else
        Set src = wb.Worksheets(sourceName)
    End If
    If src.UsedRange.Cells.Count < 2 Then
        Err.Raise vbObjectError + 520, "Clara_SplitByColumn", "No data on " & src.Name
    End If
    data = src.UsedRange.Value2
    If Not IsArray(data) Then
        Err.Raise vbObjectError + 521, "Clara_SplitByColumn", "No data rows on " & src.Name
    End If
    keyCol = src.Range(colLetter & "1").Column - src.UsedRange.Column + 1
    If keyCol < 1 Or keyCol > UBound(data, 2) Then
        Err.Raise vbObjectError + 522, "Clara_SplitByColumn", "Column " & colLetter & " is outside the used range"
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    firstRow = 2
    If Not keepHeader Then firstRow = 1
    If UBound(data, 1) < firstRow Then
        Err.Raise vbObjectError + 523, "Clara_SplitByColumn", "No data rows after the header"
    End If
    For i = firstRow To UBound(data, 1)
        keyText = Trim$(CStr(data(i, keyCol)))
        If Len(keyText) = 0 Then keyText = "(空白)"
        If Not dict.Exists(keyText) Then
            Set rowList = New Collection
            dict.Add keyText, rowList
        End If
        dict(keyText).Add i
    Next i

    For Each key In dict.Keys
        baseName = Clara_SafeSheetName(CStr(key))
        Set dst = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        Clara_UniqueSheetName dst, baseName
        ' Copy the whole used range, then drop other groups' rows bottom-up:
        ' values, number formats, fonts, borders and text formats stay identical.
        src.UsedRange.Copy
        dst.Cells(1, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
        dst.Cells(1, 1).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        For c = 1 To UBound(data, 2)
            dst.Columns(c).ColumnWidth = src.Columns(src.UsedRange.Column + c - 1).ColumnWidth
        Next c
        For i = 1 To UBound(data, 1)
            dst.Rows(i).RowHeight = src.Rows(src.UsedRange.Row + i - 1).RowHeight
        Next i
        Set rowList = dict(key)
        Set keepSet = CreateObject("Scripting.Dictionary")
        For Each rowIndex In rowList
            keepSet(CLng(rowIndex)) = True
        Next rowIndex
        For i = UBound(data, 1) To firstRow Step -1
            If Not keepSet.Exists(i) Then dst.Rows(i).Delete
        Next i
    Next key

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    Dim message As String
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 524, "Clara_SplitByColumn", message
End Sub

Private Function Clara_UniqueSheetName(ByVal dst As Worksheet, ByVal baseName As String) As String
    Dim dup As Long
    Dim candidate As String
    dup = 1
    candidate = baseName
    Do
        On Error Resume Next
        dst.Name = candidate
        If Err.Number = 0 Then
            On Error GoTo 0
            Clara_UniqueSheetName = candidate
            Exit Function
        End If
        Err.Clear
        On Error GoTo 0
        dup = dup + 1
        If dup > 999 Then
            Err.Raise vbObjectError + 525, "Clara_SplitByColumn", "Could not name a sheet for " & baseName
        End If
        candidate = Left$(baseName, 31 - Len("_" & CStr(dup))) & "_" & CStr(dup)
    Loop
End Function

Private Function Clara_SafeSheetName(ByVal value As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", "?", "*", "[", "]", ":")
    For i = LBound(bad) To UBound(bad)
        value = Replace(value, CStr(bad(i)), "_")
    Next i
    value = Replace(Replace(Replace(value, vbCr, " "), vbLf, " "), vbTab, " ")
    value = Trim$(value)
    Do While Len(value) > 0 And Left$(value, 1) = "'"
        value = Trim$(Mid$(value, 2))
    Loop
    Do While Len(value) > 0 And Right$(value, 1) = "'"
        value = Trim$(Left$(value, Len(value) - 1))
    Loop
    If Len(value) = 0 Then value = "Sheet"
    If Len(value) > 28 Then value = Left$(value, 28)
    Clara_SafeSheetName = value
End Function'''
        return module_code(
            subtitle_zh=f"按 {column} 列拆分工作表",
            subtitle_en=f"Split a worksheet by column {column}",
            procedure="Clara_SplitByColumn",
            body=body,
        )


@register("RenameSheets")
class RenameSheets(VbaTemplate):
    name = "RenameSheets"
    level = "simple"
    popularity = 30
    zh_title = "批量重命名Sheet工作表"
    en_title = "Rename worksheets in bulk"
    zh_desc = "按「前缀 + 分隔符 + 序号」的规则，依次重命名当前工作簿里的可见工作表。"
    en_desc = (
        "Renames every visible worksheet using prefix + separator + sequence number, "
        "and skips names that are already taken."
    )
    zh_tips = [
        "只处理可见工作表，隐藏表保持原名。",
        "已存在同名工作表时会自动跳到下一个可用序号。",
    ]
    en_tips = [
        "Only visible worksheets are renamed.",
        "Existing names are skipped by advancing to the next free number.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg("prefix", "名称前缀", "Name prefix", default="报表", required=True),
            VbaArg("separator", "前缀与序号之间的分隔符", "Separator", default="_"),
            VbaArg("start", "起始序号", "Start number", default="1", required=True),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        prefix = str(values.get("prefix", "")).strip()
        if not prefix:
            errors.append("请填写名称前缀 / Provide a name prefix")
        elif len(prefix) > 20:
            errors.append("前缀不超过 20 个字符 / Keep the prefix within 20 characters")
        start = str(values.get("start", "")).strip()
        if not re.fullmatch(r"\d{1,4}", start) or int(start) < 1:
            errors.append("起始序号必须是 1–9999 的整数 / Start number must be an integer from 1 to 9999")
        separator = str(values.get("separator", ""))
        sample = f"{prefix}{separator}1"
        if _BAD_SHEET_CHARS.intersection(sample) or sample.strip() != sample or len(sample) > 31:
            errors.append(
                "生成的工作表名不合法（不能含 \\ / ? * [ ] :，不能首尾空格，且不超过 31 字符）/ "
                "The generated sheet name is invalid"
            )
        return errors

    def build(self, **kwargs) -> str:
        prefix = str(kwargs.get("prefix", "")).strip() or "报表"
        separator = str(kwargs.get("separator", ""))
        start = int(str(kwargs.get("start", "1")).strip() or "1")
        body = rf'''Public Sub Clara_RenameSheets()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim number As Long
    Dim newName As String
    Dim prefixText As String
    Dim separatorText As String

    prefixText = {vba_literal(prefix)}
    separatorText = {vba_literal(separator)}
    number = {start}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wb = ThisWorkbook
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            newName = prefixText & separatorText & CStr(number)
            Do While Clara_SheetExists(wb, newName) And newName <> ws.Name
                number = number + 1
                newName = prefixText & separatorText & CStr(number)
            Loop
            If newName <> ws.Name Then ws.Name = newName
            number = number + 1
        End If
    Next ws

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub

Failed:
    Dim message As String
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Err.Raise vbObjectError + 530, "Clara_RenameSheets", message
End Sub

Private Function Clara_SheetExists(ByVal wb As Workbook, ByVal name As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(name)
    On Error GoTo 0
    Clara_SheetExists = Not ws Is Nothing
End Function'''
        return module_code(
            subtitle_zh=f"按「{prefix}{separator}序号」重命名可见工作表",
            subtitle_en=f"Rename visible sheets as {prefix}{separator}number",
            procedure="Clara_RenameSheets",
            body=body,
        )


@register("DeleteBlankRows")
class DeleteBlankRows(VbaTemplate):
    name = "DeleteBlankRows"
    level = "simple"
    popularity = 40
    zh_title = "删除空白行"
    en_title = "Delete blank rows"
    zh_desc = (
        "删除指定工作表中的空白行。留空关键列时只要整行都为空就删除；"
        "填写关键列时只判断该列是否为空。"
    )
    en_desc = (
        "Deletes blank rows. With no key column, a row must be blank across its whole used range; "
        "with a key column, only that column is checked."
    )
    zh_tips = [
        "只处理数据区域，不影响区域外的内容。",
        "删除后无法用宏撤销，执行前请保存工作簿。",
    ]
    en_tips = [
        "Only the used range is inspected.",
        "Row deletion cannot be undone by the macro — save first.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "key_column",
                "判空关键列",
                "Key column",
                zh_hint="留空表示整行都为空才删除；填写如 A",
                en_hint="Leave blank to require the whole row to be blank; otherwise e.g. A",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        column = str(values.get("key_column", "")).strip()
        if column:
            error = _column_error(column)
            if error:
                errors.append(error)
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        key_column = str(kwargs.get("key_column", "")).strip().upper()
        body = rf'''Public Sub Clara_DeleteBlankRows()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim keyCol As Long
    Dim r As Long
    Dim c As Long
    Dim blankRow As Boolean
    Dim delRange As Range
    Dim sheetName As String
    Dim keyLetter As String

    sheetName = {vba_literal(sheet)}
    keyLetter = {vba_literal(key_column)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wb = ThisWorkbook
    If Len(sheetName) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sheetName)
    End If
    If ws.UsedRange.Cells.Count < 1 Then GoTo Done
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If Len(keyLetter) > 0 Then
        keyCol = ws.Range(keyLetter & "1").Column
    Else
        keyCol = 0
    End If

    For r = lastRow To 1 Step -1
        blankRow = True
        If keyCol > 0 Then
            If IsError(ws.Cells(r, keyCol).Value) Then
                blankRow = False
            ElseIf Len(Trim$(CStr(ws.Cells(r, keyCol).Value))) > 0 Then
                blankRow = False
            End If
        Else
            For c = 1 To lastCol
                If IsError(ws.Cells(r, c).Value) Then
                    blankRow = False
                    Exit For
                ElseIf Len(Trim$(CStr(ws.Cells(r, c).Value))) > 0 Then
                    blankRow = False
                    Exit For
                End If
            Next c
        End If
        If blankRow Then
            If delRange Is Nothing Then
                Set delRange = ws.Rows(r)
            Else
                Set delRange = Union(delRange, ws.Rows(r))
            End If
        End If
    Next r
    If Not delRange Is Nothing Then delRange.EntireRow.Delete

Done:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub

Failed:
    Dim message As String
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Err.Raise vbObjectError + 540, "Clara_DeleteBlankRows", message
End Sub'''
        return module_code(
            subtitle_zh="删除空白行",
            subtitle_en="Delete blank rows",
            procedure="Clara_DeleteBlankRows",
            body=body,
        )


@register("ReplaceInRange")
class ReplaceInRange(VbaTemplate):
    name = "ReplaceInRange"
    level = "simple"
    popularity = 50
    zh_title = "在指定区域批量查找替换"
    en_title = "Find and replace inside a range"
    zh_desc = (
        "只在一个工作表或一个区域内做查找替换，不会改动其他工作表。"
        "可控制是否区分大小写、是否要求整格相同。"
    )
    en_desc = (
        "Replaces text only inside the chosen sheet or range. "
        "Case sensitivity and whole-cell matching are optional."
    )
    zh_tips = [
        "查找内容不为空；替换内容可以为空，表示删除找到的文字。",
        "Excel 的替换会把 * 和 ? 当作通配符，需要字面匹配时请避开这两个字符。",
    ]
    en_tips = [
        "The find text must not be empty; the replacement may be empty to delete matches.",
        "Excel treats * and ? as wildcards — avoid them when a literal match is needed.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "range",
                "限定区域",
                "Range",
                zh_hint="如 A1:D200、J:J；留空表示整张已用区域",
                en_hint="e.g. A1:D200 or J:J; leave blank for the whole used range",
            ),
            VbaArg("find", "查找内容", "Find", required=True),
            VbaArg("replace", "替换为", "Replace with"),
            VbaArg(
                "match_case",
                "区分大小写",
                "Match case",
                kind="choice",
                default="no",
                choices=[("yes", "区分大小写", "Case sensitive"), ("no", "不区分", "Ignore case")],
            ),
            VbaArg(
                "whole_cell",
                "匹配方式",
                "Matching",
                kind="choice",
                default="no",
                choices=[
                    ("no", "包含即可替换", "Replace partial matches"),
                    ("yes", "整格完全相同才替换", "Replace whole-cell matches only"),
                ],
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        find = str(values.get("find", ""))
        if not find:
            errors.append("查找内容不能为空 / Find text must not be empty")
        address = str(values.get("range", "")).strip()
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append(
                "区域请写成 A1、A1:D200 或 J:J / Use A1, A1:D200 or J:J"
            )
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        find = str(kwargs.get("find", ""))
        replace = str(kwargs.get("replace", ""))
        match_case = _yes(kwargs, "match_case", "no")
        whole_cell = _yes(kwargs, "whole_cell", "no")
        body = rf'''Public Sub Clara_ReplaceInRange()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim target As Range
    Dim sheetName As String
    Dim address As String
    Dim findText As String
    Dim replaceText As String
    Dim matchCase As Boolean
    Dim wholeCell As Boolean

    sheetName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    findText = {vba_literal(find)}
    replaceText = {vba_literal(replace)}
    matchCase = {match_case}
    wholeCell = {whole_cell}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wb = ThisWorkbook
    If Len(sheetName) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sheetName)
    End If
    If Len(findText) = 0 Then
        Err.Raise vbObjectError + 550, "Clara_ReplaceInRange", "Find text must not be empty"
    End If
    If Len(address) = 0 Then
        Set target = ws.UsedRange
    Else
        Set target = ws.Range(address)
    End If

    If wholeCell Then
        target.Replace What:=findText, Replacement:=replaceText, LookAt:=xlWhole, _
            MatchCase:=matchCase, SearchOrder:=xlByRows
    Else
        target.Replace What:=findText, Replacement:=replaceText, LookAt:=xlPart, _
            MatchCase:=matchCase, SearchOrder:=xlByRows
    End If

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub

Failed:
    Dim message As String
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Err.Raise vbObjectError + 551, "Clara_ReplaceInRange", message
End Sub'''
        return module_code(
            subtitle_zh=f"在 {address or '已用区域'} 中替换文本",
            subtitle_en=f"Replace text in {address or 'the used range'}",
            procedure="Clara_ReplaceInRange",
            body=body,
        )


@register("ExportPdf")
class ExportPdf(VbaTemplate):
    name = "ExportPdf"
    level = "simple"
    popularity = 60
    zh_title = "导出PDF"
    en_title = "Export the workbook as PDF"
    needs_workbook = False  # can export a chosen file without an open workbook
    zh_desc = (
        "按工作表逐个导出 PDF，或整本导出为一个 PDF。"
        "可指定源 Excel 文件；不填则使用当前打开的工作簿。隐藏工作表不会导出。"
    )
    en_desc = (
        "Exports one PDF per visible worksheet, or the whole workbook as a single PDF. "
        "A source file can be given; otherwise the open workbook is used. Hidden sheets are skipped."
    )
    zh_tips = [
        "无需打开工作簿：填写源 Excel 文件后点「直接运行」即可导出；留空会使用当前工作簿。",
        "默认输出到源文件同目录的 PDF 文件夹。",
        "PDF 的外观取决于页面设置和打印区域。",
    ]
    en_tips = [
        "No workbook needed: type the source Excel file and press Run now; blank uses the open workbook.",
        "Files go to a PDF folder beside the source workbook.",
        "Page setup and print areas decide what each PDF page looks like.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "source",
                "源 Excel 文件",
                "Source Excel file",
                zh_hint="打开了 Excel 时自动填入最前端的工作簿；留空且没打开工作簿时会弹出选择文件",
                en_hint="Auto-fills the frontmost open workbook; blank with no Excel open asks you to pick one",
                role="source_file",
            ),
            VbaArg(
                "separate",
                "导出方式",
                "Export mode",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "每张工作表一个 PDF", "One PDF per worksheet"),
                    ("no", "整个工作簿一个 PDF", "One PDF for the whole workbook"),
                ],
            ),
            VbaArg(
                "folder",
                "输出文件夹",
                "Output folder",
                zh_hint="留空表示工作簿目录下的 PDF 文件夹",
                en_hint="Leave blank for a PDF folder beside the workbook",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        source = str(values.get("source", "")).strip()
        if source:
            if not Path(source).is_file():
                errors.append("找不到这个 Excel 文件 / This Excel file does not exist")
            elif Path(source).suffix.lower() not in (".xlsx", ".xlsm", ".xlsb", ".xls"):
                errors.append("源文件必须是 .xlsx / .xlsm / .xlsb / .xls / "
                              "The source must be an .xlsx, .xlsm, .xlsb or .xls file")
        folder = str(values.get("folder", "")).strip()
        if folder and any(ch in folder for ch in '<>"|?*'):
            errors.append("输出路径含非法字符 / The output path contains invalid characters")
        return errors

    def build(self, **kwargs) -> str:
        separate = _yes(kwargs, "separate")
        source = str(kwargs.get("source", "")).strip()
        folder = str(kwargs.get("folder", "")).strip()
        body = rf'''Public Sub Clara_ExportPdf()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim outDir As String
    Dim baseName As String
    Dim onePerSheet As Boolean
    Dim dotAt As Long
    Dim sourcePath As String
    Dim openedHere As Boolean

    onePerSheet = {separate}
    sourcePath = {vba_literal(source)}
    outDir = {vba_literal(folder)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' Works without any open workbook: an explicit file wins, otherwise the
    ' current workbook, otherwise any real open workbook, otherwise ask.
    If Len(sourcePath) = 0 Then
        Set wb = Clara_PdfOpenBook()
        If wb Is Nothing Then
            sourcePath = Clara_PdfPickFile()
            If Len(sourcePath) = 0 Then
                Err.Raise vbObjectError + 560, "Clara_ExportPdf", "Please choose an Excel file"
            End If
            On Error Resume Next
            Set wb = Workbooks.Open(FileName:=sourcePath, ReadOnly:=True, UpdateLinks:=0)
            On Error GoTo Failed
            openedHere = True
        End If
    Else
        Set wb = Clara_PdfFindOpen(sourcePath)
        openedHere = wb Is Nothing
        If openedHere Then
            On Error Resume Next
            Set wb = Workbooks.Open(FileName:=sourcePath, ReadOnly:=True, UpdateLinks:=0)
            On Error GoTo Failed
        End If
    End If
    If wb Is Nothing Then
        Err.Raise vbObjectError + 562, "Clara_ExportPdf", "Cannot open " & sourcePath
    End If
    If Len(wb.Path) = 0 Then
        Err.Raise vbObjectError + 560, "Clara_ExportPdf", "Save the workbook before exporting"
    End If
    If Len(outDir) = 0 Then outDir = wb.Path & "\PDF"
    If Right$(outDir, 1) = "\" Then outDir = Left$(outDir, Len(outDir) - 1)
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    baseName = wb.Name
    dotAt = InStrRev(baseName, ".")
    If dotAt > 0 Then baseName = Left$(baseName, dotAt - 1)
    baseName = Clara_SafeFileName(baseName)

    If onePerSheet Then
        For Each ws In wb.Worksheets
            If ws.Visible = xlSheetVisible Then
                ws.ExportAsFixedFormat Type:=xlTypePDF, _
                    Filename:=outDir & "\" & baseName & "_" & Clara_SafeFileName(ws.Name) & ".pdf", _
                    Quality:=xlQualityStandard
            End If
        Next ws
    Else
        wb.ExportAsFixedFormat Type:=xlTypePDF, _
            Filename:=outDir & "\" & baseName & ".pdf", _
            Quality:=xlQualityStandard
    End If

    If openedHere Then wb.Close SaveChanges:=False
    Set wb = Nothing
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub

Failed:
    Dim message As String
    message = Err.Description
    On Error Resume Next
    If openedHere And Not wb Is Nothing Then wb.Close SaveChanges:=False
    Set wb = Nothing
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Err.Raise vbObjectError + 561, "Clara_ExportPdf", message
End Sub

Private Function Clara_PdfFindOpen(ByVal fullName As String) As Workbook
    Dim openWb As Workbook
    On Error Resume Next
    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, fullName, vbTextCompare) = 0 Then
            Set Clara_PdfFindOpen = openWb
            Exit For
        End If
    Next openWb
    On Error GoTo 0
End Function

Private Function Clara_PdfOpenBook() As Workbook
    ' ThisWorkbook is the workbook the macro lives in; when the macro is
    ' inserted into a real workbook it is the natural export target.
    Dim candidate As Workbook
    If Len(ThisWorkbook.Path) > 0 Then
        Set Clara_PdfOpenBook = ThisWorkbook
        Exit Function
    End If
    On Error Resume Next
    If Len(Application.ActiveWorkbook.Path) > 0 Then
        Set Clara_PdfOpenBook = Application.ActiveWorkbook
        Exit Function
    End If
    For Each candidate In Application.Workbooks
        If Len(candidate.Path) > 0 Then
            Set Clara_PdfOpenBook = candidate
            Exit For
        End If
    Next candidate
    On Error GoTo 0
End Function

Private Function Clara_PdfPickFile() As String
    Dim picked As Variant
    picked = Application.GetOpenFilename( _
        FileFilter:="Excel 文件 (*.xlsx;*.xlsm;*.xlsb;*.xls),*.xlsx;*.xlsm;*.xlsb;*.xls", _
        Title:="选择要导出 PDF 的 Excel 文件")
    If VarType(picked) = vbBoolean Then
        Clara_PdfPickFile = ""
    Else
        Clara_PdfPickFile = CStr(picked)
    End If
End Function

Private Function Clara_SafeFileName(ByVal value As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        value = Replace(value, CStr(bad(i)), "_")
    Next i
    value = Trim$(value)
    If Len(value) = 0 Then value = "Sheet"
    Clara_SafeFileName = value
End Function'''
        return module_code(
            subtitle_zh="把工作簿导出为 PDF",
            subtitle_en="Export the workbook to PDF",
            procedure="Clara_ExportPdf",
            body=body,
        )


@register("MergeFolderWorkbooks")
class MergeFolderWorkbooks(VbaTemplate):
    name = "MergeFolderWorkbooks"
    level = "intermediate"
    popularity = 510
    needs_workbook = False  # writes its own file into the folder
    zh_title = "合并文件夹里所有 Excel 文件的数据"
    en_title = "Merge every Excel file in a folder"
    zh_desc = (
        "逐个读取指定文件夹里的 Excel 文件（.xlsx / .xlsm / .xlsb / .xls），把同一张工作表"
        "的数据汇总，并在该文件夹里直接生成合并文件；工作表默认取每个文件当前打开的那张，"
        "也可指定名称或序号。第一个文件的样式完整保留，其他文件保留各自原有的字体、"
        "数字格式和边框，只有行高列宽沿用第一个文件；可加一列记录数据来自哪个文件。"
    )
    en_desc = (
        "Reads every Excel file in a folder (.xlsx / .xlsm / .xlsb / .xls), merges one worksheet, "
        "and saves the result into that folder. By default it uses each file's current sheet; "
        "a name or number can be given. The first file keeps all of its styling; other files keep "
        "their own fonts, number formats and borders, while row heights and column widths "
        "follow the first file."
    )
    zh_tips = [
        "「工作表名称或序号」留空即可：默认合并每个文件当前打开的那张工作表（通常是保存时所在的那张）。",
        "需要指定工作表时再填写名称或序号；填 1 表示第一张表。",
        "所有文件的工作表结构应一致；表头取自文件夹里的第一个文件。",
        "第一个文件的数据和样式原样保留；其余文件保留自己的字体、数字格式、边框和填充。",
        "只有单元格大小（行高、列宽）统一沿用第一个文件。",
        "已经在 Excel 里打开的文件也能合并：直接读取它当前的内容（含未保存的修改）后不会被关闭。",
        "合并结果会直接保存到该文件夹（文件名带时间戳），不占用你当前打开的工作簿。",
    ]
    en_tips = [
        "Leave \"Worksheet name or number\" blank to merge each file's current sheet "
        "(the one it opens on).",
        "Type a sheet name or number only when you need a specific sheet; 1 means the first sheet.",
        "All files should share the same layout; the header comes from the first file.",
        "The first file keeps its own data and styling; other files keep their fonts, "
        "number formats, borders and fills.",
        "Only the cell size (row heights and column widths) follows the first file.",
        "Files already open in Excel are merged from their current content and stay open.",
        "The merged workbook is saved into the folder with a timestamp in its name.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "folder",
                "Excel 文件所在文件夹",
                "Folder with Excel files",
                required=True,
                zh_hint="例如 D:\\报表\\2026-11",
                en_hint="e.g. D:\\reports\\2026-11",
            ),
            VbaArg(
                "sheet",
                "工作表名称或序号",
                "Worksheet name or number",
                default="",
                zh_hint="留空表示每个文件当前打开的那张工作表；需要指定时再填名称或序号，填 1 表示第一张表",
                en_hint="Leave blank for each file's current sheet; or type a name / number, "
                        "where 1 is the first sheet",
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="填 0 表示没有表头，所有行都是数据",
                en_hint="Use 0 when there is no header and every row is data",
            ),
            VbaArg(
                "add_source",
                "添加来源文件列",
                "Add source-file column",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "在末尾加一列文件名", "Append the file name"),
                    ("no", "不添加", "Do not add"),
                ],
            ),
            VbaArg(
                "source_header",
                "来源列的标题",
                "Source column header",
                default="来源文件",
            ),
            VbaArg(
                "target",
                "汇总表名称",
                "Summary sheet name",
                default="合并结果",
                required=True,
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        folder = str(values.get("folder", "")).strip()
        if not folder:
            errors.append("请填写存放 Excel 文件的文件夹路径 / Provide the folder that holds the Excel files")
        elif not Path(folder).is_dir():
            errors.append("找不到这个文件夹 / This folder does not exist")
        target = str(values.get("target", "")).strip()
        if _bad_sheet_name(target):
            errors.append("汇总表名称不能为空、不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                          "Use a valid sheet name")
        header = str(values.get("header_rows", "1")).strip()
        if not re.fullmatch(r"\d{1,2}", header) or int(header) > 10:
            errors.append("表头行数必须是 0–10 的整数 / Header rows must be 0 to 10")
        return errors

    def build(self, **kwargs) -> str:
        folder = str(kwargs.get("folder", "")).strip()
        sheet = str(kwargs.get("sheet", "")).strip()
        target = str(kwargs.get("target", "")).strip() or "合并结果"
        source_header = str(kwargs.get("source_header", "")).strip() or "来源文件"
        add_source = _yes(kwargs, "add_source")
        try:
            header_rows = int(str(kwargs.get("header_rows", "1")).strip() or "1")
        except ValueError:
            header_rows = 1
        body = rf'''Public Sub Clara_MergeFolderWorkbooks()
    Dim outWb As Workbook
    Dim srcWb As Workbook
    Dim firstWb As Workbook
    Dim firstSheet As Worksheet
    Dim ws As Worksheet
    Dim dst As Worksheet
    Dim rngSrc As Range
    Dim rngDst As Range
    Dim folderPath As String
    Dim sheetKey As String
    Dim targetName As String
    Dim sourceHeader As String
    Dim fileName As String
    Dim firstName As String
    Dim outPath As String
    Dim headerRows As Long
    Dim addSource As Boolean
    Dim dstRow As Long
    Dim firstLastRow As Long
    Dim firstLastCol As Long
    Dim firstDataRows As Long
    Dim lastCol As Long
    Dim c As Long
    Dim openedHere As Boolean
    Dim firstOpen As Boolean
    Dim message As String

    folderPath = {vba_literal(folder)}
    sheetKey = {vba_literal(sheet)}
    targetName = {vba_literal(target)}
    sourceHeader = {vba_literal(source_header)}
    headerRows = {header_rows}
    addSource = {add_source}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.CutCopyMode = False

    If Len(folderPath) = 0 Then
        Err.Raise vbObjectError + 570, "Clara_MergeFolderWorkbooks", "Please choose a folder"
    End If
    If Right$(folderPath, 1) = "\" Then folderPath = Left$(folderPath, Len(folderPath) - 1)
    If Dir(folderPath, vbDirectory) = "" Then
        Err.Raise vbObjectError + 571, "Clara_MergeFolderWorkbooks", "Folder not found: " & folderPath
    End If

    ' The first file keeps all of its styling: its sheet (fonts, number
    ' formats, borders, merged cells, column widths, row heights) is copied
    ' as the base of the result.  Appended files keep their own fonts and
    ' cell formats; only their cell size follows the first file.
    fileName = Dir(folderPath & "\*.xls*")
    Do While Len(fileName) > 0
        If Not Clara_MergeSkipFile(fileName, targetName) Then
            firstName = fileName
            Exit Do
        End If
        fileName = Dir
    Loop
    If Len(firstName) = 0 Then
        Err.Raise vbObjectError + 573, "Clara_MergeFolderWorkbooks", "No Excel file found in the folder"
    End If

    ' A file that is already open is read as-is and left open: closing it
    ' would throw away the user's work.
    Set firstWb = Clara_MergeFindOpen(folderPath & "\" & firstName)
    firstOpen = firstWb Is Nothing
    If firstOpen Then
        On Error Resume Next
        Set firstWb = Workbooks.Open(FileName:=folderPath & "\" & firstName, ReadOnly:=True, UpdateLinks:=0)
        On Error GoTo Failed
    End If
    If firstWb Is Nothing Then
        Err.Raise vbObjectError + 574, "Clara_MergeFolderWorkbooks", "Cannot open " & firstName
    End If
    Set firstSheet = Clara_MergeFolderSheet(firstWb, sheetKey)
    If firstSheet Is Nothing Then
        Err.Raise vbObjectError + 574, "Clara_MergeFolderWorkbooks", "Worksheet not found in " & firstName
    End If

    ' Starting from a copy of the first sheet keeps every style it carries.
    Set outWb = Workbooks.Add
    Do While outWb.Worksheets.Count > 1
        outWb.Worksheets(outWb.Worksheets.Count).Delete
    Loop
    firstSheet.Copy After:=outWb.Worksheets(1)
    outWb.Worksheets(1).Delete
    Set dst = outWb.Worksheets(1)
    dst.Name = targetName

    Set rngSrc = firstSheet.UsedRange
    firstLastRow = rngSrc.Row + rngSrc.Rows.Count - 1
    firstLastCol = rngSrc.Column + rngSrc.Columns.Count - 1
    firstDataRows = firstLastRow - headerRows
    lastCol = firstLastCol + 1

    ' Column widths are copied as values so the merged sheet keeps exactly
    ' the first file's column sizes, including the new source column.  The
    ' base font is aligned first so widths do not get rescaled.
    On Error Resume Next
    outWb.Styles("Normal").Font.Name = firstWb.Styles("Normal").Font.Name
    outWb.Styles("Normal").Font.Size = firstWb.Styles("Normal").Font.Size
    On Error GoTo 0
    For c = 1 To firstLastCol
        dst.Columns(c).ColumnWidth = firstSheet.Columns(c).ColumnWidth
    Next c
    dst.Columns(lastCol).ColumnWidth = dst.Columns(firstLastCol).ColumnWidth

    If addSource Then
        If headerRows > 0 Then
            dst.Cells(headerRows, firstLastCol).Copy
            dst.Cells(headerRows, lastCol).PasteSpecial Paste:=xlPasteFormats
            dst.Cells(headerRows, lastCol).Value = sourceHeader
        End If
        If firstLastRow > headerRows Then
            dst.Cells(headerRows + 1, firstLastCol).Copy
            Set rngDst = dst.Range(dst.Cells(headerRows + 1, lastCol), dst.Cells(firstLastRow, lastCol))
            rngDst.PasteSpecial Paste:=xlPasteFormats
            rngDst.Value = firstName
        End If
        Application.CutCopyMode = False
    End If
    dstRow = firstLastRow + 1

    fileName = Dir(folderPath & "\*.xls*")
    Do While Len(fileName) > 0
        If Not Clara_MergeSkipFile(fileName, targetName) Then
            ' The first file is already in place: it is the style base.
            If StrComp(fileName, firstName, vbTextCompare) <> 0 Then
                Set srcWb = Clara_MergeFindOpen(folderPath & "\" & fileName)
                openedHere = srcWb Is Nothing
                If openedHere Then
                    On Error Resume Next
                    Set srcWb = Workbooks.Open(FileName:=folderPath & "\" & fileName, ReadOnly:=True, UpdateLinks:=0)
                    On Error GoTo Failed
                End If
                If Not srcWb Is Nothing Then
                    Set ws = Clara_MergeFolderSheet(srcWb, sheetKey)
                    If Not ws Is Nothing Then
                        Clara_MergeAppend dst, firstSheet, headerRows, firstLastCol, _
                            firstDataRows, addSource, dstRow, fileName, ws
                    End If
                    If openedHere Then srcWb.Close SaveChanges:=False
                    Set srcWb = Nothing
                End If
            End If
        End If
        fileName = Dir()
    Loop

    If firstOpen Then firstWb.Close SaveChanges:=False
    Set firstWb = Nothing

    outPath = folderPath & "\" & targetName & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx"
    outWb.SaveAs FileName:=outPath, FileFormat:=51
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    Set srcWb = Nothing
    If firstOpen And Not firstWb Is Nothing Then firstWb.Close SaveChanges:=False
    Set firstWb = Nothing
    If Not outWb Is Nothing Then outWb.Close SaveChanges:=False
    Set outWb = Nothing
    On Error GoTo 0
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 572, "Clara_MergeFolderWorkbooks", message
End Sub

Private Sub Clara_MergeAppend(ByRef dst As Worksheet, ByVal styleSheet As Worksheet, _
        ByVal headerRows As Long, ByVal firstLastCol As Long, ByVal firstDataRows As Long, _
        ByVal addSource As Boolean, ByRef dstRow As Long, ByVal fileName As String, _
        ByVal src As Worksheet)
    ' Appends one file's data rows keeping that file's own fonts, fills,
    ' borders and number formats; only the cell size (row heights and the
    ' sheet's column widths) follows the first file.
    Dim rngSrc As Range
    Dim rngDst As Range
    Dim copyRows As Long
    Dim k As Long
    Dim lastCol As Long
    Dim srcLastCol As Long

    Set rngSrc = src.UsedRange
    copyRows = rngSrc.Rows.Count - headerRows
    If copyRows <= 0 Then Exit Sub
    lastCol = firstLastCol + 1
    srcLastCol = rngSrc.Column + rngSrc.Columns.Count - 1

    ' Values and every cell format come from the source file, so its rows
    ' look exactly like they did there.
    rngSrc.Offset(headerRows, 0).Resize(copyRows, rngSrc.Columns.Count).Copy
    Set rngDst = dst.Range(dst.Cells(dstRow, 1), _
        dst.Cells(dstRow + copyRows - 1, rngSrc.Columns.Count))
    rngDst.PasteSpecial Paste:=xlPasteValuesAndNumberFormats
    rngDst.PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    ' Only the cell size is unified: row heights repeat the first file's
    ' data-row heights.
    If firstDataRows > 0 Then
        For k = 0 To copyRows - 1
            dst.Rows(dstRow + k).RowHeight = _
                styleSheet.Rows(headerRows + 1 + (k Mod firstDataRows)).RowHeight
        Next k
    End If
    If addSource Then
        Set rngDst = dst.Range(dst.Cells(dstRow, lastCol), dst.Cells(dstRow + copyRows - 1, lastCol))
        rngDst.Value = fileName
        src.Cells(headerRows + 1, srcLastCol).Copy
        rngDst.PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
    End If
    dstRow = dstRow + copyRows
End Sub

Private Function Clara_MergeFolderSheet(ByVal wb As Workbook, ByVal key As String) As Worksheet
    Dim idx As Long
    If Len(key) = 0 Then
        ' No sheet chosen: merge the sheet each file opens on (its current
        ' sheet), falling back to the first sheet when there is none.
        On Error Resume Next
        Set Clara_MergeFolderSheet = wb.ActiveSheet
        On Error GoTo 0
        If Clara_MergeFolderSheet Is Nothing Then
            Set Clara_MergeFolderSheet = wb.Worksheets(1)
        End If
    ElseIf IsNumeric(key) Then
        idx = CLng(key)
        If idx >= 1 And idx <= wb.Worksheets.Count Then
            Set Clara_MergeFolderSheet = wb.Worksheets(idx)
        End If
    Else
        On Error Resume Next
        Set Clara_MergeFolderSheet = wb.Worksheets(key)
        On Error GoTo 0
    End If
End Function

Private Function Clara_MergeFindOpen(ByVal fullName As String) As Workbook
    ' The workbook behind a file that is already open, so it can be read
    ' without opening (and later closing) a second window of it.
    Dim openWb As Workbook
    On Error Resume Next
    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, fullName, vbTextCompare) = 0 Then
            Set Clara_MergeFindOpen = openWb
            Exit For
        End If
    Next openWb
    On Error GoTo 0
End Function

Private Function Clara_MergeSkipFile(ByVal fileName As String, ByVal targetName As String) As Boolean
    ' Skip Excel lock files and results of a previous run in the same folder.
    If Left$(fileName, 2) = "~$" Then
        Clara_MergeSkipFile = True
    ElseIf LCase$(Left$(fileName, Len(targetName) + 1)) = LCase$(targetName & "_") Then
        Clara_MergeSkipFile = True
    End If
End Function'''
        return module_code(
            subtitle_zh=f"把「{folder or '所选文件夹'}」里的 Excel 文件合并成「{target}」",
            subtitle_en=f"Merge the Excel files in {folder or 'the chosen folder'} into {target}",
            procedure="Clara_MergeFolderWorkbooks",
            body=body,
        )


@register("SplitToWorkbooks")
class SplitToWorkbooks(VbaTemplate):
    name = "SplitToWorkbooks"
    level = "intermediate"
    popularity = 520
    zh_title = "拆分EXCEL（按某列内容）"
    en_title = "Split a sheet into separate workbooks"
    needs_workbook = False  # reads a source file and writes new files beside it
    zh_desc = (
        "按某一列的不同取值，把一张工作表的数据分别保存成独立的 .xlsx 文件，"
        "每个文件只包含一个分组；新文件默认生成在源 Excel 所在的文件夹里。"
    )
    en_desc = (
        "Splits one worksheet into one .xlsx file per distinct value in a column, "
        "each holding a single group. The new files go beside the source workbook by default."
    )
    zh_tips = [
        "无需打开工作簿：填写源 Excel 文件后点「直接运行」即可拆分；留空会弹出选择文件。",
        "新文件默认生成在源 Excel 所在的文件夹里，可另填输出文件夹。",
        "输出文件名会自动清理非法字符，重名时追加 _2、_3。",
        "已经在 Excel 里打开的源文件会直接读取当前内容，运行后不会被关闭。",
    ]
    en_tips = [
        "No workbook needed: type the source Excel file and press Run now; leave it blank to pick one.",
        "New files go into the source workbook's folder unless another folder is given.",
        "Illegal characters are cleaned from file names; duplicates get _2, _3.",
        "A source file already open in Excel is read as-is and stays open after the run.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "source",
                "源 Excel 文件",
                "Source Excel file",
                zh_hint="打开了 Excel 时自动填入最前端的工作簿；留空且没打开工作簿时会弹出选择文件",
                en_hint="Auto-fills the frontmost open workbook; blank with no Excel open asks you to pick one",
                role="source_file",
            ),
            VbaArg(
                "sheet",
                "源工作表名称",
                "Source worksheet",
                zh_hint="留空表示源文件当前打开的那张工作表",
                en_hint="Leave blank to use the source file's current worksheet",
            ),
            VbaArg(
                "column",
                "拆分依据列",
                "Split by column",
                default="A",
                required=True,
                zh_hint="填列字母，如 A、B、AB",
                en_hint="Use a column letter such as A, B, or AB",
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="填 0 表示没有表头",
                en_hint="Use 0 when there is no header",
            ),
            VbaArg(
                "prefix_mode",
                "输出文件命名方式",
                "File naming style",
                kind="choice",
                choices=[
                    ("custom", "自定义前缀文本", "Custom prefix text"),
                    ("pinyin", "按拼音排序加序号", "Pinyin order + numbered"),
                    ("order", "按拆分列已有顺序加序号", "Split-column order + numbered"),
                ],
                default="custom",
            ),
            VbaArg(
                "prefix_text",
                "文件名开头文本",
                "Leading text",
                default="拆分",
                zh_hint="自定义模式用作文件名前缀；序号模式可留空，填了就作为序号前面的文本",
                en_hint="Prefix in Custom mode; optional leading text before numbers otherwise",
            ),
            VbaArg(
                "prefix_digits",
                "序号位数",
                "Number of digits",
                default="2",
                zh_hint="仅序号模式生效；2=01,02；3=001,002；1=1,2,3",
                en_hint="Only used with numbered modes; 2 = 01,02; 3 = 001,002; 1 = 1,2,3",
            ),
            VbaArg(
                "folder",
                "输出文件夹",
                "Output folder",
                zh_hint="留空表示源 Excel 所在的文件夹",
                en_hint="Leave blank to write beside the source workbook",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        source = str(values.get("source", "")).strip()
        if source:
            if not Path(source).is_file():
                errors.append("找不到这个 Excel 文件 / This Excel file does not exist")
            elif Path(source).suffix.lower() not in (".xlsx", ".xlsm", ".xlsb", ".xls"):
                errors.append("源文件必须是 .xlsx / .xlsm / .xlsb / .xls / "
                              "The source must be an .xlsx, .xlsm, .xlsb or .xls file")
        column_error = _column_error(str(values.get("column", "")).strip())
        if column_error:
            errors.append(column_error)
        header = str(values.get("header_rows", "1")).strip()
        if not re.fullmatch(r"\d{1,2}", header) or int(header) > 10:
            errors.append("表头行数必须是 0–10 的整数 / Header rows must be 0 to 10")
        folder = str(values.get("folder", "")).strip()
        if folder and any(ch in folder for ch in '<>"|?*'):
            errors.append("输出路径含非法字符 / The output path contains invalid characters")
        # New prefix controls
        mode = str(values.get("prefix_mode", "custom")).strip() or "custom"
        if mode not in {"custom", "pinyin", "order"}:
            errors.append("命名方式选项无效 / Unknown naming style")
        text = str(values.get("prefix_text", "拆分")).strip() or "拆分"
        if any(ch in text for ch in '\\/:*?"<>|'):
            errors.append("开头文本不能含 \\ / : * ? \" < > | / Remove illegal characters from the leading text")
        digits = str(values.get("prefix_digits", "2")).strip()
        if not re.fullmatch(r"\d", digits):
            errors.append("序号位数必须是 1–9 的一位整数 / Digits must be a single digit from 1 to 9")
        else:
            digits_value = int(digits)
            if digits_value < 1 or digits_value > 9:
                errors.append("序号位数必须是 1–9 的一位整数 / Digits must be a single digit from 1 to 9")
        sheet = str(values.get("sheet", "")).strip()
        if sheet and not re.fullmatch(r"[^\\/?*\[\]:]{1,31}", sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        source = str(kwargs.get("source", "")).strip()
        column = str(kwargs.get("column", "")).strip().upper() or "A"
        folder = str(kwargs.get("folder", "")).strip()
        mode = str(kwargs.get("prefix_mode", "custom")).strip() or "custom"
        text = str(kwargs.get("prefix_text", "")).strip()
        if mode == "custom" and not text:
            text = "拆分"
        try:
            digits = max(1, min(9, int(str(kwargs.get("prefix_digits", "2")).strip() or "2")))
        except ValueError:
            digits = 2
        try:
            header_rows = int(str(kwargs.get("header_rows", "1")).strip() or "1")
        except ValueError:
            header_rows = 1
        body = rf'''Public Sub Clara_SplitToWorkbooks()
    Dim srcWb As Workbook
    Dim src As Worksheet
    Dim data As Variant
    Dim dict As Object
    Dim key As Variant
    Dim keyText As String
    Dim keyCol As Long
    Dim headerRows As Long
    Dim firstRow As Long
    Dim i As Long
    Dim c As Long
    Dim rowList As Collection
    Dim rowIndex As Variant
    Dim outWb As Workbook
    Dim dst As Worksheet
    Dim keepSet As Object
    Dim r As Long
    Dim outDir As String
    Dim prefixText As String
    Dim prefixMode As String
    Dim prefixDigits As Long
    Dim baseName As String
    Dim fileName As String
    Dim suffix As Long
    Dim message As String
    Dim sourceName As String
    Dim sourcePath As String
    Dim colLetter As String
    Dim openedHere As Boolean
    Dim orderedKeys() As String
    Dim keyCount As Long
    Dim indexMap As Object
    Dim idx As Long
    Dim mask As String

    sourceName = {vba_literal(sheet)}
    sourcePath = {vba_literal(source)}
    colLetter = {vba_literal(column)}
    outDir = {vba_literal(folder)}
    prefixText = {vba_literal(text)}
    prefixMode = {vba_literal(mode)}
    prefixDigits = {digits}
    headerRows = {header_rows}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.CutCopyMode = False

    ' The split runs from a source file, so it works even when no workbook
    ' is open: a file typed in the form is used, otherwise the current
    ' workbook, otherwise the user is asked to pick one.
    If Len(sourcePath) = 0 Then
        If Len(ThisWorkbook.Path) > 0 Then
            sourcePath = ThisWorkbook.FullName
        Else
            sourcePath = Clara_SplitPickFile()
        End If
    End If
    If Len(sourcePath) = 0 Then
        Err.Raise vbObjectError + 580, "Clara_SplitToWorkbooks", "Please choose an Excel file"
    End If
    ' A file that is already open is read as-is and left open: closing it
    ' would throw away the user's work.
    Set srcWb = Clara_SplitFindOpen(sourcePath)
    openedHere = srcWb Is Nothing
    If openedHere Then
        On Error Resume Next
        Set srcWb = Workbooks.Open(FileName:=sourcePath, ReadOnly:=True, UpdateLinks:=0)
        On Error GoTo Failed
    End If
    If srcWb Is Nothing Then
        Err.Raise vbObjectError + 588, "Clara_SplitToWorkbooks", "Cannot open " & sourcePath
    End If
    If Len(sourceName) = 0 Then
        Set src = srcWb.ActiveSheet
    Else
        Set src = srcWb.Worksheets(sourceName)
    End If
    If Len(outDir) = 0 Then outDir = Clara_SplitFolderOf(srcWb.FullName)
    If Right$(outDir, 1) = "\" Then outDir = Left$(outDir, Len(outDir) - 1)
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    If src.UsedRange.Cells.Count < 2 Then
        Err.Raise vbObjectError + 581, "Clara_SplitToWorkbooks", "No data on " & src.Name
    End If
    data = src.UsedRange.Value2
    If Not IsArray(data) Then
        Err.Raise vbObjectError + 582, "Clara_SplitToWorkbooks", "No data rows on " & src.Name
    End If
    keyCol = src.Range(colLetter & "1").Column - src.UsedRange.Column + 1
    If keyCol < 1 Or keyCol > UBound(data, 2) Then
        Err.Raise vbObjectError + 583, "Clara_SplitToWorkbooks", "Column " & colLetter & " is outside the used range"
    End If
    firstRow = headerRows + 1
    If UBound(data, 1) < firstRow Then
        Err.Raise vbObjectError + 584, "Clara_SplitToWorkbooks", "No data rows after the header"
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    For i = firstRow To UBound(data, 1)
        keyText = Trim$(CStr(data(i, keyCol)))
        If Len(keyText) = 0 Then keyText = "(空白)"
        If Not dict.Exists(keyText) Then
            Set rowList = New Collection
            dict.Add keyText, rowList
        End If
        dict(keyText).Add i
    Next i

    ' Order the keys by the chosen style, then build a 1-based index map.
    keyCount = dict.Count
    If keyCount = 0 Then
        Err.Raise vbObjectError + 584, "Clara_SplitToWorkbooks", "No distinct values in the split column"
    End If
    ReDim orderedKeys(0 To keyCount - 1)
    i = 0
    For Each key In dict
        orderedKeys(i) = CStr(key)
        i = i + 1
    Next key
    Select Case prefixMode
        Case "pinyin"
            Call Clara_SplitSortArray(orderedKeys)
        Case Else ' "custom", "order" — keep Dictionary's first-seen order
    End Select
    Set indexMap = CreateObject("Scripting.Dictionary")
    For i = 0 To keyCount - 1
        indexMap(orderedKeys(i)) = i + 1
    Next i
    mask = String$(prefixDigits, "0")

    For Each key In dict.Keys
        idx = CLng(indexMap(CStr(key)))
        baseName = Clara_SplitBuildName(prefixMode, prefixText, idx, mask, CStr(key))
        fileName = baseName & ".xlsx"
        suffix = 1
        Do While Dir(outDir & "\" & fileName) <> ""
            suffix = suffix + 1
            If suffix > 999 Then
                Err.Raise vbObjectError + 585, "Clara_SplitToWorkbooks", "Too many files named " & baseName
            End If
            fileName = baseName & "_" & CStr(suffix) & ".xlsx"
        Loop
        Set outWb = Workbooks.Add
        Set dst = outWb.Worksheets(1)
        ' Keep the original values and cell formats; delete the other groups bottom-up.
        src.UsedRange.Copy
        dst.Cells(1, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
        dst.Cells(1, 1).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        For c = 1 To UBound(data, 2)
            dst.Columns(c).ColumnWidth = src.Columns(src.UsedRange.Column + c - 1).ColumnWidth
        Next c
        For r = 1 To UBound(data, 1)
            dst.Rows(r).RowHeight = src.Rows(src.UsedRange.Row + r - 1).RowHeight
        Next r
        Set rowList = dict(key)
        Set keepSet = CreateObject("Scripting.Dictionary")
        For Each rowIndex In rowList
            keepSet(CLng(rowIndex)) = True
        Next rowIndex
        For r = UBound(data, 1) To firstRow Step -1
            If Not keepSet.Exists(r) Then dst.Rows(r).Delete
        Next r
        Clara_SplitSetSheetName dst, Clara_SplitSafe(CStr(key))
        outWb.SaveAs FileName:=outDir & "\" & fileName, FileFormat:=51
        outWb.Close SaveChanges:=False
        Set outWb = Nothing
    Next key

    If openedHere Then srcWb.Close SaveChanges:=False
    Set srcWb = Nothing
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If Not outWb Is Nothing Then outWb.Close SaveChanges:=False
    Set outWb = Nothing
    If openedHere And Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    Set srcWb = Nothing
    On Error GoTo 0
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 586, "Clara_SplitToWorkbooks", message
End Sub

Private Function Clara_SplitFindOpen(ByVal fullName As String) As Workbook
    Dim openWb As Workbook
    On Error Resume Next
    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, fullName, vbTextCompare) = 0 Then
            Set Clara_SplitFindOpen = openWb
            Exit For
        End If
    Next openWb
    On Error GoTo 0
End Function

Private Function Clara_SplitFolderOf(ByVal fullName As String) As String
    Dim at As Long
    at = InStrRev(fullName, "\")
    If at > 0 Then
        Clara_SplitFolderOf = Left$(fullName, at - 1)
    Else
        Clara_SplitFolderOf = CurDir$()
    End If
End Function

Private Function Clara_SplitPickFile() As String
    Dim picked As Variant
    picked = Application.GetOpenFilename( _
        FileFilter:="Excel 文件 (*.xlsx;*.xlsm;*.xlsb;*.xls),*.xlsx;*.xlsm;*.xlsb;*.xls", _
        Title:="选择要拆分的 Excel 文件")
    If VarType(picked) = vbBoolean Then
        Clara_SplitPickFile = ""
    Else
        Clara_SplitPickFile = CStr(picked)
    End If
End Function

Private Function Clara_SplitSafe(ByVal value As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        value = Replace(value, CStr(bad(i)), "_")
    Next i
    value = Replace(Replace(Replace(value, vbCr, " "), vbLf, " "), vbTab, " ")
    value = Trim$(value)
    Do While Len(value) > 0 And (Right$(value, 1) = "." Or Right$(value, 1) = " ")
        value = Left$(value, Len(value) - 1)
    Loop
    If Len(value) = 0 Then value = "Sheet"
    If Len(value) > 100 Then value = Left$(value, 100)
    Clara_SplitSafe = value
End Function

Private Function Clara_SplitSetSheetName(ByVal dst As Worksheet, ByVal baseName As String) As String
    Dim dup As Long
    Dim candidate As String
    dup = 1
    candidate = baseName
    Do
        On Error Resume Next
        dst.Name = candidate
        If Err.Number = 0 Then
            On Error GoTo 0
            Clara_SplitSetSheetName = candidate
            Exit Function
        End If
        Err.Clear
        On Error GoTo 0
        dup = dup + 1
        If dup > 999 Then
            Err.Raise vbObjectError + 587, "Clara_SplitToWorkbooks", "Could not name a sheet for " & baseName
        End If
        candidate = Left$(baseName, 31 - Len("_" & CStr(dup))) & "_" & CStr(dup)
    Loop
End Function

Private Function Clara_SplitBuildName( _
        ByVal mode As String, ByVal prefixText As String, _
        ByVal idx As Long, ByVal mask As String, ByVal keyText As String) As String
    ' Build the safe file-name base from the chosen naming style.
    ' prefixText is passed through Clara_SplitLight so the user can leave it
    ' blank without it being forced to a default; keyText goes through the
    ' stricter Clara_SplitSafe that substitutes "Sheet" for blank groups.
    Dim piece1 As String
    Dim piece2 As String
    Dim piece3 As String
    piece1 = Clara_SplitLight(prefixText)
    piece3 = Clara_SplitSafe(keyText)
    Select Case mode
        Case "custom"
            If Len(piece1) > 0 Then
                Clara_SplitBuildName = piece1 & "_" & piece3
            Else
                Clara_SplitBuildName = piece3
            End If
        Case Else  ' "pinyin", "order" — all produce numbered files
            piece2 = Format$(idx, mask)
            If Len(piece1) > 0 Then
                Clara_SplitBuildName = piece1 & "_" & piece2 & "_" & piece3
            Else
                Clara_SplitBuildName = piece2 & "_" & piece3
            End If
    End Select
End Function

Private Function Clara_SplitLight(ByVal value As String) As String
    ' Like Clara_SplitSafe but preserves empty strings — no "Sheet" fallback.
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        value = Replace(value, CStr(bad(i)), "_")
    Next i
    value = Replace(Replace(Replace(value, vbCr, " "), vbLf, " "), vbTab, " ")
    Clara_SplitLight = Trim$(value)
End Function

Private Sub Clara_SplitSortArray(ByRef keys() As String)
    ' Sorts keys ascending using Excel's own locale-aware sort.  On a
    ' Chinese Windows + Chinese Office the default sort is by pinyin,
    ' which gives the expected "一, 二, 三, 甲, 乙, 丙" order for most
    ' everyday data.  The array is written into a temporary sheet, sorted,
    ' and read back so Excel handles all the Unicode and locale work.
    Dim tmpWb As Workbook
    Dim tmpWs As Worksheet
    Dim n As Long
    Dim i As Long
    On Error GoTo Failed
    Set tmpWb = Workbooks.Add
    Set tmpWs = tmpWb.Worksheets(1)
    n = UBound(keys) - LBound(keys) + 1
    tmpWs.Range("A1").Resize(n, 1).Value = Application.Transpose(keys)
    tmpWs.Range("A1").Resize(n, 1).Sort Key1:=tmpWs.Range("A1"), Order1:=xlAscending, Header:=xlNo
    For i = 0 To n - 1
        keys(LBound(keys) + i) = CStr(tmpWs.Cells(i + 1, 1).Value)
    Next i
    tmpWb.Close SaveChanges:=False
    Set tmpWb = Nothing
    Exit Sub
Failed:
    On Error Resume Next
    If Not tmpWb Is Nothing Then tmpWb.Close SaveChanges:=False
    Set tmpWb = Nothing
    ' If sorting fails for any reason, silently leave the order as-is —
    ' the split itself still works, just without the requested ordering.
End Sub'''
        return module_code(
            subtitle_zh=f"按 {column} 列拆分成独立工作簿",
            subtitle_en=f"Split a worksheet into separate workbooks by column {column}",
            procedure="Clara_SplitToWorkbooks",
            body=body,
        )


@register("DedupeRows")
class DedupeRows(VbaTemplate):
    name = "DedupeRows"
    level = "simple"
    popularity = 70
    zh_title = "分析：行数据部分相同、部分不同，按规则去重复行"
    en_title = "Remove duplicate rows by multiple columns"
    zh_desc = (
        "按一个或多个关键列的组合判断重复，把保留的行写入一张新表。"
        "可以选择保留第一次、最后一次或第 N 次出现的记录。"
    )
    en_desc = (
        "Treats rows as duplicates when the chosen key columns all match, "
        "and writes the kept rows to a new sheet. Keep the first, the last, or the Nth occurrence."
    )
    zh_tips = [
        "留空关键列时按整行内容判断重复。",
        "选择“保留第 N 次出现”时，出现次数不足 N 的分组不会保留。",
        "结果写入新表，原数据保持不变；目标表已存在时会先清空。",
        "结果表保留原表的字体、边框、数字与文本格式，身份证号等文本列不会变形。",
    ]
    en_tips = [
        "Leave the key columns blank to compare whole rows.",
        "With “keep the Nth occurrence”, groups that appear fewer than N times are dropped.",
        "Results go to a new sheet; the source stays untouched and an existing target is cleared.",
        "The result keeps source fonts, borders, number formats, and text formats, so ID text stays text.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "源工作表名称",
                "Source worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "key_columns",
                "判断重复的关键列",
                "Key columns",
                zh_hint="用逗号分隔，如 A,C；留空表示整行比较",
                en_hint="Comma separated, e.g. A,C; leave blank to compare whole rows",
            ),
            VbaArg(
                "keep",
                "保留哪一条",
                "Which row to keep",
                kind="choice",
                default="first",
                zh_hint="选“保留第 N 次出现”后数字会高亮，可直接输入或按 ↑/↓ 修改",
                en_hint="Pick the Nth occurrence: the number is highlighted — type it or press ↑/↓",
                choices=[
                    ("first", "保留第一次出现的记录", "Keep the first occurrence"),
                    ("last", "保留最后一次出现的记录", "Keep the last occurrence"),
                    ("nth", "保留第 N 次出现的结果", "Keep the Nth occurrence"),
                ],
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="表头行原样复制到结果表；填 0 表示没有表头",
                en_hint="Header rows are copied as-is; use 0 when there is no header",
            ),
            VbaArg(
                "target",
                "结果表名称",
                "Result sheet name",
                default="去重结果",
                required=True,
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        keys = str(values.get("key_columns", "")).replace("，", ",").strip()
        if keys:
            parts = [part.strip() for part in keys.split(",")]
            if any(not re.fullmatch(r"[A-Za-z]{1,3}", part) for part in parts):
                errors.append("关键列请用逗号分隔的列字母，如 A,C / Use comma-separated column letters such as A,C")
        header = str(values.get("header_rows", "1")).strip()
        if not re.fullmatch(r"\d{1,2}", header) or int(header) > 10:
            errors.append("表头行数必须是 0–10 的整数 / Header rows must be 0 to 10")
        target = str(values.get("target", "")).strip()
        if _bad_sheet_name(target):
            errors.append("结果表名称不合法 / Use a valid result sheet name")
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        if sheet and target and sheet.lower() == target.lower():
            errors.append("结果表不能与源工作表同名 / The result sheet must differ from the source sheet")
        if str(values.get("keep", "first")).strip().lower() == "nth":
            occurrence = str(values.get("occurrence", "1")).strip()
            if not re.fullmatch(r"\d{1,4}", occurrence) or int(occurrence) < 1:
                errors.append("第几次出现必须是 1–9999 的整数 / Occurrence must be an integer from 1 to 9999")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        keys = str(kwargs.get("key_columns", "")).replace("，", ",").strip()
        keep_value = str(kwargs.get("keep", "first")).strip().lower()
        keep_last = keep_value == "last"
        keep_nth = keep_value == "nth"
        try:
            nth_keep = int(str(kwargs.get("occurrence", "1")).strip() or "1")
        except ValueError:
            nth_keep = 1
        if nth_keep < 1:
            nth_keep = 1
        target = str(kwargs.get("target", "")).strip() or "去重结果"
        try:
            header_rows = int(str(kwargs.get("header_rows", "1")).strip() or "1")
        except ValueError:
            header_rows = 1
        body = rf'''Public Sub Clara_DedupeRows()
    Dim wb As Workbook
    Dim src As Worksheet
    Dim dst As Worksheet
    Dim data As Variant
    Dim dict As Object
    Dim kept As Object
    Dim keysText As String
    Dim keyParts() As String
    Dim keyCols() As Long
    Dim keyCount As Long
    Dim part As Variant
    Dim keyText As String
    Dim lastRow As Long
    Dim lastCol As Long
    Dim headerRows As Long
    Dim keepLast As Boolean
    Dim keepNth As Boolean
    Dim nthKeep As Long
    Dim targetName As String
    Dim sourceName As String
    Dim i As Long
    Dim c As Long
    Dim colIndex As Long
    Dim message As String

    sourceName = {vba_literal(sheet)}
    keysText = {vba_literal(keys)}
    targetName = {vba_literal(target)}
    headerRows = {header_rows}
    keepLast = {keep_last}
    keepNth = {keep_nth}
    nthKeep = {nth_keep}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set src = wb.ActiveSheet
    Else
        Set src = wb.Worksheets(sourceName)
    End If
    If StrComp(targetName, src.Name, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 590, "Clara_DedupeRows", "The result sheet must differ from the source sheet"
    End If
    If src.UsedRange.Cells.Count < 2 Then
        Err.Raise vbObjectError + 591, "Clara_DedupeRows", "No data on " & src.Name
    End If
    data = src.UsedRange.Value2
    If Not IsArray(data) Then
        Err.Raise vbObjectError + 592, "Clara_DedupeRows", "No data rows on " & src.Name
    End If
    lastRow = UBound(data, 1)
    lastCol = UBound(data, 2)
    If lastRow <= headerRows Then
        Err.Raise vbObjectError + 593, "Clara_DedupeRows", "No data rows after the header"
    End If

    If Len(keysText) = 0 Then
        keyCount = lastCol
        ReDim keyCols(1 To keyCount)
        For c = 1 To keyCount
            keyCols(c) = c
        Next c
    Else
        keyParts = Split(keysText, ",")
        keyCount = 0
        For Each part In keyParts
            If Len(Trim$(CStr(part))) > 0 Then keyCount = keyCount + 1
        Next part
        ReDim keyCols(1 To keyCount)
        keyCount = 0
        For Each part In keyParts
            If Len(Trim$(CStr(part))) > 0 Then
                colIndex = src.Range(UCase$(Trim$(CStr(part))) & "1").Column - src.UsedRange.Column + 1
                If colIndex < 1 Or colIndex > lastCol Then
                    Err.Raise vbObjectError + 594, "Clara_DedupeRows", _
                        "Key column is outside the used range: " & CStr(part)
                End If
                keyCount = keyCount + 1
                keyCols(keyCount) = colIndex
            End If
        Next part
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    If keepNth Then Set kept = CreateObject("Scripting.Dictionary")
    For i = headerRows + 1 To lastRow
        keyText = Clara_DedupeKey(data, i, keyCols, keyCount)
        If keepNth Then
            If dict.Exists(keyText) Then
                dict(keyText) = CLng(dict(keyText)) + 1
            Else
                dict.Add keyText, 1
            End If
            If CLng(dict(keyText)) = nthKeep Then kept(keyText) = i
        ElseIf keepLast Then
            If dict.Exists(keyText) Then
                dict(keyText) = i
            Else
                dict.Add keyText, i
            End If
        Else
            If Not dict.Exists(keyText) Then dict.Add keyText, i
        End If
    Next i

    Set dst = Nothing
    On Error Resume Next
    Set dst = wb.Worksheets(targetName)
    On Error GoTo Failed
    If dst Is Nothing Then
        Set dst = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        dst.Name = targetName
    End If
    dst.Cells.UnMerge
    dst.Cells.Clear

    ' Copy values with their original number formats, then the cell formats,
    ' so text codes such as ID numbers keep the exact look of the source.
    src.UsedRange.Copy
    dst.Cells(1, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
    dst.Cells(1, 1).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    For c = 1 To lastCol
        dst.Columns(c).ColumnWidth = src.Columns(src.UsedRange.Column + c - 1).ColumnWidth
    Next c
    For i = 1 To lastRow
        dst.Rows(i).RowHeight = src.Rows(src.UsedRange.Row + i - 1).RowHeight
    Next i

    ' Remove every row that is not the kept occurrence, bottom-up.
    For i = lastRow To headerRows + 1 Step -1
        keyText = Clara_DedupeKey(data, i, keyCols, keyCount)
        If keepNth Then
            If kept.Exists(keyText) Then
                If CLng(kept(keyText)) <> i Then dst.Rows(i).Delete
            Else
                dst.Rows(i).Delete
            End If
        Else
            If CLng(dict(keyText)) <> i Then
                dst.Rows(i).Delete
            End If
        End If
    Next i

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 595, "Clara_DedupeRows", message
End Sub

Private Function Clara_DedupeKey( _
    ByRef data As Variant, _
    ByVal rowIndex As Long, _
    ByRef keyCols() As Long, _
    ByVal keyCount As Long) As String
    Dim c As Long
    Dim text As String
    text = ""
    For c = 1 To keyCount
        text = text & Chr$(1) & Clara_DedupeText(data(rowIndex, keyCols(c)))
    Next c
    Clara_DedupeKey = text
End Function

Private Function Clara_DedupeText(ByVal value As Variant) As String
    If IsError(value) Then
        Clara_DedupeText = "#ERROR"
    ElseIf IsEmpty(value) Then
        Clara_DedupeText = ""
    ElseIf VarType(value) = vbDate Then
        Clara_DedupeText = Format$(value, "yyyy-mm-dd hh:mm:ss")
    Else
        Clara_DedupeText = Trim$(CStr(value))
    End If
End Function'''
        return module_code(
            subtitle_zh=f"按关键列去重到「{target}」",
            subtitle_en=f"Remove duplicates into {target}",
            procedure="Clara_DedupeRows",
            body=body,
        )


@register("UnmergeAndFill")
class UnmergeAndFill(VbaTemplate):
    name = "UnmergeAndFill"
    level = "simple"
    popularity = 80
    zh_title = "取消合并单元格并向下单元格填充"
    en_title = "Unmerge cells and fill them down"
    zh_desc = (
        "把指定区域里的合并单元格全部取消合并，并把合并区域左上角的值"
        "填满原来的整个区域，方便后续筛选、排序和透视。"
    )
    en_desc = (
        "Unmerges every merged cell in the chosen range and fills the whole former area "
        "with its top-left value, so filtering, sorting, and pivoting work again."
    )
    zh_tips = [
        "只处理所选区域；留空区域表示整张已用区域。",
        "填充的是数值本身，不保留原本的边框和底纹样式。",
    ]
    en_tips = [
        "Only the chosen range is processed; leave it blank for the used range.",
        "Only values are filled; original borders and shading are not reapplied.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "range",
                "处理区域",
                "Range",
                zh_hint="如 A1:D200、J:J；留空表示整张已用区域",
                en_hint="e.g. A1:D200 or J:J; leave blank for the whole used range",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        address = str(values.get("range", "")).strip()
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 A1、A1:D200 或 J:J / Use A1, A1:D200 or J:J")
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        body = rf'''Public Sub Clara_UnmergeAndFill()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim target As Range
    Dim cell As Range
    Dim area As Range
    Dim items As Collection
    Dim pair As Variant
    Dim i As Long
    Dim sourceName As String
    Dim address As String
    Dim message As String

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sourceName)
    End If
    If Len(address) = 0 Then
        Set target = ws.UsedRange
    Else
        Set target = ws.Range(address)
    End If
    Set target = Application.Intersect(target, ws.UsedRange)
    If target Is Nothing Then GoTo Done

    Set items = New Collection
    For Each cell In target.Cells
        If cell.MergeCells Then
            Set area = cell.MergeArea
            If StrComp(cell.Address, area.Cells(1, 1).Address, vbTextCompare) = 0 Then
                items.Add Array(area.Address, area.Cells(1, 1).Value)
            End If
        End If
    Next cell
    If items.Count > 0 Then
        target.UnMerge
        For i = 1 To items.Count
            pair = items(i)
            ws.Range(CStr(pair(0))).Value = pair(1)
        Next i
    End If

Done:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 600, "Clara_UnmergeAndFill", message
End Sub'''
        return module_code(
            subtitle_zh=f"取消合并并填充 {address or '已用区域'}",
            subtitle_en=f"Unmerge and fill {address or 'the used range'}",
            procedure="Clara_UnmergeAndFill",
            body=body,
        )


_MERGE_TYPE = ("same", "blank", "both")

_MERGE_ALIGN = {
    "left_top": ("xlLeft", "xlTop"),
    "center_top": ("xlCenter", "xlTop"),
    "right_top": ("xlRight", "xlTop"),
    "left_center": ("xlLeft", "xlCenter"),
    "center": ("xlCenter", "xlCenter"),
    "right_center": ("xlRight", "xlCenter"),
    "left_bottom": ("xlLeft", "xlBottom"),
    "center_bottom": ("xlCenter", "xlBottom"),
    "right_bottom": ("xlRight", "xlBottom"),
}


@register("MergeDown")
class MergeDown(VbaTemplate):
    name = "MergeDown"
    level = "simple"
    popularity = 75
    zh_title = "自动向下合并空白或者相同单元格"
    en_title = "Merge blank or identical cells downwards"
    zh_desc = (
        "在选定区域里逐列合并相邻单元格：可以把内容相同的并成一块，"
        "也可以让有值的单元格向下合并紧跟其后的空白（例如标题占住下面的空行）；合并后的文字位置可选 9 个方向。"
    )
    en_desc = (
        "Merges adjacent cells downwards, column by column: identical values collapse into one block, "
        "and a filled cell can swallow the blank cells right below it; the merged text sits in one of nine positions."
    )
    zh_tips = [
        "三种模式：只合并相同值、只让有值单元格向下吞并空白、或两者都做（默认只合并相同值）。",
        "「合并空白」是由上往下：有文字的单元格把它下面紧挨着的空白一起并进去；区域最上面没有文字的空白不动。",
        "每列各自判断：部门列合成一大格时，旁边的姓名列保持原样。",
        "合并后保留左上角单元格的值和格式；留空区域表示整张已用区域。",
    ]
    en_tips = [
        "Three modes: identical values only, blanks swallowed downwards only, or both (identical values by default).",
        "In blank mode a filled cell absorbs the empty cells right below it;"
        " leading blanks with nothing above stay put.",
        "Each column is judged on its own: a merged department column leaves names untouched.",
        "The top-left cell keeps its value and formatting; a blank range means the used range.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "range",
                "处理区域",
                "Range",
                zh_hint="先在 Excel 里框选，如 A2:B200、J:J；留空表示整张已用区域",
                en_hint="e.g. A2:B200 or J:J; leave blank for the whole used range",
            ),
            VbaArg(
                "merge_type",
                "合并内容",
                "Content to merge",
                kind="choice",
                radios=True,
                default="same",
                choices=[
                    ("same", "合并相同单元格", "Identical cells"),
                    ("blank", "合并空白单元格", "Blank cells"),
                    ("both", "以上两项都要", "Both of them"),
                ],
                zh_hint="相同值相邻合并；空白由上方有值单元格向下吞并；默认只合并相同值",
                en_hint="Identical values merge; blanks are absorbed by the filled cell above; identical by default",
            ),
            VbaArg(
                "align",
                "合并后对齐方式",
                "Alignment",
                kind="choice",
                default="center",
                choices=[
                    ("left_top", "左上", "Top left"),
                    ("center_top", "中上", "Top centre"),
                    ("right_top", "右上", "Top right"),
                    ("left_center", "左中", "Middle left"),
                    ("center", "居中", "Centre"),
                    ("right_center", "右中", "Middle right"),
                    ("left_bottom", "左下", "Bottom left"),
                    ("center_bottom", "中下", "Bottom centre"),
                    ("right_bottom", "右下", "Bottom right"),
                ],
                zh_hint="文字在合并后单元格里的位置，默认居中",
                en_hint="Where the text sits inside each merged cell; centred by default",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        address = str(values.get("range", "")).strip()
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 A1、A1:D200 或 J:J / Use A1, A1:D200 or J:J")
        align = str(values.get("align", "center")).strip() or "center"
        if align not in _MERGE_ALIGN:
            errors.append("对齐方式只能是 9 个方向之一 / Alignment must be one of nine positions")
        merge_type = str(values.get("merge_type", "same")).strip() or "same"
        if merge_type not in _MERGE_TYPE:
            errors.append("合并内容只能是相同单元格、空白单元格或两者 / Unknown merge content")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        align = str(kwargs.get("align", "center")).strip() or "center"
        h_align, v_align = _MERGE_ALIGN.get(align, _MERGE_ALIGN["center"])
        merge_type = str(kwargs.get("merge_type", "same")).strip() or "same"
        if merge_type not in _MERGE_TYPE:
            merge_type = "same"
        body = rf'''Public Sub Clara_MergeDown()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim target As Range
    Dim data As Variant
    Dim block As Range
    Dim sourceName As String
    Dim address As String
    Dim message As String
    Dim firstRow As Long
    Dim firstColumn As Long
    Dim rowCount As Long
    Dim colCount As Long
    Dim columnIndex As Long
    Dim i As Long
    Dim runEnd As Long
    Dim currentKey As String
    Dim nextKey As String
    Dim mergeType As String
    Dim mergedCount As Long
    Dim oldCalc As Long

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    mergeType = {vba_literal(merge_type)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set ws = wb.ActiveSheet
        If ws Is Nothing Then
            Err.Raise vbObjectError + 690, "Clara_MergeDown", "No active worksheet"
        End If
        If Not ws.Parent Is wb Then
            Err.Raise vbObjectError + 691, "Clara_MergeDown", _
                "The active sheet belongs to another workbook; open the workbook you want to merge"
        End If
    Else
        Set ws = wb.Worksheets(sourceName)
    End If
    If ws.ProtectContents Then
        Err.Raise vbObjectError + 692, "Clara_MergeDown", "Worksheet is protected: " & ws.Name
    End If

    If Len(address) = 0 Then
        Set target = ws.UsedRange
    Else
        Set target = ws.Range(address)
    End If
    Set target = Application.Intersect(target, ws.UsedRange)
    If target Is Nothing Then GoTo Done
    If target.Cells.CountLarge < 2 Then GoTo Done
    If target.MergeCells Then GoTo Done

    data = target.Value
    firstRow = target.Row
    firstColumn = target.Column
    rowCount = target.Rows.Count
    colCount = target.Columns.Count

    For columnIndex = 1 To colCount
        i = 1
        Do While i <= rowCount
            currentKey = ClaraMergeKey(data(i, columnIndex))
            If Len(currentKey) = 0 Then
                i = i + 1
            Else
                runEnd = i
                If mergeType = "same" Or mergeType = "both" Then
                    Do While runEnd < rowCount
                        nextKey = ClaraMergeKey(data(runEnd + 1, columnIndex))
                        If StrComp(nextKey, currentKey, vbBinaryCompare) <> 0 Then Exit Do
                        runEnd = runEnd + 1
                    Loop
                End If
                If mergeType = "blank" Or mergeType = "both" Then
                    Do While runEnd < rowCount
                        nextKey = ClaraMergeKey(data(runEnd + 1, columnIndex))
                        If Len(nextKey) > 0 Then Exit Do
                        runEnd = runEnd + 1
                    Loop
                End If
                If runEnd > i Then
                    Set block = ws.Range(ws.Cells(firstRow + i - 1, firstColumn + columnIndex - 1), _
                                         ws.Cells(firstRow + runEnd - 1, firstColumn + columnIndex - 1))
                    block.Merge
                    block.HorizontalAlignment = {h_align}
                    block.VerticalAlignment = {v_align}
                    mergedCount = mergedCount + 1
                End If
                i = runEnd + 1
            End If
        Loop
    Next columnIndex

Done:
    Application.StatusBar = "ClaraEasyExcel: merged " & CStr(mergedCount) & _
        " block(s) in " & ws.Name
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 689, "Clara_MergeDown", message
End Sub

Private Function ClaraMergeKey(ByVal value As Variant) As String
    If IsError(value) Then
        ClaraMergeKey = vbNullString
    ElseIf IsEmpty(value) Then
        ClaraMergeKey = vbNullString
    ElseIf VarType(value) = vbDate Then
        ClaraMergeKey = Format$(value, "yyyy-mm-dd hh:nn:ss")
    Else
        ClaraMergeKey = CStr(value)
    End If
End Function'''
        mode_zh = {"same": "相同值", "blank": "空白", "both": "相同值与空白"}[merge_type]
        mode_en = {
            "same": "identical cells",
            "blank": "blank cells",
            "both": "identical and blank cells",
        }[merge_type]
        return module_code(
            subtitle_zh=f"自动向下合并 {mode_zh}：{address or '已用区域'}",
            subtitle_en=f"Merge {mode_en} downwards in {address or 'the used range'}",
            procedure="Clara_MergeDown",
            body=body,
        )


_SERIAL_STYLES = ("arabic", "chinese", "upper", "lower")

_SERIAL_STYLE_ZH = {
    "arabic": "阿拉伯数字 1、2、3…",
    "chinese": "中文数字 一、二、三…",
    "upper": "英文大写字母 A、B、C…",
    "lower": "英文小写字母 a、b、c…",
}


@register("SerialNumbers")
class SerialNumbers(VbaTemplate):
    name = "SerialNumbers"
    level = "simple"
    popularity = 65
    zh_title = "加序号（支持在普通或者合并单元格前）"
    en_title = "Number rows before plain or merged cells"
    zh_desc = (
        "把序号写进所选的那一列（一般是数据左边空着的一列）：可以用阿拉伯数字、中文数字或英文大小写字母，"
        "起始序号自己定；右边那一列如果合并了几行，左边的序号也合并成同样高的一块。"
    )
    en_desc = (
        "Writes the serial numbers into the picked column (normally the empty column left of the "
        "data), as Arabic digits, Chinese numerals or letters, starting from any number; a merged "
        "cell on the right makes its number just as tall."
    )
    zh_tips = [
        "框选要放序号的那一列（例如 A2:A60），序号就写进这一列，合并情况照它右边一列。",
        "右边合并了几行，左边的序号就合并成几行：一块数据配一个号，不会错位。",
        "起始序号可以不是 1：填 2 就从 2 开始，中文数字和字母按同样的规则往下顺延。",
        "中文数字支持 1~9999，超出这个范围会退回阿拉伯数字。",
        "选错了列会自动拦下：右边一列是空的、或这一列本来就有长文字（如部门名），宏会提示改选。",
    ]
    en_tips = [
        "Pick the column that should hold the numbers (for example A2:A60); the numbers go there"
        " and the merges are read from the column on its right.",
        "A merged cell on the right spans several rows, so its number is merged just as tall:"
        " one block keeps one number.",
        "The start number can be anything: fill 2 and the run begins at 2; numerals and letters"
        " continue by the same rule.",
        "Chinese numerals cover 1 to 9999; beyond that the plain digits are used.",
        "A wrong pick is caught: when the right-hand column is empty or the picked one already"
        " holds long text, the macro asks you to pick again instead of overwriting data.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "range",
                "序号列区域（序号写在这一列）",
                "Number column (the numbers go here)",
                required=True,
                zh_hint="先在 Excel 里框选要放序号的空白列，如 A2:A60",
                en_hint="Select the empty column that should hold the numbers, e.g. A2:A60",
            ),
            VbaArg(
                "number_style",
                "序号样式",
                "Number style",
                kind="choice",
                radios=True,
                default="arabic",
                choices=[(key, _SERIAL_STYLE_ZH[key], label) for key, label in (
                    ("arabic", "Arabic digits (1, 2, 3 ...)"),
                    ("chinese", "Chinese numerals (一, 二, 三 ...)"),
                    ("upper", "Upper-case letters (A, B, C ...)"),
                    ("lower", "Lower-case letters (a, b, c ...)"),
                )],
                zh_hint="四种样式选一种，默认阿拉伯数字",
                en_hint="Pick one of the four styles; Arabic digits by default",
            ),
            VbaArg(
                "start_number",
                "起始序号",
                "Start number",
                default="1",
                required=True,
                zh_hint="想从几开始就填几，例如 2",
                en_hint="The first number in the run, e.g. 2",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        address = str(values.get("range", "")).strip().upper()
        if not address:
            errors.append("请先框选要放序号的那一列，如 A2:A60 / Pick the column that holds the numbers")
        elif not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 A2、A2:A60 或 A:A / Use A2, A2:A60 or A:A")
        else:
            letters = [
                re.fullmatch(r"\$?([A-Z]+)(?:\$?\d+)?", part)
                for part in address.split(":")
            ]
            if any(item is None for item in letters):
                errors.append("区域要带列，请写成 A2:A60 或 A:A / The range needs a column: A2:A60 or A:A")
            elif len({item.group(1) for item in letters if item is not None}) > 1:
                errors.append(
                    "请只框选一列，序号就写在这一列 / Pick a single column; the numbers go there"
                )
        style = str(values.get("number_style", "arabic")).strip() or "arabic"
        if style not in _SERIAL_STYLES:
            errors.append("序号样式只能是四种之一 / Unknown number style")
        start = str(values.get("start_number", "1")).strip() or "1"
        if not re.fullmatch(r"\d{1,4}", start) or int(start) < 1:
            errors.append("起始序号请填 1~9999 的整数 / Start number must be an integer from 1 to 9999")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        style = str(kwargs.get("number_style", "arabic")).strip() or "arabic"
        if style not in _SERIAL_STYLES:
            style = "arabic"
        start = str(kwargs.get("start_number", "1")).strip() or "1"
        start_number = int(start) if re.fullmatch(r"\d{1,4}", start) and int(start) >= 1 else 1
        body = rf'''Public Sub Clara_SerialNumbers()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim target As Range
    Dim block As Range
    Dim anchorCell As Range
    Dim scan As Range
    Dim sourceName As String
    Dim address As String
    Dim message As String
    Dim style As String
    Dim numberColumn As Long
    Dim dataColumn As Long
    Dim firstRow As Long
    Dim lastRow As Long
    Dim currentRow As Long
    Dim mergeEnd As Long
    Dim span As Long
    Dim counter As Long
    Dim written As Long
    Dim mergedCount As Long
    Dim hasRight As Boolean
    Dim wrongColumn As Boolean
    Dim oldCalc As Long

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    style = {vba_literal(style)}
    counter = {start_number}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set ws = wb.ActiveSheet
        If ws Is Nothing Then
            Err.Raise vbObjectError + 700, "Clara_SerialNumbers", "No active worksheet"
        End If
        If Not ws.Parent Is wb Then
            Err.Raise vbObjectError + 701, "Clara_SerialNumbers", _
                "The active sheet belongs to another workbook; open the workbook you want to number"
        End If
    Else
        Set ws = wb.Worksheets(sourceName)
    End If
    If ws.ProtectContents Then
        Err.Raise vbObjectError + 702, "Clara_SerialNumbers", "Worksheet is protected: " & ws.Name
    End If

    Set target = ws.Range(address)
    Set target = Application.Intersect(target, ws.UsedRange)
    If target Is Nothing Then GoTo Done
    numberColumn = target.Column
    dataColumn = numberColumn + 1
    firstRow = target.Row
    lastRow = target.Row + target.Rows.Count - 1

    ' The picked column is the number column, so it must sit left of real data.
    ' Without data on its right the pick is almost certainly a whole other column.
    hasRight = False
    wrongColumn = False
    For Each scan In target.Cells
        If scan.Column < ws.Columns.Count Then
            If Not IsEmpty(ws.Cells(scan.Row, scan.Column + 1).Value) Then hasRight = True
        End If
        If Not IsEmpty(scan.Value) Then
            If Not IsNumeric(scan.Value) Then
                If Len(CStr(scan.Value)) > 4 Then wrongColumn = True
            End If
        End If
    Next scan
    If Not hasRight Then
        Err.Raise vbObjectError + 703, "Clara_SerialNumbers", _
            "选错列了：右边一列是空的。序号写在你选中的这一列，请改选数据左边那一列 / " & _
            "The column right of the pick is empty: pick the column just left of your data"
    End If
    If wrongColumn Then
        Err.Raise vbObjectError + 704, "Clara_SerialNumbers", _
            "选错列了：这一列本来就有文字，序号会把它覆盖，请改选左边空白列 / " & _
            "The picked column already holds text: pick the empty column to its left"
    End If

    currentRow = firstRow
    Do While currentRow <= lastRow
        span = 1
        If dataColumn <= ws.Columns.Count Then
            Set anchorCell = ws.Cells(currentRow, dataColumn)
            If anchorCell.MergeCells Then
                mergeEnd = anchorCell.MergeArea.Row + anchorCell.MergeArea.Rows.Count - 1
                If mergeEnd > lastRow Then mergeEnd = lastRow
                span = mergeEnd - currentRow + 1
            End If
        End If
        Set block = ws.Range(ws.Cells(currentRow, numberColumn), _
                             ws.Cells(currentRow + span - 1, numberColumn))
        If block.MergeCells Then block.UnMerge
        If style = "arabic" Then
            block.NumberFormat = "General"
            block.Value = counter
        Else
            block.NumberFormat = "@"
            block.Value = ClaraSerialText(counter, style)
        End If
        If span > 1 Then
            block.Merge
            block.HorizontalAlignment = xlCenter
            block.VerticalAlignment = xlCenter
            mergedCount = mergedCount + 1
        End If
        counter = counter + 1
        written = written + 1
        currentRow = currentRow + span
    Loop

Done:
    Application.StatusBar = "ClaraEasyExcel: wrote " & CStr(written) & " number(s) and merged " & _
        CStr(mergedCount) & " block(s) in " & ws.Name
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 709, "Clara_SerialNumbers", message
End Sub

Private Function ClaraSerialText(ByVal number As Long, ByVal style As String) As String
    Select Case LCase$(style)
    Case "chinese"
        ClaraSerialText = ClaraChineseNumber(number)
    Case "upper"
        ClaraSerialText = ClaraLetterNumber(number, True)
    Case "lower"
        ClaraSerialText = ClaraLetterNumber(number, False)
    Case Else
        ClaraSerialText = CStr(number)
    End Select
End Function

Private Function ClaraLetterNumber(ByVal number As Long, ByVal upperCase As Boolean) As String
    Dim text As String
    Dim rest As Long

    rest = number
    If rest < 1 Then
        ClaraLetterNumber = CStr(number)
        Exit Function
    End If
    Do While rest > 0
        text = Chr$(65 + ((rest - 1) Mod 26)) & text
        rest = (rest - 1) \ 26
    Loop
    If upperCase Then
        ClaraLetterNumber = text
    Else
        ClaraLetterNumber = LCase$(text)
    End If
End Function

Private Function ClaraChineseNumber(ByVal number As Long) As String
    Dim digits As Variant
    Dim units As Variant
    Dim text As String
    Dim rest As Long
    Dim place As Long
    Dim unitIndex As Long
    Dim digit As Long
    Dim pendingZero As Boolean

    If number < 1 Or number > 9999 Then
        ClaraChineseNumber = CStr(number)
        Exit Function
    End If
    digits = Array("零", "一", "二", "三", "四", "五", "六", "七", "八", "九")
    units = Array("", "十", "百", "千")
    rest = number
    place = 1000
    unitIndex = 3
    Do While place >= 1
        digit = (rest \ place) Mod 10
        If digit = 0 Then
            If Len(text) > 0 Then pendingZero = True
        Else
            If pendingZero Then
                text = text & "零"
                pendingZero = False
            End If
            text = text & digits(digit) & units(unitIndex)
        End If
        place = place \ 10
        unitIndex = unitIndex - 1
    Loop
    If Left$(text, 2) = "一十" Then text = Mid$(text, 2)
    ClaraChineseNumber = text
End Function'''
        return module_code(
            subtitle_zh=(
                f"在 {address or '所选列'} 写序号（{_SERIAL_STYLE_ZH[style]}，从 {start_number} 起）"
            ),
            subtitle_en=(
                f"Number {address or 'the picked column'} from {start_number} in style {style}"
            ),
            procedure="Clara_SerialNumbers",
            body=body,
        )


_AMOUNT_OUTPUT = ("below", "replace")


@register("AmountWords")
class AmountWords(VbaTemplate):
    name = "AmountWords"
    level = "simple"
    popularity = 85
    zh_title = "财务：钱数大写"
    en_title = "Amount in financial words"
    zh_desc = (
        "把选中的钱数翻译成财务大写：235.67 → 贰佰叁拾伍元陆角柒分。"
        "大写可以写在原格下方的单元格，也可以直接替换原格；缺角、缺分、整数会按财务规则补「零」和「整」。"
    )
    en_desc = (
        "Turns the selected amounts into financial wording: 235.67 → 贰佰叁拾伍元陆角柒分. "
        "The wording can go into the cell below or replace the original; missing jiao/fen and whole "
        "amounts are filled in with 零 and 整 the way bookkeeping expects."
    )
    zh_tips = [
        "先框选钱数单元格（如 D2:D20），每一块都会被翻译；非数字格子自动跳过。",
        "「在下方单元格生成大写」保留原数字，大写写在它下面一行；原格是合并单元格时写在整块下方。",
        "金额在列里连着排时，下方就是下一笔钱数，大写会把它盖住——这种场合请改用「直接大写」，或只选单个钱数格。",
        "「在当前单元格直接大写」会把原格换成文字，原公式也会被结果值取代，请先备份。",
        "支持负数（前面加「负」）与角分缺位：0.67 写成「陆角柒分」，2.30 写成「贰元叁角」，2.00 写成「贰元整」。",
    ]
    en_tips = [
        "Pick the amount cells first (for example D2:D20); every one is translated and"
        " non-numeric cells are skipped.",
        "With “below”, the number stays and the wording goes one row down; a merged cell puts it"
        " under the whole block.",
        "Amounts stacked in one column would have their wording overwrite the next amount —"
        " use “replace”, or pick a single amount cell, in that case.",
        "With “replace”, the cell itself becomes text, so a formula there is replaced by its value —"
        " take a backup first.",
        "Negatives get a 负 prefix; missing jiao/fen follow bookkeeping rules: 0.67 → 陆角柒分,"
        " 2.30 → 贰元叁角, 2.00 → 贰元整.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "range",
                "钱数区域",
                "Amount range",
                required=True,
                zh_hint="先在 Excel 里框选钱数单元格，如 D2:D20",
                en_hint="Select the amount cells in Excel, e.g. D2:D20",
            ),
            VbaArg(
                "output",
                "大写写在哪里",
                "Where the words go",
                kind="choice",
                radios=True,
                default="below",
                choices=[
                    ("below", "在下方单元格生成大写", "Write the words in the cell below"),
                    ("replace", "在当前单元格直接大写", "Replace the cell with the words"),
                ],
                zh_hint="默认写在下方，原数字保留",
                en_hint="Below by default; the original number stays",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        address = str(values.get("range", "")).strip()
        if not address:
            errors.append("请先框选钱数单元格，如 D2:D20 / Pick the amount cells, e.g. D2:D20")
        elif not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 D2、D2:D20 或 D:D / Use D2, D2:D20 or D:D")
        output = str(values.get("output", "below")).strip() or "below"
        if output not in _AMOUNT_OUTPUT:
            errors.append("输出方式只能是下方单元格或当前单元格 / Unknown output choice")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        output = str(kwargs.get("output", "below")).strip() or "below"
        if output not in _AMOUNT_OUTPUT:
            output = "below"
        body = rf'''Public Sub Clara_AmountWords()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim target As Range
    Dim cell As Range
    Dim block As Range
    Dim sourceName As String
    Dim address As String
    Dim message As String
    Dim mode As String
    Dim words As String
    Dim amount As Double
    Dim written As Long
    Dim skipped As Long
    Dim useCell As Boolean
    Dim data As Variant
    Dim firstRow As Long
    Dim firstColumn As Long
    Dim rowCount As Long
    Dim colCount As Long
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim oldCalc As Long

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    mode = {vba_literal(output)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set ws = wb.ActiveSheet
        If ws Is Nothing Then
            Err.Raise vbObjectError + 710, "Clara_AmountWords", "No active worksheet"
        End If
        If Not ws.Parent Is wb Then
            Err.Raise vbObjectError + 711, "Clara_AmountWords", _
                "The active sheet belongs to another workbook; open the workbook you want to convert"
        End If
    Else
        Set ws = wb.Worksheets(sourceName)
    End If
    If ws.ProtectContents Then
        Err.Raise vbObjectError + 712, "Clara_AmountWords", "Worksheet is protected: " & ws.Name
    End If

    Set target = ws.Range(address)
    Set target = Application.Intersect(target, ws.UsedRange)
    If target Is Nothing Then GoTo Done

    ' Read every amount first: in "below" mode the words land inside the picked
    ' area, and a half-written range would otherwise feed text back into the loop.
    data = target.Value
    ' A single picked cell returns a scalar, not an array; wrap it so the loop
    ' below still has data(row, col) to read.
    If Not IsArray(data) Then
        ReDim data(1 To 1, 1 To 1)
        data(1, 1) = target.Value
    End If
    firstRow = target.Row
    firstColumn = target.Column
    rowCount = target.Rows.Count
    colCount = target.Columns.Count

    For rowIndex = 1 To rowCount
        For colIndex = 1 To colCount
            Set cell = ws.Cells(firstRow + rowIndex - 1, firstColumn + colIndex - 1)
            useCell = True
            If cell.MergeCells Then
                If StrComp(cell.Address, cell.MergeArea.Cells(1, 1).Address, vbTextCompare) <> 0 Then
                    useCell = False
                End If
            End If
            If useCell Then
                If Not IsNumeric(data(rowIndex, colIndex)) Then useCell = False
            End If
            If useCell Then
                amount = CDbl(data(rowIndex, colIndex))
                words = ClaraAmountWords(amount)
                If mode = "replace" Then
                    If cell.MergeCells Then
                        Set block = cell.MergeArea
                    Else
                        Set block = cell
                    End If
                Else
                    If cell.MergeCells Then
                        Set block = ws.Cells(cell.MergeArea.Row + cell.MergeArea.Rows.Count, cell.Column)
                    Else
                        Set block = ws.Cells(cell.Row + 1, cell.Column)
                    End If
                    If block.MergeCells Then Set block = block.MergeArea.Cells(1, 1)
                End If
                block.NumberFormat = "@"
                block.Value = words
                written = written + 1
            Else
                skipped = skipped + 1
            End If
        Next colIndex
    Next rowIndex

Done:
    Application.StatusBar = "ClaraEasyExcel: wrote " & CStr(written) & " amount word(s), skipped " & _
        CStr(skipped) & " cell(s) in " & ws.Name
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 719, "Clara_AmountWords", message
End Sub

Private Function ClaraAmountWords(ByVal amount As Double) As String
    Dim negative As Boolean
    Dim cents As Double
    Dim yuan As Double
    Dim jiao As Long
    Dim fen As Long
    Dim text As String

    If amount < 0 Then
        negative = True
        amount = -amount
    End If
    cents = Int(amount * 100 + 0.5)
    If cents < 1 Then
        ClaraAmountWords = "零元整"
        Exit Function
    End If
    yuan = Int(cents / 100)
    jiao = CLng(Int((cents - yuan * 100) / 10))
    fen = CLng(cents - yuan * 100 - jiao * 10)

    text = ClaraYuanWords(yuan) & "元"
    If jiao = 0 And fen = 0 Then
        text = text & "整"
    ElseIf jiao = 0 Then
        text = text & "零" & ClaraDigitWords(fen) & "分"
    ElseIf fen = 0 Then
        text = text & ClaraDigitWords(jiao) & "角"
    Else
        text = text & ClaraDigitWords(jiao) & "角" & ClaraDigitWords(fen) & "分"
    End If
    If yuan = 0 Then text = Mid$(text, 3)
    If negative Then
        ClaraAmountWords = "负" & text
    Else
        ClaraAmountWords = text
    End If
End Function

Private Function ClaraDigitWords(ByVal digit As Long) As String
    Dim words As Variant

    words = Array("零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖")
    If digit < 0 Or digit > 9 Then
        ClaraDigitWords = CStr(digit)
    Else
        ClaraDigitWords = words(digit)
    End If
End Function

Private Function ClaraGroupWords(ByVal group As Long) As String
    Dim units As Variant
    Dim text As String
    Dim rest As Long
    Dim place As Long
    Dim unitIndex As Long
    Dim digit As Long
    Dim pendingZero As Boolean

    units = Array("", "拾", "佰", "仟")
    rest = group
    place = 1000
    unitIndex = 3
    Do While place >= 1
        digit = (rest \ place) Mod 10
        If digit = 0 Then
            If Len(text) > 0 Then pendingZero = True
        Else
            If pendingZero Then
                text = text & "零"
                pendingZero = False
            End If
            text = text & ClaraDigitWords(digit) & units(unitIndex)
        End If
        place = place \ 10
        unitIndex = unitIndex - 1
    Loop
    ClaraGroupWords = text
End Function

Private Function ClaraYuanWords(ByVal yuan As Double) As String
    Dim total As Double
    Dim yi As Double
    Dim wan As Long
    Dim ge As Long
    Dim text As String

    total = Int(yuan)
    If total < 1 Then
        ClaraYuanWords = "零"
        Exit Function
    End If
    If total >= 1000000000000# Then
        ClaraYuanWords = Format$(total, "0")
        Exit Function
    End If
    yi = Int(total / 100000000)
    wan = CLng(Int((total - yi * 100000000) / 10000))
    ge = CLng(total - yi * 100000000 - wan * 10000)

    text = vbNullString
    If yi > 0 Then
        text = ClaraGroupWords(CLng(yi)) & "亿"
        If wan > 0 And wan < 1000 Then
            text = text & "零"
        ElseIf wan = 0 And ge > 0 Then
            text = text & "零"
        End If
    End If
    If wan > 0 Then
        text = text & ClaraGroupWords(wan) & "万"
        If ge > 0 And ge < 1000 Then
            text = text & "零"
        End If
    End If
    If ge > 0 Then text = text & ClaraGroupWords(ge)
    ClaraYuanWords = text
End Function'''
        mode_zh = {"below": "下方单元格", "replace": "当前单元格"}[output]
        mode_en = {"below": "the cell below", "replace": "the same cell"}[output]
        return module_code(
            subtitle_zh=f"钱数转财务大写，写入{mode_zh}：{address or '所选区域'}",
            subtitle_en=f"Amounts to financial words, written into {mode_en}: {address or 'the selection'}",
            procedure="Clara_AmountWords",
            body=body,
        )


_FUZZ_SCOPE = ("selection", "sheet", "workbook")

_FUZZ_CONSISTENCY = ("random", "paired")


@register("FuzzData")
class FuzzData(VbaTemplate):
    name = "FuzzData"
    level = "intermediate"
    popularity = 600
    zh_title = "数据随机模糊"
    en_title = "Scramble data into look-alike values"
    zh_desc = (
        "把真实数据换成「长得像、内容全不同」的假数据：9887 → 8652、张三 → 李强、"
        "计算机学院 → 计算数据学院、山东农业大学 → 广州职业技术大学。"
        "范围可选框选区域、整个工作表或整个文件，还能让相同内容换成同一份假数据。"
    )
    en_desc = (
        "Replaces real data with look-alike fakes: 9887 becomes 8652, 张三 becomes 李强, "
        "计算机学院 becomes 计算数据学院, 山东农业大学 becomes 广州职业技术大学. "
        "Scope can be the picked range, one worksheet or the whole file, and identical values"
        " can be scrambled into the same fake."
    )
    zh_tips = [
        "先保存一份副本再跑：换成假数据后无法从结果反推原值（旁边有「撤销运行」可以还原）。",
        "机构名保留后缀、换掉主体：大学/学院/公司/银行/医院换成「城市 + 行业 + 类型」的另一种名字。",
        "2~3 个汉字且首字是常见姓氏时按人名处理（张三 → 李强）；其他文字逐字替换，数字与字母原样保留。",
        "选「相同单元格处理成同样数据」时，同一个「计算机学院」在整张表里都会换成同一个新名字，方便做关联分析。",
        "公式单元格不处理：公式照常计算，把它引用的假数据算成结果。",
    ]
    en_tips = [
        "Keep a copy before running: the fake values cannot be turned back (Undo run restores it).",
        "Institution names keep their suffix and swap the body: a university, company, bank or"
        " hospital becomes another city + industry + type.",
        "Two or three Chinese characters starting with a common surname are treated as a person"
        " (张三 → 李强); other text is replaced character by character, digits and letters stay.",
        "With identical-to-same consistency, every 计算机学院 on the sheet becomes the same new"
        " name, so joins still line up.",
        "Formula cells are skipped: the formulas recalculate over the faked data.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表；处理整个文件时忽略此项",
                en_hint="Blank = the active worksheet; ignored when the whole file is scrambled",
            ),
            VbaArg(
                "range",
                "处理区域",
                "Range",
                zh_hint="选「用户选择区域」时先在 Excel 里框选，如 A2:F200",
                en_hint="Pick it in Excel when the scope is a selection, e.g. A2:F200",
            ),
            VbaArg(
                "scope",
                "处理范围",
                "Scope",
                kind="choice",
                radios=True,
                default="selection",
                choices=[
                    ("selection", "用户选择区域", "The selected range"),
                    ("sheet", "整个工作表", "The whole worksheet"),
                    ("workbook", "整个 EXCEL 文件（所有工作表）", "The whole file (every worksheet)"),
                ],
                zh_hint="默认只处理框选的区域",
                en_hint="Only the picked range by default",
            ),
            VbaArg(
                "consistency",
                "模糊方式",
                "Scrambling",
                kind="choice",
                radios=True,
                default="random",
                choices=[
                    ("random", "全部随机模糊（每格各随机）", "Everything at random, cell by cell"),
                    ("paired", "相同单元格处理成同样数据", "Identical values become the same fake"),
                ],
                zh_hint="想要「同一家公司还是同一家公司」就选第二项",
                en_hint="Pick the second one to keep equal values equal",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        scope = str(values.get("scope", "selection")).strip() or "selection"
        if scope not in _FUZZ_SCOPE:
            errors.append("处理范围只能是选区、工作表或整个文件 / Unknown scope")
        address = str(values.get("range", "")).strip()
        if scope == "selection" and not address:
            errors.append("选「用户选择区域」时请先框选区域 / Pick a range for the selection scope")
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 A1、A2:F200 或 J:J / Use A1, A2:F200 or J:J")
        consistency = str(values.get("consistency", "random")).strip() or "random"
        if consistency not in _FUZZ_CONSISTENCY:
            errors.append("模糊方式只能是全部随机或相同同值 / Unknown scrambling choice")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        scope = str(kwargs.get("scope", "selection")).strip() or "selection"
        if scope not in _FUZZ_SCOPE:
            scope = "selection"
        consistency = str(kwargs.get("consistency", "random")).strip() or "random"
        if consistency not in _FUZZ_CONSISTENCY:
            consistency = "random"
        body = rf'''Private gMode As String
Private gCache As Object
Private gWritten As Long
Private gSkipped As Long

Public Sub Clara_FuzzData()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim sheetItem As Variant
    Dim target As Range
    Dim sourceName As String
    Dim address As String
    Dim message As String
    Dim scope As String
    Dim sheetCount As Long
    Dim oldCalc As Long

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    scope = {vba_literal(scope)}
    gMode = {vba_literal(consistency)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Set gCache = CreateObject("Scripting.Dictionary")
    Randomize

    Set wb = ThisWorkbook
    If scope = "workbook" Then
        For Each sheetItem In wb.Worksheets
            If TypeName(sheetItem) = "Worksheet" Then
                Set ws = sheetItem
                ClaraFuzzSheet ws, ws.UsedRange
                sheetCount = sheetCount + 1
            End If
        Next sheetItem
    Else
        If Len(sourceName) = 0 Then
            Set ws = wb.ActiveSheet
            If ws Is Nothing Then
                Err.Raise vbObjectError + 720, "Clara_FuzzData", "No active worksheet"
            End If
            If Not ws.Parent Is wb Then
                Err.Raise vbObjectError + 721, "Clara_FuzzData", _
                    "The active sheet belongs to another workbook; open the workbook you want to scramble"
            End If
        Else
            Set ws = wb.Worksheets(sourceName)
        End If
        If ws.ProtectContents Then
            Err.Raise vbObjectError + 722, "Clara_FuzzData", "Worksheet is protected: " & ws.Name
        End If
        If scope = "sheet" Then
            ClaraFuzzSheet ws, ws.UsedRange
        Else
            If Len(address) = 0 Then
                Err.Raise vbObjectError + 723, "Clara_FuzzData", _
                    "Pick a range first, or choose the whole worksheet or file"
            End If
            Set target = Application.Intersect(ws.Range(address), ws.UsedRange)
            If Not target Is Nothing Then ClaraFuzzSheet ws, target
        End If
        sheetCount = 1
    End If

Done:
    Application.StatusBar = "ClaraEasyExcel: scrambled " & CStr(gWritten) & " cell(s), skipped " & _
        CStr(gSkipped) & " in " & CStr(sheetCount) & " sheet(s)"
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 729, "Clara_FuzzData", message
End Sub

Private Sub ClaraFuzzSheet(ByVal ws As Worksheet, ByVal target As Range)
    Dim data As Variant
    Dim firstRow As Long
    Dim firstColumn As Long
    Dim rowCount As Long
    Dim colCount As Long
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim cell As Range
    Dim replacement As Variant
    Dim packed As Boolean

    If target Is Nothing Then Exit Sub
    data = target.Value
    packed = IsArray(data)
    firstRow = target.Row
    firstColumn = target.Column
    rowCount = target.Rows.Count
    colCount = target.Columns.Count

    For rowIndex = 1 To rowCount
        For colIndex = 1 To colCount
            Set cell = ws.Cells(firstRow + rowIndex - 1, firstColumn + colIndex - 1)
            If cell.HasFormula Then
                gSkipped = gSkipped + 1
            ElseIf ClaraIsMergedTail(cell) Then
                gSkipped = gSkipped + 1
            Else
                If packed Then
                    replacement = ClaraFuzzPair(data(rowIndex, colIndex))
                Else
                    replacement = ClaraFuzzPair(data)
                End If
                If IsEmpty(replacement) Then
                    gSkipped = gSkipped + 1
                Else
                    cell.Value = replacement
                    gWritten = gWritten + 1
                End If
            End If
        Next colIndex
    Next rowIndex
End Sub

Private Function ClaraIsMergedTail(ByVal cell As Range) As Boolean
    ClaraIsMergedTail = False
    If cell.MergeCells Then
        If StrComp(cell.Address, cell.MergeArea.Cells(1, 1).Address, vbTextCompare) <> 0 Then
            ClaraIsMergedTail = True
        End If
    End If
End Function

Private Function ClaraFuzzPair(ByVal value As Variant) As Variant
    Dim key As String

    ClaraFuzzPair = Empty
    If IsEmpty(value) Then Exit Function
    If IsError(value) Then Exit Function
    If gMode <> "paired" Then
        ClaraFuzzPair = ClaraFuzzValue(value)
        Exit Function
    End If
    key = TypeName(value) & "|" & CStr(value)
    If gCache.Exists(key) Then
        ClaraFuzzPair = gCache(key)
    Else
        ClaraFuzzPair = ClaraFuzzValue(value)
        gCache.Add key, ClaraFuzzPair
    End If
End Function

Private Function ClaraFuzzValue(ByVal value As Variant) As Variant
    ClaraFuzzValue = Empty
    If IsEmpty(value) Then Exit Function
    If IsError(value) Then Exit Function
    If VarType(value) = vbDate Then
        ClaraFuzzValue = DateAdd("d", ClaraRandomBetween(1, 180) * ClaraSign(), CDate(value))
    ElseIf IsNumeric(value) Then
        ClaraFuzzValue = ClaraFuzzNumber(CDbl(value))
    Else
        ClaraFuzzValue = ClaraFuzzText(CStr(value))
    End If
End Function

Private Function ClaraSign() As Long
    If Rnd() < 0.5 Then
        ClaraSign = -1
    Else
        ClaraSign = 1
    End If
End Function

Private Function ClaraRandomBetween(ByVal low As Long, ByVal high As Long) As Long
    If high <= low Then
        ClaraRandomBetween = low
    Else
        ClaraRandomBetween = low + Int(Rnd() * (high - low + 1))
    End If
End Function

Private Function ClaraFuzzNumber(ByVal value As Double) As Double
    Dim negative As Boolean
    Dim whole As Double
    Dim fraction As Double
    Dim wholeText As String
    Dim fractionText As String
    Dim result As String
    Dim fracResult As String
    Dim changed As Boolean
    Dim digit As Long
    Dim i As Long

    negative = value < 0
    value = Abs(value)
    whole = Int(value)
    ' 58.9 - 58 is 0.900000000000006 in binary floating point; round it or the
    ' fraction would be scrambled into fifteen digits.
    fraction = Round(value - whole, 10)
    wholeText = Format$(whole, "0")
    result = vbNullString
    changed = False
    For i = 1 To Len(wholeText)
        digit = ClaraRandomBetween(0, 9)
        If i = 1 And digit = 0 Then digit = ClaraRandomBetween(1, 9)
        If Mid$(wholeText, i, 1) <> CStr(digit) Then changed = True
        result = result & CStr(digit)
    Next i
    If Not changed Then
        If Len(result) > 0 Then
            digit = (CLng(Mid$(result, Len(result), 1)) + 1) Mod 10
            result = Left$(result, Len(result) - 1) & CStr(digit)
            If Len(result) = 1 And Left$(result, 1) = "0" Then result = "7"
        End If
    End If
    fracResult = vbNullString
    If fraction > 0 Then
        fractionText = Replace$(Mid$(CStr(fraction), 3), ",", ".")
        For i = 1 To Len(fractionText)
            fracResult = fracResult & CStr(ClaraRandomBetween(0, 9))
        Next i
    End If
    If Len(fracResult) > 0 Then
        ClaraFuzzNumber = CDbl(result & "." & fracResult)
    Else
        ClaraFuzzNumber = CDbl(result)
    End If
    If negative Then ClaraFuzzNumber = -ClaraFuzzNumber
End Function

Private Function ClaraFuzzText(ByVal text As String) As String
    Dim suffix As String
    Dim core As String
    Dim result As String
    Dim guard As Long

    result = text
    If Len(text) = 0 Then
        ClaraFuzzText = text
        Exit Function
    End If
    If ClaraIsDigits(text) Then
        ClaraFuzzText = ClaraFuzzDigits(text)
        Exit Function
    End If
    suffix = ClaraFuzzSuffix(text)
    If Len(suffix) > 0 Then
        core = Left$(text, Len(text) - Len(suffix))
        If Len(core) > 0 Then
            ClaraFuzzText = ClaraInstitution(core, suffix)
            Exit Function
        End If
    End If
    If ClaraIsPersonName(text) Then
        guard = 0
        Do While result = text And guard < 20
            guard = guard + 1
            result = ClaraSurname() & ClaraGivenName(Len(text) - 1)
        Loop
        ClaraFuzzText = result
        Exit Function
    End If
    result = vbNullString
    For guard = 1 To Len(text)
        If ClaraIsHanzi(Mid$(text, guard, 1)) Then
            result = result & ClaraRandomHanziChar()
        Else
            result = result & Mid$(text, guard, 1)
        End If
    Next guard
    guard = 0
    Do While result = text And Len(result) > 0 And guard < 20
        guard = guard + 1
        result = Left$(result, Len(result) - 1) & ClaraRandomHanziChar()
    Loop
    ClaraFuzzText = result
End Function

Private Function ClaraIsDigits(ByVal text As String) As Boolean
    Dim i As Long

    ClaraIsDigits = False
    If Len(text) < 2 Then Exit Function
    For i = 1 To Len(text)
        If Mid$(text, i, 1) < "0" Or Mid$(text, i, 1) > "9" Then Exit Function
    Next i
    ClaraIsDigits = True
End Function

Private Function ClaraFuzzDigits(ByVal text As String) As String
    Dim result As String
    Dim digit As Long
    Dim i As Long

    result = vbNullString
    For i = 1 To Len(text)
        digit = ClaraRandomBetween(0, 9)
        If i = 1 And digit = 0 Then digit = ClaraRandomBetween(1, 9)
        result = result & CStr(digit)
    Next i
    If result = text Then
        digit = (CLng(Mid$(result, Len(result), 1)) + 1) Mod 10
        result = Left$(result, Len(result) - 1) & CStr(digit)
        If Left$(result, 1) = "0" Then result = "6" & Mid$(result, 2)
    End If
    ClaraFuzzDigits = result
End Function

Private Function ClaraFuzzSuffix(ByVal text As String) As String
    Dim pool As Variant
    Dim item As Variant
    Dim best As String

    pool = Array("股份有限公司", "有限责任公司", "有限公司", "分公司", "研究院", "研究所", _
                 "事务所", "大学", "学院", "中学", "小学", "学校", "医院", "银行", "支行", _
                 "分行", "集团", "公司", "中心", "超市", "酒店", "工厂", "商店", "餐厅")
    best = vbNullString
    For Each item In pool
        If Len(text) > Len(CStr(item)) Then
            If Right$(text, Len(CStr(item))) = CStr(item) Then
                If Len(CStr(item)) > Len(best) Then best = CStr(item)
            End If
        End If
    Next item
    ClaraFuzzSuffix = best
End Function

Private Function ClaraInstitution(ByVal core As String, ByVal suffix As String) As String
    Dim city As String
    Dim field As String
    Dim brand As String
    Dim kind As String

    city = ClaraPick(Array("北京", "上海", "广州", "深圳", "杭州", "南京", "武汉", "成都", _
                           "西安", "重庆", "苏州", "天津", "青岛", "长沙", "郑州", "济南", _
                           "合肥", "福州", "厦门", "大连", "沈阳", "昆明", "南昌", "太原"))
    field = ClaraPick(Array("理工", "科技", "师范", "财经", "医科", "农业", "交通", "建筑", _
                            "电子", "政法", "艺术", "体育", "化工", "纺织", "海事", "邮电", _
                            "旅游", "外语", "信息", "工业"))
    brand = ClaraPick(Array("华信", "恒通", "金桥", "瑞达", "联合", "远东", "中盛", "天成", _
                            "宏图", "新元", "广联", "博远", "安泰", "振华", "嘉禾", "正泰", _
                            "鼎盛", "汇通", "利民", "启明"))
    If suffix = "大学" Or suffix = "学院" Or suffix = "研究院" Or suffix = "研究所" Then
        kind = ClaraPick(Array("职业技术", "应用技术", "工程", "信息", "管理", "商贸"))
        ClaraInstitution = city & field & kind & suffix
    ElseIf suffix = "股份有限公司" Or suffix = "有限责任公司" Or suffix = "有限公司" _
        Or suffix = "公司" Or suffix = "集团" Or suffix = "分公司" Or suffix = "事务所" Then
        ClaraInstitution = city & brand & field & suffix
    Else
        ClaraInstitution = city & brand & suffix
    End If
End Function

Private Function ClaraPick(ByVal pool As Variant) As String
    ClaraPick = CStr(pool(ClaraRandomBetween(0, UBound(pool))))
End Function

Private Function ClaraIsHanzi(ByVal ch As String) As Boolean
    Dim code As Long

    ClaraIsHanzi = False
    If Len(ch) = 0 Then Exit Function
    code = AscW(ch)
    If code < 0 Then code = code + 65536
    If code >= 19968 And code <= 40959 Then ClaraIsHanzi = True
End Function

Private Function ClaraIsPersonName(ByVal text As String) As Boolean
    Dim pool As String
    Dim i As Long

    ClaraIsPersonName = False
    If Len(text) < 2 Or Len(text) > 3 Then Exit Function
    For i = 1 To Len(text)
        If Not ClaraIsHanzi(Mid$(text, i, 1)) Then Exit Function
    Next i
    pool = "王李张刘陈杨赵黄周吴徐孙胡朱高林何郭马罗梁宋郑谢韩唐冯于董萧程" & _
           "曹袁邓许傅沈曾彭吕苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田"
    If InStr(pool, Left$(text, 1)) > 0 Then ClaraIsPersonName = True
End Function

Private Function ClaraSurname() As String
    Dim pool As String

    pool = "王李张刘陈杨赵黄周吴徐孙胡朱高林何郭马罗梁宋郑谢韩唐冯于董萧程" & _
           "曹袁邓许傅沈曾彭吕苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田"
    ClaraSurname = Mid$(pool, ClaraRandomBetween(1, Len(pool)), 1)
End Function

Private Function ClaraGivenName(ByVal count As Long) As String
    Dim pool As String
    Dim i As Long
    Dim result As String

    pool = "伟芳娜敏静强磊军洋勇艳杰娟涛明超秀霞平刚英华玉兰春梅鹏辉红玲斌宁鹏飞宇轩子墨浩然欣怡雨欣嘉豪思远"
    result = vbNullString
    If count < 1 Then count = 1
    For i = 1 To count
        result = result & Mid$(pool, ClaraRandomBetween(1, Len(pool)), 1)
    Next i
    ClaraGivenName = result
End Function

Private Function ClaraRandomHanziChar() As String
    Dim pool As String

    pool = "天地人和正大光明网络科技数据信息文化教育经济发展建设管理服务系统工程贸易实业" & _
           "咨询设计传媒生物医药环保能源材料机械电子航空海洋商贸物流仓储制造精密智能创优" & _
           "品质恒信通达东方南山北国新城"
    ClaraRandomHanziChar = Mid$(pool, ClaraRandomBetween(1, Len(pool)), 1)
End Function'''
        scope_zh = {
            "selection": "所选区域",
            "sheet": "整张工作表",
            "workbook": "整个文件",
        }[scope]
        mode_zh = {"random": "全部随机", "paired": "相同值同结果"}[consistency]
        scope_en = {
            "selection": "the picked range",
            "sheet": "the whole worksheet",
            "workbook": "every worksheet in the file",
        }[scope]
        mode_en = {"random": "everything at random", "paired": "identical values kept identical"}[
            consistency
        ]
        return module_code(
            subtitle_zh=f"数据随机模糊：{scope_zh}（{mode_zh}）",
            subtitle_en=f"Scramble data in {scope_en} ({mode_en})",
            procedure="Clara_FuzzData",
            body=body,
        )


_MASK_SCOPE = ("selection", "sheet", "workbook")

_MASK_RULES = ("auto", "name", "phone", "idcard", "bank", "email")


@register("MaskFields")
class MaskFields(VbaTemplate):
    name = "MaskFields"
    level = "intermediate"
    popularity = 601
    zh_title = "字段打码"
    en_title = "Mask names, phones and ID numbers"
    zh_desc = (
        "敏感字段外发前打上星号：姓名只留首字（张三 → 张*）、手机号留前 3 后 4（138****8888）、"
        "身份证留前 4 后 4（1101**********1234）、银行卡只留后 4（***************1234）、"
        "邮箱只留首字母和域名（z***@qq.com）。范围可选框选区域、整个工作表或整个文件，"
        "打码结果按文本写入，手机号与身份证不会变成科学计数法。"
    )
    en_desc = (
        "Masks the sensitive fields of a roster before it leaves the office: a name keeps its"
        " first character (张三 → 张*), a phone keeps the first three and last four digits"
        " (138****8888), an ID card keeps four and four (1101**********1234), a bank card keeps"
        " only the last four (***************1234) and an e-mail keeps its first letter and domain"
        " (z***@qq.com). Scope can be the picked range, one worksheet or the whole file."
    )
    zh_tips = [
        "先保存一份副本再跑：打码会直接改掉原格内容（旁边有「撤销运行」可以还原）。",
        "「自动识别」按内容判断：11 位且 1 开头的当手机号，15/18 位当身份证，12~19 位当银行卡，"
        "带 @ 当邮箱，其余文本按姓名规则处理。",
        "身份证、银行卡请按文本存放：Excel 一旦把它存成数字，超过 15 位已经丢精度、读回来是科学计数法，"
        "这类格子会被跳过。",
        "打码结果以文本写入，并先把单元格设成文本格式，手机号、身份证不会显示成 1.38E+10；"
        "列宽和其它格式保持不变。",
        "公式单元格不处理：公式照常计算，它引用的单元格打完码后结果跟着变；合并块只写左上角那一格。",
    ]
    en_tips = [
        "Keep a copy before running: masking overwrites the original cells (Undo run restores it).",
        "Automatic detection reads the content: eleven digits starting with 1 is a phone, fifteen or"
        " eighteen is an ID card, twelve to nineteen is a bank card, an @ makes it an e-mail, and any"
        " other text is masked like a name.",
        "Store ID and bank card numbers as text: once Excel holds them as numbers, more than fifteen"
        " digits are already lost and read back in scientific notation, so those cells are skipped.",
        "The masked value is written as text and the cell is switched to text format first, so a phone"
        " never shows up as 1.38E+10; column widths and every other format stay untouched.",
        "Formula cells are skipped: the formulas recalculate over the masked data, and a merged block"
        " only receives the mask in its top-left cell.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表；处理整个文件时忽略此项",
                en_hint="Blank = the active worksheet; ignored when the whole file is masked",
            ),
            VbaArg(
                "range",
                "处理区域",
                "Range",
                zh_hint="选「用户选择区域」时先在 Excel 里框选，如 B2:F200",
                en_hint="Pick it in Excel when the scope is a selection, e.g. B2:F200",
            ),
            VbaArg(
                "scope",
                "处理范围",
                "Scope",
                kind="choice",
                radios=True,
                default="selection",
                choices=[
                    ("selection", "用户选择区域", "The selected range"),
                    ("sheet", "整个工作表", "The whole worksheet"),
                    ("workbook", "整个 EXCEL 文件（所有工作表）", "The whole file (every worksheet)"),
                ],
                zh_hint="默认只处理框选的区域",
                en_hint="Only the picked range by default",
            ),
            VbaArg(
                "rule",
                "打码规则",
                "Rule",
                kind="choice",
                radios=True,
                default="auto",
                choices=[
                    ("auto", "自动识别（按内容判断号码 / 姓名）", "Detect it from the content"),
                    ("name", "姓名：保留首字，其余打星（张三 → 张*）", "Name: keep the first character"),
                    ("phone", "手机号：留前 3 后 4（138****8888）", "Phone: keep 3 and 4"),
                    ("idcard", "身份证：留前 4 后 4（1101**********1234）", "ID card: keep 4 and 4"),
                    ("bank", "银行卡：只留后 4 位（***************1234）", "Bank card: keep the last four"),
                    ("email", "邮箱：留首字母和域名（z***@qq.com）", "E-mail: first letter and domain"),
                ],
                zh_hint="拿不准选「自动识别」：它按每一格的内容各自判断",
                en_hint="Not sure? Keep the automatic one — it decides cell by cell",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        scope = str(values.get("scope", "selection")).strip() or "selection"
        if scope not in _MASK_SCOPE:
            errors.append("处理范围只能是选区、工作表或整个文件 / Unknown scope")
        address = str(values.get("range", "")).strip()
        if scope == "selection" and not address:
            errors.append("选「用户选择区域」时请先框选区域 / Pick a range for the selection scope")
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 A1、A2:F200 或 J:J / Use A1, A2:F200 or J:J")
        rule = str(values.get("rule", "auto")).strip() or "auto"
        if rule not in _MASK_RULES:
            errors.append("打码规则只能是自动识别、姓名、手机号、身份证、银行卡或邮箱 / Unknown rule")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        scope = str(kwargs.get("scope", "selection")).strip() or "selection"
        if scope not in _MASK_SCOPE:
            scope = "selection"
        rule = str(kwargs.get("rule", "auto")).strip() or "auto"
        if rule not in _MASK_RULES:
            rule = "auto"
        body = rf'''Private gRule As String
Private gWritten As Long
Private gSkipped As Long

Public Sub Clara_MaskFields()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim sheetItem As Variant
    Dim target As Range
    Dim sourceName As String
    Dim address As String
    Dim message As String
    Dim scope As String
    Dim sheetCount As Long
    Dim oldCalc As Long

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    scope = {vba_literal(scope)}
    gRule = {vba_literal(rule)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    Set wb = ThisWorkbook
    If scope = "workbook" Then
        For Each sheetItem In wb.Worksheets
            If TypeName(sheetItem) = "Worksheet" Then
                Set ws = sheetItem
                If ws.ProtectContents Then
                    Err.Raise vbObjectError + 812, "Clara_MaskFields", _
                        "Worksheet is protected: " & ws.Name
                End If
                ClaraMaskSheet ws, ws.UsedRange
                sheetCount = sheetCount + 1
            End If
        Next sheetItem
    Else
        If Len(sourceName) = 0 Then
            Set ws = wb.ActiveSheet
            If ws Is Nothing Then
                Err.Raise vbObjectError + 810, "Clara_MaskFields", "No active worksheet"
            End If
            If Not ws.Parent Is wb Then
                Err.Raise vbObjectError + 811, "Clara_MaskFields", _
                    "The active sheet belongs to another workbook; open the workbook you want to mask"
            End If
        Else
            Set ws = wb.Worksheets(sourceName)
        End If
        If ws.ProtectContents Then
            Err.Raise vbObjectError + 812, "Clara_MaskFields", "Worksheet is protected: " & ws.Name
        End If
        If scope = "sheet" Then
            ClaraMaskSheet ws, ws.UsedRange
        Else
            If Len(address) = 0 Then
                Err.Raise vbObjectError + 813, "Clara_MaskFields", _
                    "Pick a range first, or choose the whole worksheet or file"
            End If
            Set target = Application.Intersect(ws.Range(address), ws.UsedRange)
            If target Is Nothing Then
                Err.Raise vbObjectError + 814, "Clara_MaskFields", _
                    "Range " & address & " has no data on " & ws.Name
            End If
            ClaraMaskSheet ws, target
        End If
        sheetCount = 1
    End If

Done:
    Application.StatusBar = "ClaraEasyExcel: masked " & CStr(gWritten) & " cell(s), skipped " & _
        CStr(gSkipped) & " in " & CStr(sheetCount) & " sheet(s)"
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 819, "Clara_MaskFields", message
End Sub

Private Sub ClaraMaskSheet(ByVal ws As Worksheet, ByVal target As Range)
    Dim data As Variant
    Dim firstRow As Long
    Dim firstColumn As Long
    Dim rowCount As Long
    Dim colCount As Long
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim cell As Range
    Dim original As Variant
    Dim replacement As Variant
    Dim packed As Boolean

    If target Is Nothing Then Exit Sub
    data = target.Value
    packed = IsArray(data)
    firstRow = target.Row
    firstColumn = target.Column
    rowCount = target.Rows.Count
    colCount = target.Columns.Count

    For rowIndex = 1 To rowCount
        For colIndex = 1 To colCount
            Set cell = ws.Cells(firstRow + rowIndex - 1, firstColumn + colIndex - 1)
            If cell.HasFormula Then
                gSkipped = gSkipped + 1
            ElseIf ClaraIsMergedTail(cell) Then
                gSkipped = gSkipped + 1
            Else
                If packed Then
                    original = data(rowIndex, colIndex)
                Else
                    original = data
                End If
                replacement = ClaraMaskValue(original)
                If IsEmpty(replacement) Then
                    gSkipped = gSkipped + 1
                Else
                    ' Text format first: a masked phone must never come back as 1.38E+10.
                    cell.NumberFormat = "@"
                    cell.Value = replacement
                    gWritten = gWritten + 1
                End If
            End If
        Next colIndex
    Next rowIndex
End Sub

Private Function ClaraIsMergedTail(ByVal cell As Range) As Boolean
    ClaraIsMergedTail = False
    If cell.MergeCells Then
        If StrComp(cell.Address, cell.MergeArea.Cells(1, 1).Address, vbTextCompare) <> 0 Then
            ClaraIsMergedTail = True
        End If
    End If
End Function

Private Function ClaraMaskValue(ByVal value As Variant) As Variant
    Dim text As String
    Dim kind As String

    ClaraMaskValue = Empty
    If IsEmpty(value) Then Exit Function
    If IsError(value) Then Exit Function
    text = CStr(value)
    If Len(Trim$(text)) = 0 Then Exit Function
    kind = gRule
    If kind = "auto" Then kind = ClaraDetectKind(text)
    If kind = "phone" Then
        If ClaraLooksLikePhone(text) Then ClaraMaskValue = ClaraMaskKeepEnds(text, 3, 4)
    ElseIf kind = "idcard" Then
        If ClaraLooksLikeId(text) Then ClaraMaskValue = ClaraMaskKeepEnds(text, 4, 4)
    ElseIf kind = "bank" Then
        If ClaraLooksLikeBank(text) Then ClaraMaskValue = ClaraMaskKeepEnds(text, 0, 4)
    ElseIf kind = "email" Then
        If InStr(text, "@") > 0 Then ClaraMaskValue = ClaraMaskEmail(text)
    Else
        ClaraMaskValue = ClaraMaskName(text)
    End If
End Function

Private Function ClaraDetectKind(ByVal text As String) As String
    ClaraDetectKind = "name"
    If InStr(text, "@") > 0 Then
        ClaraDetectKind = "email"
    ElseIf ClaraLooksLikePhone(text) Then
        ClaraDetectKind = "phone"
    ElseIf ClaraLooksLikeId(text) Then
        ClaraDetectKind = "idcard"
    ElseIf ClaraLooksLikeBank(text) Then
        ClaraDetectKind = "bank"
    End If
End Function

Private Function ClaraMaskName(ByVal text As String) As String
    Dim length As Long

    length = Len(text)
    If length <= 1 Then
        ClaraMaskName = text
    Else
        ClaraMaskName = Left$(text, 1) & String$(length - 1, "*")
    End If
End Function

Private Function ClaraMaskKeepEnds(ByVal text As String, ByVal head As Long, ByVal tail As Long) As String
    Dim length As Long

    length = Len(text)
    If length <= head + tail Then
        ClaraMaskKeepEnds = ClaraMaskName(text)
    Else
        ClaraMaskKeepEnds = Left$(text, head) & String$(length - head - tail, "*") & Right$(text, tail)
    End If
End Function

Private Function ClaraMaskEmail(ByVal text As String) As String
    Dim atPos As Long
    Dim namePart As String

    atPos = InStr(text, "@")
    If atPos <= 1 Then
        ClaraMaskEmail = ClaraMaskName(text)
        Exit Function
    End If
    namePart = Left$(text, atPos - 1)
    If Len(namePart) <= 1 Then
        ClaraMaskEmail = namePart & Mid$(text, atPos)
    Else
        ClaraMaskEmail = Left$(namePart, 1) & "***" & Mid$(text, atPos)
    End If
End Function

Private Function ClaraOnlyDigits(ByVal text As String) As Boolean
    Dim i As Long

    ClaraOnlyDigits = False
    If Len(text) = 0 Then Exit Function
    For i = 1 To Len(text)
        If Mid$(text, i, 1) < "0" Or Mid$(text, i, 1) > "9" Then Exit Function
    Next i
    ClaraOnlyDigits = True
End Function

Private Function ClaraLooksLikePhone(ByVal text As String) As Boolean
    ClaraLooksLikePhone = False
    If Len(text) <> 11 Then Exit Function
    If Left$(text, 1) <> "1" Then Exit Function
    ClaraLooksLikePhone = ClaraOnlyDigits(text)
End Function

Private Function ClaraLooksLikeId(ByVal text As String) As Boolean
    Dim body As String

    ClaraLooksLikeId = False
    If Len(text) = 15 Then
        ClaraLooksLikeId = ClaraOnlyDigits(text)
    ElseIf Len(text) = 18 Then
        body = Left$(text, 17)
        If ClaraOnlyDigits(body) Then
            If ClaraOnlyDigits(Right$(text, 1)) Then
                ClaraLooksLikeId = True
            ElseIf UCase$(Right$(text, 1)) = "X" Then
                ClaraLooksLikeId = True
            End If
        End If
    End If
End Function

Private Function ClaraLooksLikeBank(ByVal text As String) As Boolean
    ClaraLooksLikeBank = False
    If Len(text) < 12 Then Exit Function
    If Len(text) > 19 Then Exit Function
    ClaraLooksLikeBank = ClaraOnlyDigits(text)
End Function'''
        scope_zh = {
            "selection": "所选区域",
            "sheet": "整张工作表",
            "workbook": "整个文件",
        }[scope]
        rule_zh = {
            "auto": "自动识别",
            "name": "姓名",
            "phone": "手机号",
            "idcard": "身份证",
            "bank": "银行卡",
            "email": "邮箱",
        }[rule]
        scope_en = {
            "selection": "the picked range",
            "sheet": "the whole worksheet",
            "workbook": "every worksheet in the file",
        }[scope]
        rule_en = {
            "auto": "detected automatically",
            "name": "names",
            "phone": "phone numbers",
            "idcard": "ID numbers",
            "bank": "bank cards",
            "email": "e-mail addresses",
        }[rule]
        return module_code(
            subtitle_zh=f"字段打码：{scope_zh}（{rule_zh}）",
            subtitle_en=f"Mask fields in {scope_en} ({rule_en})",
            procedure="Clara_MaskFields",
            body=body,
        )


@register("FillBlanks")
class FillBlanks(VbaTemplate):
    name = "FillBlanks"
    level = "simple"
    popularity = 90
    zh_title = "填充空白单元格"
    en_title = "Fill blank cells"
    zh_desc = (
        "把指定区域里的空白单元格填上：向下沿用上一行的内容、向上沿用下一行的内容；"
        "相邻单元格是公式时填充公式（相对引用自动调整），是常量时填充该值，也可统一填固定值。"
    )
    en_desc = (
        "Fills blank cells in the chosen range from the row above or below. Formulas are "
        "copied as formulas with relative references adjusted; constants are copied as values. "
        "A single constant can also be used."
    )
    zh_tips = [
        "只处理真正的空白单元格，已有内容和公式不会被覆盖。",
        "向下/向上填充会沿用相邻单元格的公式或常量值；公式的相对引用会自动调整。",
        "留空区域表示整张已用区域；整列选区会先与已用区域取交集。",
    ]
    en_tips = [
        "Only truly empty cells change — existing values and formulas are never overwritten.",
        "Fill down/up reuses the neighbouring formula or constant; relative references adjust.",
        "Leave the range blank for the used range; whole-column picks are intersected first.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "range",
                "处理区域",
                "Range",
                zh_hint="如 A1:D200、J:J；留空表示整张已用区域",
                en_hint="e.g. A1:D200 or J:J; leave blank for the whole used range",
            ),
            VbaArg(
                "method",
                "填充方式",
                "Fill method",
                kind="choice",
                default="down",
                choices=[
                    ("down", "沿用上一行向下填充（公式或值）", "Fill down from the row above (formula or value)"),
                    ("up", "沿用下一行向上填充（公式或值）", "Fill up from the row below (formula or value)"),
                    ("constant", "统一填写固定值", "Fill with one constant value"),
                ],
            ),
            VbaArg(
                "constant",
                "固定填充值",
                "Constant value",
                zh_hint="仅当填充方式选择「固定值」时使用",
                en_hint="Used only when the fill method is a constant value",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        address = str(values.get("range", "")).strip()
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 A1、A1:D200 或 J:J / Use A1, A1:D200 or J:J")
        method = str(values.get("method", "down")).strip().lower()
        if method not in ("down", "up", "constant"):
            errors.append("填充方式不合法 / Invalid fill method")
        if method == "constant" and not str(values.get("constant", "")):
            errors.append("选择固定值填充时请填写填充值 / Provide the constant value")
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        method = str(kwargs.get("method", "down")).strip().lower()
        if method not in ("down", "up", "constant"):
            method = "down"
        constant = str(kwargs.get("constant", ""))
        clip_to_used = not address or bool(
            re.fullmatch(r"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+", address)
        )
        body = rf'''Public Sub Clara_FillBlanks()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim target As Range
    Dim data As Variant
    Dim formulas As Variant
    Dim fillRange As Range
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim startRow As Long
    Dim endRow As Long
    Dim sourceName As String
    Dim address As String
    Dim method As String
    Dim constantValue As String
    Dim constantCell As Variant
    Dim clipToUsed As Boolean
    Dim message As String

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    method = {vba_literal(method)}
    constantValue = {vba_literal(constant)}
    clipToUsed = {clip_to_used}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sourceName)
    End If
    If Len(address) = 0 Then
        Set target = ws.UsedRange
    Else
        Set target = ws.Range(address)
    End If
    If clipToUsed Then Set target = Application.Intersect(target, ws.UsedRange)
    If target Is Nothing Then GoTo Done

    ' Read values and formulas once: a neighbour with a formula is copied as a
    ' formula (relative references adjust), constants are copied as values.
    data = target.Value
    If Not IsArray(data) Then
        If method = "constant" Then
            If Clara_FillBlank(data) Then
                If Not target.HasFormula Then
                    If IsNumeric(constantValue) Then
                        constantCell = CDbl(constantValue)
                    Else
                        constantCell = constantValue
                    End If
                    If Not target.MergeCells Then target.Value = constantCell
                End If
            End If
        End If
        GoTo Done
    End If
    formulas = target.Formula
    lastRow = UBound(data, 1)
    lastCol = UBound(data, 2)

    If method = "constant" Then
        If IsNumeric(constantValue) Then
            constantCell = CDbl(constantValue)
        Else
            constantCell = constantValue
        End If
        For c = 1 To lastCol
            For r = 1 To lastRow
                If Clara_FillBlank(data(r, c)) Then
                    If Not Clara_IsFormula(formulas(r, c)) Then
                        If Not target.Cells(r, c).MergeCells Then
                            target.Cells(r, c).Value = constantCell
                        End If
                    End If
                End If
            Next r
        Next c
        GoTo Done
    End If

    If method = "down" Then
        For c = 1 To lastCol
            r = 2
            Do While r <= lastRow
                If Clara_FillBlank(data(r, c)) Then
                    If Not Clara_IsFormula(formulas(r, c)) Then
                        If Not target.Cells(r, c).MergeCells Then
                            startRow = r
                            endRow = r
                            Do While endRow < lastRow
                                If Not Clara_FillBlank(data(endRow + 1, c)) Then Exit Do
                                If Clara_IsFormula(formulas(endRow + 1, c)) Then Exit Do
                                If target.Cells(endRow + 1, c).MergeCells Then Exit Do
                                endRow = endRow + 1
                            Loop
                            If Not target.Cells(startRow - 1, c).MergeCells Then
                                Set fillRange = ws.Range(target.Cells(startRow - 1, c), _
                                    target.Cells(endRow, c))
                                fillRange.FillDown
                            End If
                            r = endRow
                        End If
                    End If
                End If
                r = r + 1
            Loop
        Next c
    ElseIf method = "up" Then
        For c = 1 To lastCol
            r = lastRow - 1
            Do While r >= 1
                If Clara_FillBlank(data(r, c)) Then
                    If Not Clara_IsFormula(formulas(r, c)) Then
                        If Not target.Cells(r, c).MergeCells Then
                            startRow = r
                            endRow = r
                            Do While endRow > 1
                                If Not Clara_FillBlank(data(endRow - 1, c)) Then Exit Do
                                If Clara_IsFormula(formulas(endRow - 1, c)) Then Exit Do
                                If target.Cells(endRow - 1, c).MergeCells Then Exit Do
                                endRow = endRow - 1
                            Loop
                            If Not target.Cells(startRow + 1, c).MergeCells Then
                                Set fillRange = ws.Range(target.Cells(startRow + 1, c), _
                                    target.Cells(endRow, c))
                                fillRange.FillUp
                            End If
                            r = endRow
                        End If
                    End If
                End If
                r = r - 1
            Loop
        Next c
    End If

Done:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 610, "Clara_FillBlanks", message
End Sub

Private Function Clara_FillBlank(ByVal value As Variant) As Boolean
    If IsEmpty(value) Then
        Clara_FillBlank = True
    ElseIf IsError(value) Then
        Clara_FillBlank = False
    ElseIf Len(Trim$(CStr(value))) = 0 Then
        Clara_FillBlank = True
    Else
        Clara_FillBlank = False
    End If
End Function

Private Function Clara_IsFormula(ByVal value As Variant) As Boolean
    If VarType(value) = vbString Then
        Clara_IsFormula = (Left$(CStr(value), 1) = "=")
    Else
        Clara_IsFormula = False
    End If
End Function'''
        return module_code(
            subtitle_zh="填充指定区域中的空白单元格",
            subtitle_en="Fill blank cells in the chosen range",
            procedure="Clara_FillBlanks",
            body=body,
        )


@register("CleanText")
class CleanText(VbaTemplate):
    name = "CleanText"
    level = "simple"
    popularity = 100
    zh_title = "文本清洗（空格 / 换行 / 不可见字符）"
    en_title = "Clean text (spaces, line breaks, invisible characters)"
    zh_desc = (
        "清理选定区域里的文本。清理项目可多选：去首尾空格、删除所有空格、换行转空格、删除控制字符、"
        "删除零宽空格与 BOM、删除软连字符，还可以去掉数字前的单引号（保留文本与开头的 0）。"
        "数字和日期不会被乱改。"
    )
    en_desc = (
        "Cleans text in the chosen range. Tick any actions: trim spaces, remove all spaces, "
        "turn line breaks into spaces, remove control characters, zero-width space / BOM, "
        "soft hyphens, or strip the leading apostrophe so text numbers are stored as plain text."
    )
    zh_tips = [
        "只处理文本单元格；数字、日期和公式保持不变。",
        "勾选「删除所有空格」后，单元格里的空格（含全角空格）会全部删掉，此时「去掉首尾空格」不再单独生效。",
        "「去掉数字前的单引号」会清掉 Excel 的文本前缀标记，'00123 变成 00123，单元格仍是文本格式、"
        "原有字体边框保持不变，开头的 0 不会丢。",
        "零宽空格、BOM、软连字符常见于网页或 PDF 复制的内容，肉眼通常看不见。",
    ]
    en_tips = [
        "Only text cells are changed; numbers, dates, and formulas are left alone.",
        "With “remove all spaces” ticked, every space (full-width included) is deleted;",
        "trimming then has no extra effect.",
        "The apostrophe option clears Excel's hidden text prefix and keeps the cell as text:",
        "'00123 becomes 00123, leading zeros and the cell formatting survive.",
        "Zero-width space, BOM, and soft hyphens usually come from web pages or PDFs and are invisible.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "range",
                "处理区域",
                "Range",
                zh_hint="如 A2:D500；留空表示整张已用区域",
                en_hint="e.g. A2:D500; leave blank for the whole used range",
            ),
            VbaArg(
                "clean",
                "清理项目（可多选）",
                "Clean-up actions (pick any)",
                kind="multi",
                default="trim,breaks,control",
                choices=[
                    (
                        "trim",
                        "去掉首尾空格，多个连续空格合并成一个",
                        "Trim edges and collapse repeated spaces",
                    ),
                    (
                        "nospace",
                        "删除所有空格（含中间空格、全角空格，勾选后不再保留单空格）",
                        "Remove every space, including full-width ones (overrides trimming)",
                    ),
                    (
                        "breaks",
                        "单元格内的换行、Tab 制表符变成空格",
                        "Line breaks and tabs become spaces",
                    ),
                    (
                        "control",
                        "删除 ASCII 控制字符 U+0000–U+001F（保留 Tab、换行、回车）",
                        "Remove ASCII control characters U+0000–U+001F (keeps Tab/CR/LF)",
                    ),
                    (
                        "hidden",
                        "删除零宽空格 U+200B 和 BOM U+FEFF（网页复制常见，肉眼看不见）",
                        "Remove zero-width space U+200B and BOM U+FEFF (common from web pages)",
                    ),
                    (
                        "soft",
                        "删除软连字符 U+00AD（网页/PDF 复制常见，看似连字符）",
                        "Remove soft hyphen U+00AD (common from web/PDF, looks like a hyphen)",
                    ),
                    (
                        "apostrophe",
                        "去掉数字前的单引号 '（保留文本格式，'00123 会变成 00123）",
                        "Strip the leading apostrophe and keep the cell as text ('00123 → 00123)",
                    ),
                ],
                zh_hint="在下拉列表里打勾选择，可多选；不勾的项目不会被处理",
                en_hint="Tick any actions in the list; unticked ones are left untouched",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        address = str(values.get("range", "")).strip()
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append("区域请写成 A1、A1:D200 或 J:J / Use A1, A1:D200 or J:J")
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip().upper()
        actions = {
            part.strip()
            for part in str(kwargs.get("clean", "trim,breaks,control")).split(",")
            if part.strip()
        }
        trim_spaces = "trim" in actions
        remove_all_spaces = "nospace" in actions
        remove_breaks = "breaks" in actions
        remove_invisible = "control" in actions
        remove_zero_width = "hidden" in actions
        remove_soft_hyphen = "soft" in actions
        strip_apostrophe = "apostrophe" in actions
        body = rf'''Public Sub Clara_CleanText()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim target As Range
    Dim cell As Range
    Dim data As Variant
    Dim formulas As Variant
    Dim keepFormula As Boolean
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim sourceName As String
    Dim address As String
    Dim trimSpaces As Boolean
    Dim removeAllSpaces As Boolean
    Dim removeBreaks As Boolean
    Dim removeInvisible As Boolean
    Dim removeZeroWidth As Boolean
    Dim removeSoftHyphen As Boolean
    Dim stripApostrophe As Boolean
    Dim message As String
    Dim original As String
    Dim cleaned As String

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    trimSpaces = {trim_spaces}
    removeAllSpaces = {remove_all_spaces}
    removeBreaks = {remove_breaks}
    removeInvisible = {remove_invisible}
    removeZeroWidth = {remove_zero_width}
    removeSoftHyphen = {remove_soft_hyphen}
    stripApostrophe = {strip_apostrophe}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    Set wb = ThisWorkbook
    If Len(sourceName) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sourceName)
    End If
    If Len(address) = 0 Then
        Set target = ws.UsedRange
    Else
        Set target = ws.Range(address)
    End If
    Set target = Application.Intersect(target, ws.UsedRange)
    If target Is Nothing Then GoTo Done

    data = target.Value
    If Not IsArray(data) Then
        If VarType(data) = vbString Then
            original = CStr(data)
            cleaned = Clara_CleanTextValue(original, trimSpaces, removeAllSpaces, _
                removeBreaks, removeInvisible, removeZeroWidth, removeSoftHyphen, stripApostrophe)
            If stripApostrophe And Clara_IsQuoted(target, original) Then
                Clara_WriteQuotedText target, cleaned
            Else
                target.Value = cleaned
            End If
        End If
        GoTo Done
    End If
    lastRow = UBound(data, 1)
    lastCol = UBound(data, 2)
    If stripApostrophe Then
        ' Per-cell pass: arrays cannot tell text-prefix cells apart, and an
        ' array write would turn "00123" into the number 123.
        For r = 1 To lastRow
            For c = 1 To lastCol
                Set cell = target.Cells(r, c)
                If Not cell.HasFormula Then
                    If VarType(cell.Value) = vbString Then
                        original = CStr(cell.Value)
                        cleaned = Clara_CleanTextValue(original, trimSpaces, removeAllSpaces, _
                            removeBreaks, removeInvisible, removeZeroWidth, removeSoftHyphen, True)
                        If Clara_IsQuoted(cell, original) Then
                            Clara_WriteQuotedText cell, cleaned
                        ElseIf cleaned <> original Then
                            cell.Value = cleaned
                        End If
                    End If
                End If
            Next c
        Next r
        GoTo Done
    End If
    formulas = target.Formula
    For r = 1 To lastRow
        For c = 1 To lastCol
            keepFormula = False
            If VarType(formulas(r, c)) = vbString Then
                If Left$(CStr(formulas(r, c)), 1) = "=" Then
                    If CStr(formulas(r, c)) <> CStr(data(r, c)) Then
                        keepFormula = True
                    End If
                End If
            End If
            If keepFormula Then
                ' Write the formula text back so the array update keeps it alive.
                data(r, c) = formulas(r, c)
            ElseIf VarType(data(r, c)) = vbString Then
                data(r, c) = Clara_CleanTextValue(CStr(data(r, c)), trimSpaces, removeAllSpaces, _
                    removeBreaks, removeInvisible, removeZeroWidth, removeSoftHyphen, False)
            End If
        Next c
    Next r
    target.Value = data

Done:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 620, "Clara_CleanText", message
End Sub

Private Function Clara_CleanTextValue( _
    ByVal text As String, _
    ByVal trimSpaces As Boolean, _
    ByVal removeAllSpaces As Boolean, _
    ByVal removeBreaks As Boolean, _
    ByVal removeInvisible As Boolean, _
    ByVal removeZeroWidth As Boolean, _
    ByVal removeSoftHyphen As Boolean, _
    ByVal stripApostrophe As Boolean) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim cleaned As String
    Dim hadQuote As Boolean

    text = Replace(text, ChrW$(160), " ")
    text = Replace(text, ChrW$(12288), " ")
    If removeZeroWidth Then
        text = Replace(text, ChrW$(8203), "")
        text = Replace(text, ChrW$(65279), "")
    End If
    If removeSoftHyphen Then
        text = Replace(text, ChrW$(173), "")
    End If
    If removeInvisible Then
        cleaned = ""
        For i = 1 To Len(text)
            ch = Mid$(text, i, 1)
            code = AscW(ch)
            If code < 0 Then code = code + 65536
            If code >= 32 Or code = 9 Or code = 10 Or code = 13 Then
                cleaned = cleaned & ch
            End If
        Next i
        text = cleaned
    End If
    If removeBreaks Then
        text = Replace(text, vbCrLf, " ")
        text = Replace(text, vbCr, " ")
        text = Replace(text, vbLf, " ")
        text = Replace(text, vbTab, " ")
    End If
    If removeAllSpaces Then
        text = Replace(text, " ", "")
    ElseIf trimSpaces Then
        text = Trim$(text)
        Do While InStr(text, "  ") > 0
            text = Replace(text, "  ", " ")
        Loop
    End If
    If stripApostrophe Then
        ' Handle the straight, curly, and full-width apostrophes, also when
        ' the cell was pasted with spaces around them.
        cleaned = Trim$(text)
        Do While Len(cleaned) > 0
            ch = Left$(cleaned, 1)
            If ch = "'" Or ch = ChrW$(8216) Or ch = ChrW$(8217) Or ch = ChrW$(65287) Then
                cleaned = Trim$(Mid$(cleaned, 2))
                hadQuote = True
            Else
                Exit Do
            End If
        Loop
        If hadQuote Then text = cleaned
    End If
    Clara_CleanTextValue = text
End Function

Private Function Clara_IsQuoted(ByVal cell As Range, ByVal text As String) As Boolean
    Dim ch As String
    If cell.PrefixCharacter = "'" Then
        Clara_IsQuoted = True
        Exit Function
    End If
    text = Trim$(text)
    If Len(text) > 0 Then
        ch = Left$(text, 1)
        Clara_IsQuoted = (ch = "'" Or ch = ChrW$(8216) Or ch = ChrW$(8217) Or ch = ChrW$(65287))
    End If
End Function

Private Sub Clara_WriteQuotedText(ByVal cell As Range, ByVal text As String)
    ' Keep the cell as text so leading zeros survive ('00123 -> 00123).
    ' Excel stores the apostrophe as a hidden quote-prefix flag on the cell;
    ' it only goes away when the cell formats are reset, so capture the look,
    ' reset, then write through a guard character that is deleted afterwards.
    If cell.PrefixCharacter = "'" Then
        Clara_ResetQuotePrefix cell
    End If
    cell.NumberFormat = "@"
    If Len(text) = 0 Then
        cell.Value = ""
        Exit Sub
    End If
    cell.Value = "X" & text
    cell.Characters(1, 1).Delete
End Sub

Private Sub Clara_ResetQuotePrefix(ByVal cell As Range)
    Dim fmt As String
    Dim fName As String
    Dim fSize As Double
    Dim fBold As Boolean
    Dim fItalic As Boolean
    Dim fUnder As Long
    Dim fColor As Long
    Dim pColor As Long
    Dim pIndex As Long
    Dim hAlign As Long
    Dim vAlign As Long
    Dim wrap As Boolean
    Dim indent As Long
    Dim orient As Long
    Dim bdLine(1 To 4) As Long
    Dim bdWeight(1 To 4) As Long
    Dim bdColor(1 To 4) As Long
    Dim i As Long

    fmt = cell.NumberFormat
    fName = cell.Font.Name
    fSize = cell.Font.Size
    fBold = cell.Font.Bold
    fItalic = cell.Font.Italic
    fUnder = cell.Font.Underline
    fColor = cell.Font.Color
    pColor = cell.Interior.Color
    pIndex = cell.Interior.Pattern
    hAlign = cell.HorizontalAlignment
    vAlign = cell.VerticalAlignment
    wrap = cell.WrapText
    indent = cell.IndentLevel
    orient = cell.Orientation
    On Error Resume Next
    For i = 1 To 4
        bdLine(i) = cell.Borders(i + 6).LineStyle
        bdWeight(i) = cell.Borders(i + 6).Weight
        bdColor(i) = cell.Borders(i + 6).Color
    Next i
    cell.ClearFormats
    cell.Font.Name = fName
    cell.Font.Size = fSize
    cell.Font.Bold = fBold
    cell.Font.Italic = fItalic
    cell.Font.Underline = fUnder
    cell.Font.Color = fColor
    cell.Interior.Color = pColor
    cell.Interior.Pattern = pIndex
    cell.HorizontalAlignment = hAlign
    cell.VerticalAlignment = vAlign
    cell.WrapText = wrap
    cell.IndentLevel = indent
    cell.Orientation = orient
    For i = 1 To 4
        If bdLine(i) <> xlNone Then
            cell.Borders(i + 6).LineStyle = bdLine(i)
            cell.Borders(i + 6).Weight = bdWeight(i)
            cell.Borders(i + 6).Color = bdColor(i)
        End If
    Next i
    On Error GoTo 0
    cell.NumberFormat = fmt
End Sub'''
        return module_code(
            subtitle_zh="清理选中区域的文本空格与不可见字符",
            subtitle_en="Clean spaces and invisible characters in the chosen range",
            procedure="Clara_CleanText",
            body=body,
        )


@register("ReconcileSheets")
class ReconcileSheets(VbaTemplate):
    name = "ReconcileSheets"
    level = "intermediate"
    popularity = 610
    zh_title = "两张表按关键字对账"
    en_title = "Reconcile two sheets by a key column"
    zh_desc = (
        "选两个 Excel 文件，按各自的关键字列逐行比对，列出「仅 A 表有」「仅 B 表有」"
        "和「值不同」的记录；也可以选择把所有匹配结果都列出来。结果另存为 A 表旁边的新文件。"
    )
    en_desc = (
        "Compares two Excel files by a key column and lists rows only in A, only in B, "
        "and rows whose values differ; optionally lists every matched row. "
        "The result is saved as a new file beside the A file."
    )
    needs_workbook = False  # opens the two source files itself
    zh_tips = [
        "把 Excel 文件从资源管理器拖到「A 表文件」「B 表文件」框里，路径会自动填上。",
        "工作表名留空时，读该文件打开时显示的那张表（活动表），不是第一张。",
        "两个文件都已经开始处理，不需要事先在 Excel 里打开。",
        "结果保存为 A 表所在文件夹里的「对账结果.xlsx」并保持打开；重名会自动加 _2、_3。",
        "关键字为空的行会被跳过；值列留空时只比较关键字是否存在。",
        "数值会按数值比较（100 与 100.00 视为相同），文本按原样比较。",
        "结果里的关键字、A 表值、B 表值会沿用原表的字体、填充、数字格式和边框。",
    ]
    en_tips = [
        "Drag an Excel file from Explorer into the A or B file box and its path is filled in.",
        "Leave the worksheet name blank to read the sheet the file shows when opened, not the first sheet.",
        "Neither file has to be open in Excel beforehand.",
        "The result is saved beside the A file as 对账结果.xlsx and stays open; duplicates get _2, _3.",
        "Rows with an empty key are skipped; leave the value columns blank to compare presence only.",
        "Numbers compare numerically (100 equals 100.00); text compares as written.",
        "Key, A-value and B-value cells keep the source font, fill, number format and borders.",
    ]

    # A table on the left, B table on the right, one field per line.
    form_columns = [
        ["file_a", "sheet_a", "key_a", "value_a", "header_rows_a"],
        ["file_b", "sheet_b", "key_b", "value_b", "header_rows_b"],
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "file_a",
                "A 表文件",
                "A file",
                required=True,
                zh_hint="把 Excel 文件拖到这个框里，会自动填入路径",
                en_hint="Drag an Excel file into this box to fill in its path",
                role="excel_file",
            ),
            VbaArg(
                "sheet_a",
                "A 表工作表名",
                "A worksheet",
                zh_hint="留空表示用该文件当前显示的工作表",
                en_hint="Leave blank to use the sheet the file currently shows",
            ),
            VbaArg(
                "key_a",
                "A 表关键字列",
                "A key column",
                default="A",
                required=True,
                zh_hint="填列字母，如 A、B",
                en_hint="Use a column letter such as A or B",
            ),
            VbaArg(
                "value_a",
                "A 表对比列",
                "A value column",
                zh_hint="留空表示只比较关键字是否存在",
                en_hint="Leave blank to compare presence only",
            ),
            VbaArg(
                "header_rows_a",
                "A 表表头行数",
                "A header rows",
                default="1",
                zh_hint="表头占几行，填 0 表示没有表头",
                en_hint="How many header rows; 0 means no header",
            ),
            VbaArg(
                "file_b",
                "B 表文件",
                "B file",
                required=True,
                zh_hint="把 Excel 文件拖到这个框里，会自动填入路径",
                en_hint="Drag an Excel file into this box to fill in its path",
                role="excel_file",
            ),
            VbaArg(
                "sheet_b",
                "B 表工作表名",
                "B worksheet",
                zh_hint="留空表示用该文件当前显示的工作表",
                en_hint="Leave blank to use the sheet the file currently shows",
            ),
            VbaArg(
                "key_b",
                "B 表关键字列",
                "B key column",
                default="A",
                required=True,
                zh_hint="填列字母，如 A、B",
                en_hint="Use a column letter such as A or B",
            ),
            VbaArg(
                "value_b",
                "B 表对比列",
                "B value column",
                zh_hint="填写 A 表对比列时也必须填写",
                en_hint="Required when A value column is set",
            ),
            VbaArg(
                "header_rows_b",
                "B 表表头行数",
                "B header rows",
                default="1",
                zh_hint="表头占几行，填 0 表示没有表头",
                en_hint="How many header rows; 0 means no header",
            ),
            VbaArg(
                "output_mode",
                "输出范围",
                "Output scope",
                kind="choice",
                default="diff",
                choices=[
                    ("diff", "只输出差异", "Differences only"),
                    ("all", "输出全部（含相同）", "Everything, including matches"),
                ],
            ),
            VbaArg(
                "target",
                "结果表名称",
                "Result sheet name",
                default="对账结果",
                required=True,
                zh_hint="结果存成 A 表所在文件夹里的这个文件名",
                en_hint="Saved beside the A file under this name",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        file_a = str(values.get("file_a", "")).strip()
        file_b = str(values.get("file_b", "")).strip()
        for label, path in (("A 表", file_a), ("B 表", file_b)):
            if not path:
                errors.append(f"请选择{label}文件 / Choose the {label} file")
            elif not Path(path).is_file():
                errors.append(f"找不到{label}文件 / The {label} file does not exist")
            elif Path(path).suffix.lower() not in (".xlsx", ".xlsm", ".xlsb", ".xls"):
                errors.append(f"{label}必须是 Excel 文件 / The {label} file must be an Excel workbook")
        if file_a and file_b and file_a.casefold() == file_b.casefold():
            errors.append("A 表和 B 表不能是同一个文件 / A and B must be different files")
        sheet_a = str(values.get("sheet_a", "")).strip()
        sheet_b = str(values.get("sheet_b", "")).strip()
        for label, name in (("A 表", sheet_a), ("B 表", sheet_b)):
            if name and not re.fullmatch(r"[^\\/?*\[\]:]{1,31}", name):
                errors.append(f"{label}工作表名不合法 / Invalid worksheet name")
        target = str(values.get("target", "")).strip()
        for label, key in (("A", str(values.get("key_a", "")).strip()),
                           ("B", str(values.get("key_b", "")).strip())):
            if not re.fullmatch(r"[A-Za-z]{1,3}", key):
                errors.append(f"{label} 表关键字列请填列字母 / Use a column letter for key {label}")
        value_a = str(values.get("value_a", "")).strip()
        value_b = str(values.get("value_b", "")).strip()
        if bool(value_a) != bool(value_b):
            errors.append("A/B 表对比列需要同时填写或同时留空 / Set both value columns or neither")
        for label, value in (("A", value_a), ("B", value_b)):
            if value and not re.fullmatch(r"[A-Za-z]{1,3}", value):
                errors.append(f"{label} 表对比列请填列字母 / Use a column letter for value {label}")
        header = str(values.get("header_rows_a", "1")).strip()
        if not re.fullmatch(r"\d{1,2}", header) or int(header) > 10:
            errors.append("A 表表头行数必须是 0–10 的整数 / A header rows must be 0 to 10")
        header = str(values.get("header_rows_b", "1")).strip()
        if not re.fullmatch(r"\d{1,2}", header) or int(header) > 10:
            errors.append("B 表表头行数必须是 0–10 的整数 / B header rows must be 0 to 10")
        if _bad_sheet_name(target):
            errors.append("结果表名称不合法 / Use a valid result name")
        elif any(ch in target for ch in '"<>|'):
            errors.append("结果表名称不能含 \" < > | / Remove \" < > | from the result name")
        return errors

    def build(self, **kwargs) -> str:
        def _path(key: str) -> str:
            # Dropped paths arrive with forward slashes from Qt; VBA folder
            # handling below splits on backslashes, so normalise here.
            raw = str(kwargs.get(key, "")).strip()
            return str(Path(raw)) if raw else ""

        file_a = _path("file_a")
        file_b = _path("file_b")
        sheet_a = str(kwargs.get("sheet_a", "")).strip()
        sheet_b = str(kwargs.get("sheet_b", "")).strip()
        key_a = str(kwargs.get("key_a", "")).strip().upper() or "A"
        key_b = str(kwargs.get("key_b", "")).strip().upper() or "A"
        value_a = str(kwargs.get("value_a", "")).strip().upper()
        value_b = str(kwargs.get("value_b", "")).strip().upper()
        target = str(kwargs.get("target", "")).strip() or "对账结果"
        show_all = str(kwargs.get("output_mode", "diff")).strip().lower() == "all"
        try:
            header_rows_a = int(str(kwargs.get("header_rows_a", "1")).strip() or "1")
        except ValueError:
            header_rows_a = 1
        try:
            header_rows_b = int(str(kwargs.get("header_rows_b", "1")).strip() or "1")
        except ValueError:
            header_rows_b = 1
        body = rf'''Public Sub Clara_ReconcileSheets()
    Dim srcA As Workbook
    Dim srcB As Workbook
    Dim wsA As Worksheet
    Dim wsB As Worksheet
    Dim outWb As Workbook
    Dim dst As Worksheet
    Dim dataA As Variant
    Dim dataB As Variant
    Dim dictB As Object
    Dim seenB As Object
    Dim keyText As String
    Dim status As String
    Dim pathA As String
    Dim pathB As String
    Dim keyA As String
    Dim keyB As String
    Dim valueA As String
    Dim valueB As String
    Dim targetName As String
    Dim nameA As String
    Dim nameB As String
    Dim colKeyA As Long
    Dim colKeyB As Long
    Dim colValA As Long
    Dim colValB As Long
    Dim lastA As Long
    Dim lastB As Long
    Dim headerRowsA As Long
    Dim headerRowsB As Long
    Dim showAll As Boolean
    Dim openedA As Boolean
    Dim openedB As Boolean
    Dim i As Long
    Dim j As Long
    Dim outRow As Long
    Dim textA As String
    Dim textB As String
    Dim outPath As String
    Dim message As String

    pathA = Replace({vba_literal(file_a)}, "/", Chr$(92))
    pathB = Replace({vba_literal(file_b)}, "/", Chr$(92))
    nameA = {vba_literal(sheet_a)}
    nameB = {vba_literal(sheet_b)}
    keyA = {vba_literal(key_a)}
    keyB = {vba_literal(key_b)}
    valueA = {vba_literal(value_a)}
    valueB = {vba_literal(value_b)}
    targetName = {vba_literal(target)}
    headerRowsA = {header_rows_a}
    headerRowsB = {header_rows_b}
    showAll = {show_all}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    If Len(pathA) = 0 Or Len(pathB) = 0 Then
        Err.Raise vbObjectError + 630, "Clara_ReconcileSheets", "Please provide both Excel files"
    End If
    ' Both files are opened read-only; a file that is already open in Excel is
    ' read as-is and left open afterwards.
    Set srcA = Clara_ReconFindOpen(pathA)
    openedA = srcA Is Nothing
    If openedA Then
        Set srcA = Workbooks.Open(FileName:=pathA, ReadOnly:=True, UpdateLinks:=0)
    End If
    If srcA Is Nothing Then
        Err.Raise vbObjectError + 631, "Clara_ReconcileSheets", "Cannot open " & pathA
    End If
    Set srcB = Clara_ReconFindOpen(pathB)
    openedB = srcB Is Nothing
    If openedB Then
        Set srcB = Workbooks.Open(FileName:=pathB, ReadOnly:=True, UpdateLinks:=0)
    End If
    If srcB Is Nothing Then
        Err.Raise vbObjectError + 632, "Clara_ReconcileSheets", "Cannot open " & pathB
    End If
    Set wsA = Clara_ReconSheet(srcA, nameA)
    Set wsB = Clara_ReconSheet(srcB, nameB)
    If wsA Is Nothing Then
        Err.Raise vbObjectError + 633, "Clara_ReconcileSheets", "Worksheet not found in " & pathA
    End If
    If wsB Is Nothing Then
        Err.Raise vbObjectError + 634, "Clara_ReconcileSheets", "Worksheet not found in " & pathB
    End If
    If wsA.UsedRange.Cells.Count < 2 Or wsB.UsedRange.Cells.Count < 2 Then
        Err.Raise vbObjectError + 635, "Clara_ReconcileSheets", "Both sheets need data"
    End If
    dataA = wsA.UsedRange.Value
    dataB = wsB.UsedRange.Value
    If Not IsArray(dataA) Or Not IsArray(dataB) Then
        Err.Raise vbObjectError + 636, "Clara_ReconcileSheets", "Both sheets need at least two rows"
    End If
    lastA = UBound(dataA, 1)
    lastB = UBound(dataB, 1)
    If lastA <= headerRowsA Or lastB <= headerRowsB Then
        Err.Raise vbObjectError + 637, "Clara_ReconcileSheets", "No data rows after the header"
    End If

    colKeyA = Clara_ReconCol(wsA, keyA)
    colKeyB = Clara_ReconCol(wsB, keyB)
    colValA = 0
    colValB = 0
    If Len(valueA) > 0 Then
        colValA = Clara_ReconCol(wsA, valueA)
        colValB = Clara_ReconCol(wsB, valueB)
    End If
    If colKeyA < 1 Or colKeyA > UBound(dataA, 2) Or colKeyB < 1 Or colKeyB > UBound(dataB, 2) Then
        Err.Raise vbObjectError + 638, "Clara_ReconcileSheets", "Key column is outside the used range"
    End If
    If colValA > 0 Then
        If colValA > UBound(dataA, 2) Or colValB < 1 Or colValB > UBound(dataB, 2) Then
            Err.Raise vbObjectError + 639, "Clara_ReconcileSheets", "Value column is outside the used range"
        End If
    End If

    Set dictB = CreateObject("Scripting.Dictionary")
    Set seenB = CreateObject("Scripting.Dictionary")
    For j = headerRowsB + 1 To lastB
        keyText = Clara_ReconText(dataB(j, colKeyB))
        If Len(keyText) > 0 Then
            If Not dictB.Exists(keyText) Then
                dictB.Add keyText, j
                seenB.Add keyText, False
            End If
        End If
    Next j

    Set outWb = Workbooks.Add
    Set dst = outWb.Worksheets(1)
    dst.Name = targetName
    dst.Cells.UnMerge
    dst.Cells.Clear
    dst.Cells(1, 1).Value = "状态"
    dst.Cells(1, 2).Value = "关键字"
    If colValA > 0 Then
        dst.Cells(1, 3).Value = "A表值"
        dst.Cells(1, 4).Value = "B表值"
    Else
        dst.Cells(1, 3).Value = "A表"
        dst.Cells(1, 4).Value = "B表"
    End If
    dst.Rows(1).Font.Bold = True

    outRow = 2
    For i = headerRowsA + 1 To lastA
        keyText = Clara_ReconText(dataA(i, colKeyA))
        If Len(keyText) > 0 Then
            If dictB.Exists(keyText) Then
                seenB(keyText) = True
                j = CLng(dictB(keyText))
                status = "相同"
                If colValA > 0 Then
                    textA = Clara_ReconText(dataA(i, colValA))
                    textB = Clara_ReconText(dataB(j, colValB))
                    If StrComp(textA, textB, vbBinaryCompare) <> 0 Then
                        status = "值不同"
                    End If
                End If
                If showAll Or status <> "相同" Then
                    Call Clara_ReconPut(wsA.Cells(i, colKeyA), dst.Cells(outRow, 1), status)
                    Call Clara_ReconPut(wsA.Cells(i, colKeyA), dst.Cells(outRow, 2), dataA(i, colKeyA))
                    If colValA > 0 Then
                        Call Clara_ReconPut(wsA.Cells(i, colValA), dst.Cells(outRow, 3), dataA(i, colValA))
                        Call Clara_ReconPut(wsB.Cells(j, colValB), dst.Cells(outRow, 4), dataB(j, colValB))
                    End If
                    outRow = outRow + 1
                End If
            Else
                Call Clara_ReconPut(wsA.Cells(i, colKeyA), dst.Cells(outRow, 1), "仅A表有")
                Call Clara_ReconPut(wsA.Cells(i, colKeyA), dst.Cells(outRow, 2), dataA(i, colKeyA))
                If colValA > 0 Then
                    Call Clara_ReconPut(wsA.Cells(i, colValA), dst.Cells(outRow, 3), dataA(i, colValA))
                End If
                outRow = outRow + 1
            End If
        End If
    Next i

    For j = headerRowsB + 1 To lastB
        keyText = Clara_ReconText(dataB(j, colKeyB))
        If Len(keyText) > 0 Then
            If Not seenB(keyText) Then
                seenB(keyText) = True
                Call Clara_ReconPut(wsB.Cells(j, colKeyB), dst.Cells(outRow, 1), "仅B表有")
                Call Clara_ReconPut(wsB.Cells(j, colKeyB), dst.Cells(outRow, 2), dataB(j, colKeyB))
                If colValA > 0 Then
                    Call Clara_ReconPut(wsB.Cells(j, colValB), dst.Cells(outRow, 4), dataB(j, colValB))
                End If
                outRow = outRow + 1
            End If
        End If
    Next j

    dst.Columns.AutoFit
    outPath = Clara_ReconOutPath(pathA, targetName)
    outWb.SaveAs FileName:=outPath, FileFormat:=51
    If StrComp(outWb.FullName, outPath, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 641, "Clara_ReconcileSheets", "Result was saved to " & outWb.FullName
    End If
    outWb.Activate
    If openedA Then srcA.Close SaveChanges:=False
    If openedB Then srcB.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    On Error Resume Next
    If openedA Then
        If Not srcA Is Nothing Then srcA.Close SaveChanges:=False
    End If
    If openedB Then
        If Not srcB Is Nothing Then srcB.Close SaveChanges:=False
    End If
    On Error GoTo 0
    Err.Raise vbObjectError + 640, "Clara_ReconcileSheets", message
End Sub

Private Function Clara_ReconFindOpen(ByVal fullName As String) As Workbook
    Dim openWb As Workbook
    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, fullName, vbTextCompare) = 0 Then
            Set Clara_ReconFindOpen = openWb
            Exit Function
        End If
    Next openWb
End Function

Private Function Clara_ReconSheet(ByVal book As Workbook, ByVal sheetName As String) As Worksheet
    Dim found As Worksheet
    If Len(sheetName) = 0 Then
        ' Leave the name blank to use the file's own active sheet; fall back to
        ' the first worksheet when the active sheet is not a worksheet.
        On Error Resume Next
        Set found = book.ActiveSheet
        On Error GoTo 0
        If found Is Nothing Then
            Set found = book.Worksheets(1)
        End If
        Set Clara_ReconSheet = found
        Exit Function
    End If
    On Error Resume Next
    Set found = book.Worksheets(sheetName)
    On Error GoTo 0
    Set Clara_ReconSheet = found
End Function

Private Function Clara_ReconFolderOf(ByVal fullName As String) As String
    Dim normalized As String
    Dim pos As Long
    normalized = Replace(fullName, "/", Chr$(92))
    pos = InStrRev(normalized, Chr$(92))
    If pos > 1 Then
        Clara_ReconFolderOf = Left$(normalized, pos - 1)
    Else
        Clara_ReconFolderOf = CurDir$()
    End If
End Function

Private Function Clara_ReconOutPath(ByVal sourcePath As String, ByVal baseName As String) As String
    Dim folder As String
    Dim candidate As String
    Dim n As Long
    folder = Clara_ReconFolderOf(sourcePath)
    candidate = folder & Chr$(92) & baseName & ".xlsx"
    n = 1
    Do While Len(Dir$(candidate)) > 0
        n = n + 1
        candidate = folder & Chr$(92) & baseName & "_" & CStr(n) & ".xlsx"
    Loop
    Clara_ReconOutPath = candidate
End Function

Private Function Clara_ReconCol(ByVal ws As Worksheet, ByVal letter As String) As Long
    Clara_ReconCol = ws.Range(letter & "1").Column - ws.UsedRange.Column + 1
End Function

Private Sub Clara_ReconStyle(ByVal src As Range, ByVal dst As Range)
    ' Copies the cell look (font, fill, alignment, number format, borders) from
    ' a source cell to an output cell so the result reads like the original.
    On Error Resume Next
    dst.Font.Name = src.Font.Name
    dst.Font.Size = src.Font.Size
    dst.Font.Bold = src.Font.Bold
    dst.Font.Italic = src.Font.Italic
    dst.Font.Underline = src.Font.Underline
    dst.Font.Strikethrough = src.Font.Strikethrough
    dst.Font.Color = src.Font.Color
    dst.Interior.Pattern = src.Interior.Pattern
    dst.Interior.Color = src.Interior.Color
    dst.HorizontalAlignment = src.HorizontalAlignment
    dst.VerticalAlignment = src.VerticalAlignment
    dst.WrapText = src.WrapText
    dst.IndentLevel = src.IndentLevel
    dst.NumberFormat = src.NumberFormat
    dst.Borders.LineStyle = src.Borders.LineStyle
    dst.Borders.Color = src.Borders.Color
    On Error GoTo 0
End Sub

Private Sub Clara_ReconPut(ByVal src As Range, ByVal dst As Range, ByVal cellValue As Variant)
    ' Style first, value second: a key such as "00123" must stay text and keep the
    ' source's number format, otherwise Excel turns it into the number 123.
    Call Clara_ReconStyle(src, dst)
    dst.Value = cellValue
End Sub

Private Function Clara_ReconText(ByVal value As Variant) As String
    If IsError(value) Then
        Clara_ReconText = "#ERROR"
    ElseIf IsEmpty(value) Then
        Clara_ReconText = ""
    ElseIf VarType(value) = vbDate Then
        Clara_ReconText = Format$(value, "yyyy-mm-dd hh:mm:ss")
    ElseIf IsNumeric(value) And VarType(value) <> vbString Then
        Clara_ReconText = Trim$(CStr(CDbl(value)))
    Else
        Clara_ReconText = Trim$(CStr(value))
    End If
End Function'''
        return module_code(
            subtitle_zh=f"对账「{Path(file_a).name or 'A表'}」与「{Path(file_b).name or 'B表'}」",
            subtitle_en=f"Reconcile {Path(file_a).name or 'file A'} with {Path(file_b).name or 'file B'}",
            procedure="Clara_ReconcileSheets",
            body=body,
        )


@register("SubtotalByGroup")
class SubtotalByGroup(VbaTemplate):
    name = "SubtotalByGroup"
    level = "intermediate"
    popularity = 620
    zh_title = "按一列或多列分类汇总"
    en_title = "Subtotal by one or more columns"
    needs_workbook = False  # reads a source file and saves the result beside it
    zh_desc = (
        "按分组列汇总数值列，支持求和、平均值、计数、最小值和最大值；"
        "结果保存成源文件旁边的新 .xlsx 文件并自动打开，每个分组只占一行。"
    )
    en_desc = (
        "Groups rows by one or more columns and summarizes a numeric column with "
        "sum, average, count, min, or max. The result becomes a new .xlsx file "
        "beside the source workbook and opens automatically, one row per group."
    )
    zh_tips = [
        "不用先另存为 .xlsm：填好源 Excel 文件后直接点「直接运行」即可。",
        "结果保存到源 Excel 所在的文件夹，默认文件名「汇总结果.xlsx」，重名自动加 _2。",
        "数值列中的文本和空白会被忽略（计数方式除外）。",
        "分组结果按数据中第一次出现的顺序排列；多级汇总把列字母用逗号连起来，如 A,B。",
    ]
    en_tips = [
        "No need to save as .xlsm first: fill in the source file and press Run now.",
        "The result goes beside the source file as 汇总结果.xlsx; duplicates get _2.",
        "Text and blanks in the value column are ignored (except for count).",
        "Groups keep their first-seen order; join multiple columns with commas, e.g. A,B.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "source",
                "源 Excel 文件",
                "Source Excel file",
                zh_hint="打开了 Excel 时自动填入最前端的工作簿；留空会弹出选择文件",
                en_hint="Auto-fills the frontmost open workbook; blank asks you to pick one",
                role="source_file",
            ),
            VbaArg(
                "sheet",
                "源工作表名称",
                "Source worksheet",
                zh_hint="留空表示源文件当前打开的那张工作表",
                en_hint="Leave blank to use the source file's current worksheet",
            ),
            VbaArg(
                "group_columns",
                "分组列",
                "Group columns",
                default="A",
                required=True,
                zh_hint="用逗号分隔，如 A,B",
                en_hint="Comma separated, e.g. A,B",
            ),
            VbaArg(
                "value_column",
                "汇总数值列",
                "Value column",
                default="B",
                required=True,
            ),
            VbaArg(
                "function",
                "汇总方式",
                "Summary",
                kind="choice",
                default="sum",
                choices=[
                    ("sum", "求和", "Sum"),
                    ("avg", "平均值", "Average"),
                    ("count", "计数", "Count"),
                    ("min", "最小值", "Minimum"),
                    ("max", "最大值", "Maximum"),
                ],
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
            ),
            VbaArg(
                "target",
                "结果文件名",
                "Result file name",
                default="汇总结果",
                required=True,
                zh_hint="保存到源文件所在文件夹，扩展名自动为 .xlsx，重名自动加 _2",
                en_hint="Saved beside the source as .xlsx; duplicates get _2",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        source = str(values.get("source", "")).strip()
        if source:
            if not Path(source).is_file():
                errors.append("找不到这个 Excel 文件 / This Excel file does not exist")
            elif Path(source).suffix.lower() not in (".xlsx", ".xlsm", ".xlsb", ".xls"):
                errors.append(
                    "源文件必须是 .xlsx / .xlsm / .xlsb / .xls / "
                    "The source must be an .xlsx, .xlsm, .xlsb or .xls file"
                )
        groups = str(values.get("group_columns", "")).replace("，", ",").strip()
        if not groups:
            errors.append("请填写分组列 / Provide the group columns")
        else:
            parts = [part.strip() for part in groups.split(",")]
            if any(not re.fullmatch(r"[A-Za-z]{1,3}", part) for part in parts):
                errors.append("分组列请用逗号分隔的列字母 / Use comma-separated column letters")
        value_col = str(values.get("value_column", "")).strip()
        if not re.fullmatch(r"[A-Za-z]{1,3}", value_col):
            errors.append("汇总数值列请填列字母 / Use a column letter for the value column")
        if str(values.get("function", "sum")).strip().lower() not in ("sum", "avg", "count", "min", "max"):
            errors.append("汇总方式不合法 / Invalid summary function")
        header = str(values.get("header_rows", "1")).strip()
        if not re.fullmatch(r"\d{1,2}", header) or int(header) > 10:
            errors.append("表头行数必须是 0–10 的整数 / Header rows must be 0 to 10")
        target = str(values.get("target", "")).strip()
        if (
            _bad_sheet_name(target)
            or bool(set('"<>|').intersection(target))
            or target.endswith((".", " "))
        ):
            errors.append("结果文件名不合法 / Use a valid result file name")
        elif source and Path(source).stem.lower() == target.lower():
            errors.append("结果文件名不能与源文件相同 / The result file must differ from the source")
        return errors

    def build(self, **kwargs) -> str:
        source = str(kwargs.get("source", "")).strip()
        sheet = str(kwargs.get("sheet", "")).strip()
        groups = str(kwargs.get("group_columns", "")).replace("，", ",").strip() or "A"
        value_col = str(kwargs.get("value_column", "")).strip().upper() or "B"
        function = str(kwargs.get("function", "sum")).strip().lower()
        if function not in ("sum", "avg", "count", "min", "max"):
            function = "sum"
        target = str(kwargs.get("target", "")).strip() or "汇总结果"
        try:
            header_rows = int(str(kwargs.get("header_rows", "1")).strip() or "1")
        except ValueError:
            header_rows = 1
        body = rf'''Public Sub Clara_SubtotalByGroup()
    Dim srcWb As Workbook
    Dim src As Worksheet
    Dim dstWb As Workbook
    Dim dst As Worksheet
    Dim data As Variant
    Dim agg As Object
    Dim cnt As Object
    Dim firstRow As Object
    Dim groupText As String
    Dim groupParts() As String
    Dim groupCols() As Long
    Dim groupCount As Long
    Dim part As Variant
    Dim keyText As String
    Dim key As Variant
    Dim lastRow As Long
    Dim lastCol As Long
    Dim headerRows As Long
    Dim valueColumn As Long
    Dim funcName As String
    Dim targetName As String
    Dim sourceName As String
    Dim i As Long
    Dim c As Long
    Dim outRow As Long
    Dim numValue As Double
    Dim result As Variant
    Dim message As String
    Dim sourcePath As String
    Dim outDir As String
    Dim baseName As String
    Dim fileName As String
    Dim suffix As Long
    Dim openedHere As Boolean
    Dim srcTop As Long
    Dim srcLeft As Long

    sourceName = {vba_literal(sheet)}
    sourcePath = {vba_literal(source)}
    groupText = {vba_literal(groups)}
    funcName = {vba_literal(function)}
    targetName = {vba_literal(target)}
    headerRows = {header_rows}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    ' The macro runs from a source file, so the workbook does not need to be
    ' saved as .xlsm: a typed path is used, otherwise the user picks a file.
    If Len(sourcePath) = 0 Then sourcePath = Clara_SubPickFile()
    If Len(sourcePath) = 0 Then
        Err.Raise vbObjectError + 640, "Clara_SubtotalByGroup", "Please choose an Excel file"
    End If
    Set srcWb = Clara_SubFindOpen(sourcePath)
    openedHere = srcWb Is Nothing
    If openedHere Then
        On Error Resume Next
        Set srcWb = Workbooks.Open(FileName:=sourcePath, ReadOnly:=True, UpdateLinks:=0)
        On Error GoTo Failed
    End If
    If srcWb Is Nothing Then
        Err.Raise vbObjectError + 641, "Clara_SubtotalByGroup", "Cannot open " & sourcePath
    End If
    If Len(sourceName) = 0 Then
        Set src = srcWb.ActiveSheet
    Else
        Set src = srcWb.Worksheets(sourceName)
    End If
    If src.UsedRange.Cells.Count < 2 Then
        Err.Raise vbObjectError + 642, "Clara_SubtotalByGroup", "No data on " & src.Name
    End If
    data = src.UsedRange.Value
    If Not IsArray(data) Then
        Err.Raise vbObjectError + 643, "Clara_SubtotalByGroup", "No data rows on " & src.Name
    End If
    lastRow = UBound(data, 1)
    lastCol = UBound(data, 2)
    If lastRow <= headerRows Then
        Err.Raise vbObjectError + 644, "Clara_SubtotalByGroup", "No data rows after the header"
    End If

    groupParts = Split(groupText, ",")
    groupCount = 0
    For Each part In groupParts
        If Len(Trim$(CStr(part))) > 0 Then groupCount = groupCount + 1
    Next part
    If groupCount = 0 Then
        Err.Raise vbObjectError + 645, "Clara_SubtotalByGroup", "Provide at least one group column"
    End If
    ReDim groupCols(1 To groupCount)
    groupCount = 0
    For Each part In groupParts
        If Len(Trim$(CStr(part))) > 0 Then
            groupCount = groupCount + 1
            groupCols(groupCount) = Clara_SubCol(src, UCase$(Trim$(CStr(part))))
        End If
    Next part
    valueColumn = Clara_SubCol(src, {vba_literal(value_col)})
    For c = 1 To groupCount
        If groupCols(c) < 1 Or groupCols(c) > lastCol Then
            Err.Raise vbObjectError + 646, "Clara_SubtotalByGroup", "A group column is outside the used range"
        End If
    Next c
    If valueColumn < 1 Or valueColumn > lastCol Then
        Err.Raise vbObjectError + 647, "Clara_SubtotalByGroup", "The value column is outside the used range"
    End If

    Set agg = CreateObject("Scripting.Dictionary")
    Set cnt = CreateObject("Scripting.Dictionary")
    Set firstRow = CreateObject("Scripting.Dictionary")
    For i = headerRows + 1 To lastRow
        keyText = Clara_SubKey(data, i, groupCols, groupCount)
        If Not firstRow.Exists(keyText) Then
            firstRow.Add keyText, i
            agg.Add keyText, 0#
            cnt.Add keyText, 0
        End If
        If funcName = "count" Then
            cnt(keyText) = cnt(keyText) + 1
        Else
            If Clara_SubNumber(data(i, valueColumn), numValue) Then
                cnt(keyText) = cnt(keyText) + 1
                If funcName = "sum" Or funcName = "avg" Then
                    agg(keyText) = agg(keyText) + numValue
                ElseIf funcName = "min" Then
                    If cnt(keyText) = 1 Then
                        agg(keyText) = numValue
                    ElseIf numValue < agg(keyText) Then
                        agg(keyText) = numValue
                    End If
                ElseIf funcName = "max" Then
                    If cnt(keyText) = 1 Then
                        agg(keyText) = numValue
                    ElseIf numValue > agg(keyText) Then
                        agg(keyText) = numValue
                    End If
                End If
            End If
        End If
    Next i

    Set dstWb = Workbooks.Add
    Set dst = dstWb.Worksheets(1)
    dst.Name = targetName
    dst.Cells.UnMerge
    dst.Cells.Clear
    srcTop = src.UsedRange.Row
    srcLeft = src.UsedRange.Column

    For c = 1 To groupCount
        dst.Cells(1, c).Value = Clara_SubHeader(data, headerRows, groupCols(c), "分组" & CStr(c))
        Call Clara_SubStyle( _
            src.Cells(srcTop, srcLeft + groupCols(c) - 1), dst.Cells(1, c))
    Next c
    dst.Cells(1, groupCount + 1).Value = Clara_SubLabel(funcName) & "(" & _
        Clara_SubHeader(data, headerRows, valueColumn, "值") & ")"
    Call Clara_SubStyle(src.Cells(srcTop, srcLeft + valueColumn - 1), _
        dst.Cells(1, groupCount + 1))

    outRow = 2
    For Each key In firstRow.Keys
        i = CLng(firstRow(key))
        For c = 1 To groupCount
            dst.Cells(outRow, c).Value = data(i, groupCols(c))
            ' Take the look from the row this group first appeared on.
            Call Clara_SubStyle( _
                src.Cells(srcTop + i - 1, srcLeft + groupCols(c) - 1), _
                dst.Cells(outRow, c))
        Next c
        result = agg(key)
        If funcName = "avg" Then
            If cnt(key) > 0 Then result = agg(key) / cnt(key)
        ElseIf funcName = "count" Then
            result = cnt(key)
        End If
        dst.Cells(outRow, groupCount + 1).Value = result
        Call Clara_SubStyle(src.Cells(srcTop + i - 1, srcLeft + valueColumn - 1), _
            dst.Cells(outRow, groupCount + 1))
        outRow = outRow + 1
    Next key

    dst.Columns.AutoFit

    ' Keep the source's column widths and header height so it looks the same.
    For c = 1 To groupCount
        dst.Columns(c).ColumnWidth = _
            src.Cells(srcTop, srcLeft + groupCols(c) - 1).EntireColumn.ColumnWidth
    Next c
    dst.Columns(groupCount + 1).ColumnWidth = _
        src.Cells(srcTop, srcLeft + valueColumn - 1).EntireColumn.ColumnWidth
    If headerRows >= 1 Then dst.Rows(1).RowHeight = src.Rows(srcTop).RowHeight

    ' Save beside the source workbook and keep the new file open as the preview.
    outDir = Clara_SubFolderOf(srcWb.FullName)
    baseName = targetName
    fileName = baseName & ".xlsx"
    suffix = 1
    Do While Dir(outDir & "\" & fileName) <> ""
        suffix = suffix + 1
        fileName = baseName & "_" & CStr(suffix) & ".xlsx"
    Loop
    dstWb.SaveAs FileName:=outDir & "\" & fileName, FileFormat:=51

    If openedHere Then srcWb.Close SaveChanges:=False
    Set srcWb = Nothing
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If Not dstWb Is Nothing Then
        If Len(dstWb.Path) = 0 Then dstWb.Close SaveChanges:=False
    End If
    If openedHere And Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    Set srcWb = Nothing
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 648, "Clara_SubtotalByGroup", message
End Sub

Private Function Clara_SubCol(ByVal ws As Worksheet, ByVal letter As String) As Long
    Clara_SubCol = ws.Range(letter & "1").Column - ws.UsedRange.Column + 1
End Function

Private Function Clara_SubKey( _
    ByRef data As Variant, _
    ByVal rowIndex As Long, _
    ByRef cols() As Long, _
    ByVal count As Long) As String
    Dim c As Long
    Dim text As String
    text = ""
    For c = 1 To count
        text = text & Chr$(1) & Clara_SubText(data(rowIndex, cols(c)))
    Next c
    Clara_SubKey = text
End Function

Private Function Clara_SubText(ByVal value As Variant) As String
    If IsError(value) Then
        Clara_SubText = "#ERROR"
    ElseIf IsEmpty(value) Then
        Clara_SubText = ""
    ElseIf VarType(value) = vbDate Then
        Clara_SubText = Format$(value, "yyyy-mm-dd hh:mm:ss")
    ElseIf IsNumeric(value) And VarType(value) <> vbString Then
        Clara_SubText = Trim$(CStr(CDbl(value)))
    Else
        Clara_SubText = Trim$(CStr(value))
    End If
End Function

Private Function Clara_SubNumber(ByVal value As Variant, ByRef num As Double) As Boolean
    Clara_SubNumber = False
    If IsError(value) Then Exit Function
    If IsEmpty(value) Then Exit Function
    If Not IsNumeric(value) Then Exit Function
    num = CDbl(value)
    Clara_SubNumber = True
End Function

Private Function Clara_SubHeader( _
    ByRef data As Variant, _
    ByVal headerRows As Long, _
    ByVal colIndex As Long, _
    ByVal fallback As String) As String
    Dim text As String
    text = ""
    If headerRows > 0 Then
        text = Trim$(CStr(data(1, colIndex)))
    End If
    If Len(text) = 0 Then text = fallback
    Clara_SubHeader = text
End Function

Private Function Clara_SubLabel(ByVal funcName As String) As String
    Select Case funcName
        Case "avg"
            Clara_SubLabel = "平均"
        Case "count"
            Clara_SubLabel = "计数"
        Case "min"
            Clara_SubLabel = "最小"
        Case "max"
            Clara_SubLabel = "最大"
        Case Else
            Clara_SubLabel = "求和"
    End Select
End Function

Private Sub Clara_SubStyle(ByVal src As Range, ByVal dst As Range)
    ' Copies the cell look (font, fill, alignment, number format, borders) from
    ' a source cell to an output cell so the result reads like the original.
    On Error Resume Next
    dst.Font.Name = src.Font.Name
    dst.Font.Size = src.Font.Size
    dst.Font.Bold = src.Font.Bold
    dst.Font.Italic = src.Font.Italic
    dst.Font.Underline = src.Font.Underline
    dst.Font.Strikethrough = src.Font.Strikethrough
    dst.Font.Color = src.Font.Color
    dst.Interior.Pattern = src.Interior.Pattern
    dst.Interior.Color = src.Interior.Color
    dst.HorizontalAlignment = src.HorizontalAlignment
    dst.VerticalAlignment = src.VerticalAlignment
    dst.WrapText = src.WrapText
    dst.IndentLevel = src.IndentLevel
    dst.NumberFormat = src.NumberFormat
    dst.Borders.LineStyle = src.Borders.LineStyle
    dst.Borders.Color = src.Borders.Color
    On Error GoTo 0
End Sub

Private Function Clara_SubFindOpen(ByVal fullName As String) As Workbook
    ' A file already open in Excel is read as-is and left open afterwards.
    Dim openWb As Workbook
    On Error Resume Next
    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, fullName, vbTextCompare) = 0 Then
            Set Clara_SubFindOpen = openWb
            Exit For
        End If
    Next openWb
    On Error GoTo 0
End Function

Private Function Clara_SubFolderOf(ByVal fullName As String) As String
    Dim at As Long
    at = InStrRev(fullName, "\")
    If at > 0 Then
        Clara_SubFolderOf = Left$(fullName, at - 1)
    Else
        Clara_SubFolderOf = CurDir$()
    End If
End Function

Private Function Clara_SubPickFile() As String
    Dim picked As Variant
    picked = Application.GetOpenFilename( _
        FileFilter:="Excel 文件 (*.xlsx;*.xlsm;*.xlsb;*.xls),*.xlsx;*.xlsm;*.xlsb;*.xls", _
        Title:="选择要汇总的 Excel 文件")
    If VarType(picked) = vbBoolean Then
        Clara_SubPickFile = ""
    Else
        Clara_SubPickFile = CStr(picked)
    End If
End Function'''
        return module_code(
            subtitle_zh=f"按 {groups} 分组汇总到「{target}」",
            subtitle_en=f"Subtotal by {groups} into {target}",
            procedure="Clara_SubtotalByGroup",
            body=body,
        )


@register("BatchConvertFormat")
class BatchConvertFormat(VbaTemplate):
    name = "BatchConvertFormat"
    level = "intermediate"
    popularity = 630
    needs_workbook = False  # converts a folder without touching the open workbook
    preview_after_run = False  # nothing to look at: Excel closes when done
    zh_title = "批量转换文件格式"
    en_title = "Batch-convert file formats"
    zh_desc = (
        "把文件夹里的 .xlsx / .xls / .xlsm 批量另存为 xlsx、xls 或 csv，"
        "结果放到独立文件夹，原文件不会被修改。"
    )
    en_desc = (
        "Converts every .xlsx / .xls / .xlsm file in a folder to xlsx, xls, or csv "
        "into a separate output folder; the originals are never modified."
    )
    zh_tips = [
        "默认输出到「转换结果」子文件夹，同名文件自动追加 _2、_3。",
        "转成 csv 时只会保存每个工作簿当前活动的工作表。",
        "请先关闭文件夹中已打开的文件，避免读到未保存内容。",
        "转换完成后不会打开 Excel 预览，直接去输出文件夹取文件即可。",
    ]
    en_tips = [
        "Output goes to a 转换结果 subfolder by default; duplicates get _2, _3.",
        "When converting to csv, only the active sheet of each workbook is saved.",
        "Close any file from the folder that is already open in Excel first.",
        "Excel is not left open for a preview — just open the output folder.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "folder",
                "源文件夹",
                "Source folder",
                required=True,
                zh_hint="例如 D:\\待转换",
                en_hint="e.g. D:\\to-convert",
            ),
            VbaArg(
                "source_type",
                "源文件类型",
                "Source type",
                kind="choice",
                default="all",
                choices=[
                    ("all", "全部 xls / xlsx / xlsm", "All xls / xlsx / xlsm"),
                    ("xlsx", "仅 .xlsx", "Only .xlsx"),
                    ("xls", "仅 .xls", "Only .xls"),
                    ("xlsm", "仅 .xlsm", "Only .xlsm"),
                ],
            ),
            VbaArg(
                "target_format",
                "转换为",
                "Convert to",
                kind="choice",
                default="xlsx",
                choices=[
                    ("xlsx", ".xlsx", ".xlsx"),
                    ("xlsm", ".xlsm（启用宏）", ".xlsm (macro-enabled)"),
                    ("xls", ".xls", ".xls"),
                    ("csv", ".csv（仅活动表）", ".csv (active sheet only)"),
                ],
            ),
            VbaArg(
                "output_folder",
                "输出文件夹",
                "Output folder",
                zh_hint="留空表示源文件夹下的「转换结果」",
                en_hint="Leave blank for a 转换结果 subfolder in the source folder",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        folder = str(values.get("folder", "")).strip()
        if not folder:
            errors.append("请填写源文件夹路径 / Provide the source folder")
        elif not Path(folder).is_dir():
            errors.append("找不到这个文件夹 / This folder does not exist")
        output = str(values.get("output_folder", "")).strip()
        if output and any(ch in output for ch in '<>"|?*'):
            errors.append("输出路径含非法字符 / The output path contains invalid characters")
        if str(values.get("source_type", "all")).strip().lower() not in ("all", "xlsx", "xls", "xlsm"):
            errors.append("源文件类型不合法 / Invalid source type")
        if str(values.get("target_format", "xlsx")).strip().lower() not in ("xlsx", "xlsm", "xls", "csv"):
            errors.append("目标格式不合法 / Invalid target format")
        return errors

    def build(self, **kwargs) -> str:
        folder = str(kwargs.get("folder", "")).strip()
        source_type = str(kwargs.get("source_type", "all")).strip().lower()
        if source_type not in ("all", "xlsx", "xls", "xlsm"):
            source_type = "all"
        target_format = str(kwargs.get("target_format", "xlsx")).strip().lower()
        if target_format not in ("xlsx", "xlsm", "xls", "csv"):
            target_format = "xlsx"
        output_folder = str(kwargs.get("output_folder", "")).strip()
        body = rf'''Public Sub Clara_BatchConvertFormat()
    Dim app As Application
    Dim folderPath As String
    Dim outDir As String
    Dim pattern As String
    Dim sourceType As String
    Dim targetFormat As String
    Dim targetExt As String
    Dim fileName As String
    Dim baseName As String
    Dim outName As String
    Dim srcExt As String
    Dim outPath As String
    Dim fileFormat As Long
    Dim wb As Workbook
    Dim suffix As Long
    Dim dotPos As Long
    Dim converted As Long
    Dim names As Collection
    Dim i As Long
    Dim message As String

    folderPath = {vba_literal(folder)}
    sourceType = {vba_literal(source_type)}
    targetFormat = {vba_literal(target_format)}
    outDir = {vba_literal(output_folder)}

    On Error GoTo Failed
    Set app = Application
    app.ScreenUpdating = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.StatusBar = "ClaraEasyExcel: starting..."

    If Len(folderPath) = 0 Then
        Err.Raise vbObjectError + 650, "Clara_BatchConvertFormat", "Please choose a folder"
    End If
    If Right$(folderPath, 1) = "\" Then folderPath = Left$(folderPath, Len(folderPath) - 1)
    If Dir(folderPath, vbDirectory) = "" Then
        Err.Raise vbObjectError + 651, "Clara_BatchConvertFormat", "Folder not found: " & folderPath
    End If
    If Len(outDir) = 0 Then outDir = folderPath & "\转换结果"
    If Right$(outDir, 1) = "\" Then outDir = Left$(outDir, Len(outDir) - 1)
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    If sourceType = "all" Then
        pattern = "*.xls*"
    Else
        pattern = "*." & sourceType
    End If
    If targetFormat = "xls" Then
        targetExt = "xls"
        fileFormat = 56
    ElseIf targetFormat = "xlsm" Then
        targetExt = "xlsm"
        fileFormat = 52
    ElseIf targetFormat = "csv" Then
        targetExt = "csv"
        fileFormat = 6
    Else
        targetExt = "xlsx"
        fileFormat = 51
    End If

    converted = 0
    Set names = New Collection
    fileName = Dir(folderPath & "\" & pattern)
    Do While Len(fileName) > 0
        If Left$(fileName, 2) <> "~$" Then names.Add fileName
        fileName = Dir()
    Loop
    For i = 1 To names.Count
        fileName = names(i)
        dotPos = InStrRev(fileName, ".")
        If dotPos > 1 Then
            srcExt = LCase$(Mid$(fileName, dotPos + 1))
            If srcExt <> targetExt Then
                baseName = Left$(fileName, dotPos - 1)
                outName = baseName & "." & targetExt
                suffix = 0
                Do While Dir(outDir & "\" & outName) <> ""
                    suffix = suffix + 1
                    If suffix > 999 Then
                        Err.Raise vbObjectError + 652, "Clara_BatchConvertFormat", _
                            "Too many files named " & baseName
                    End If
                    outName = baseName & "_" & CStr(suffix) & "." & targetExt
                Loop
                Set wb = Nothing
                On Error Resume Next
                Set wb = app.Workbooks.Open(FileName:=folderPath & "\" & fileName, UpdateLinks:=0)
                On Error GoTo Failed
                If Not wb Is Nothing Then
                    outPath = outDir & "\" & outName
                    wb.SaveAs FileName:=outPath, FileFormat:=fileFormat
                    wb.Close SaveChanges:=False
                    Set wb = Nothing
                    converted = converted + 1
                    app.StatusBar = "ClaraEasyExcel: converted " & CStr(converted) & " file(s)"
                End If
            End If
        End If
    Next i
    app.StatusBar = "ClaraEasyExcel: converted " & CStr(converted) & " file(s)"
    app.ScreenUpdating = True
    app.DisplayAlerts = True
    app.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Set wb = Nothing
    On Error GoTo 0
    app.StatusBar = False
    app.ScreenUpdating = True
    app.DisplayAlerts = True
    app.EnableEvents = True
    Err.Raise vbObjectError + 653, "Clara_BatchConvertFormat", message
End Sub'''
        return module_code(
            subtitle_zh=f"把「{folder or '所选文件夹'}」批量转换为 {target_format}",
            subtitle_en=f"Batch-convert {folder or 'a folder'} to {target_format}",
            procedure="Clara_BatchConvertFormat",
            body=body,
        )


@register("FolderPipeline")
class FolderPipeline(VbaTemplate):
    name = "FolderPipeline"
    level = "advanced"
    popularity = 700
    needs_workbook = False  # processes a folder and writes copies + a report file
    zh_title = "文件夹批处理流水线"
    en_title = "Batch-clean every workbook in a folder"
    zh_desc = (
        "对文件夹里的每个工作簿依次执行删除空白行、文本清洗、删除空白工作表、重算，"
        "再把处理后的副本另存到独立文件夹，原文件保持不变。"
    )
    en_desc = (
        "Runs blank-row removal, text cleaning, blank-sheet removal, and recalculation "
        "on every workbook in a folder, then saves copies to a separate folder; "
        "the originals are never modified."
    )
    zh_tips = [
        "无需打开工作簿：填好源文件夹后点「直接运行」即可处理。",
        "四项处理可单独关闭，至少要启用一项；关掉不需要的步骤可以明显加快速度。",
        "结果默认保存到源文件夹下的「批处理结果」子文件夹，同名文件自动追加 _2。",
        "处理报告会另存为输出文件夹里的报告文件，不会改动你当前打开的工作簿。",
    ]
    en_tips = [
        "No workbook needed: fill in the source folder and press Run now.",
        "Each step can be switched off; keep at least one. Fewer steps run faster.",
        "Copies go to a 批处理结果 subfolder by default; duplicates get _2.",
        "The report is saved as a report file in the output folder; open workbooks stay untouched.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "folder",
                "源文件夹",
                "Source folder",
                required=True,
                zh_hint="例如 D:\\每月报表",
                en_hint="e.g. D:\\monthly-reports",
            ),
            VbaArg(
                "output_folder",
                "输出文件夹",
                "Output folder",
                zh_hint="留空表示源文件夹下的「批处理结果」",
                en_hint="Leave blank for a 批处理结果 subfolder in the source folder",
            ),
            VbaArg(
                "delete_blank_rows",
                "删除空白行",
                "Delete blank rows",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "删除整行为空的记录", "Delete rows that are entirely blank"),
                    ("no", "不处理空白行", "Keep blank rows"),
                ],
            ),
            VbaArg(
                "clean_text",
                "文本清洗",
                "Clean text",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "去除多余空格、换行和不可见字符", "Trim spaces, breaks, invisible characters"),
                    ("no", "不改文本", "Leave text unchanged"),
                ],
            ),
            VbaArg(
                "remove_blank_sheets",
                "删除空白工作表",
                "Delete blank worksheets",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "删除完全空白且可见的表", "Delete visible sheets with no data"),
                    ("no", "保留所有工作表", "Keep every worksheet"),
                ],
            ),
            VbaArg(
                "recalc",
                "重新计算",
                "Recalculate",
                kind="choice",
                default="yes",
                choices=[
                    ("yes", "保存前重算公式", "Recalculate before saving"),
                    ("no", "不重算", "Do not recalculate"),
                ],
            ),
            VbaArg(
                "report_sheet",
                "处理报告文件名",
                "Report file name",
                default="批处理报告",
                required=True,
                zh_hint="报告会以这个名称另存为输出文件夹里的 .xlsx 文件",
                en_hint="The report is saved as an .xlsx file with this name in the output folder",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        folder = str(values.get("folder", "")).strip()
        if not folder:
            errors.append("请填写源文件夹路径 / Provide the source folder")
        elif not Path(folder).is_dir():
            errors.append("找不到这个文件夹 / This folder does not exist")
        output = str(values.get("output_folder", "")).strip()
        if output and any(ch in output for ch in '<>"|?*'):
            errors.append("输出路径含非法字符 / The output path contains invalid characters")
        report = str(values.get("report_sheet", "")).strip()
        if _bad_sheet_name(report):
            errors.append(
                "报告表名称不能为空、不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                "Use a non-empty name without \\ / ? * [ ] : and no more than 28 characters"
            )
        if not any(
            _yes(values, key)
            for key in ("delete_blank_rows", "clean_text", "remove_blank_sheets", "recalc")
        ):
            errors.append("请至少启用一项处理 / Enable at least one operation")
        return errors

    def build(self, **kwargs) -> str:
        folder = str(kwargs.get("folder", "")).strip()
        output_folder = str(kwargs.get("output_folder", "")).strip()
        report_sheet = str(kwargs.get("report_sheet", "")).strip() or "批处理报告"
        do_rows = _yes(kwargs, "delete_blank_rows")
        do_text = _yes(kwargs, "clean_text")
        do_sheets = _yes(kwargs, "remove_blank_sheets")
        do_calc = _yes(kwargs, "recalc")
        body = rf'''Public Sub Clara_FolderPipeline()
    Dim app As Application
    Dim folderPath As String
    Dim outDir As String
    Dim reportName As String
    Dim fileName As String
    Dim baseName As String
    Dim srcExt As String
    Dim outName As String
    Dim outPath As String
    Dim dotPos As Long
    Dim fileFormat As Long
    Dim suffix As Long
    Dim wb As Workbook
    Dim reportWb As Workbook
    Dim report As Worksheet
    Dim names As Collection
    Dim i As Long
    Dim repRow As Long
    Dim processed As Long
    Dim skipped As Long
    Dim removedRows As Long
    Dim cleanedCells As Long
    Dim removedSheets As Long
    Dim notes As String
    Dim oldSecurity As Long
    Dim doRows As Boolean
    Dim doText As Boolean
    Dim doSheets As Boolean
    Dim doCalc As Boolean
    Dim message As String

    folderPath = {vba_literal(folder)}
    outDir = {vba_literal(output_folder)}
    reportName = {vba_literal(report_sheet)}
    doRows = {do_rows}
    doText = {do_text}
    doSheets = {do_sheets}
    doCalc = {do_calc}

    On Error GoTo Failed
    Set app = Application
    oldSecurity = app.AutomationSecurity
    app.AutomationSecurity = 1
    app.ScreenUpdating = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.StatusBar = "ClaraEasyExcel: starting..."

    If Len(folderPath) = 0 Then
        Err.Raise vbObjectError + 660, "Clara_FolderPipeline", "Please choose a folder"
    End If
    If Right$(folderPath, 1) = "\" Then folderPath = Left$(folderPath, Len(folderPath) - 1)
    If Dir(folderPath, vbDirectory) = "" Then
        Err.Raise vbObjectError + 661, "Clara_FolderPipeline", "Folder not found: " & folderPath
    End If
    If Len(outDir) = 0 Then outDir = folderPath & "\批处理结果"
    If Right$(outDir, 1) = "\" Then outDir = Left$(outDir, Len(outDir) - 1)
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    Set names = New Collection
    fileName = Dir(folderPath & "\*.xls*")
    Do While Len(fileName) > 0
        If Left$(fileName, 2) <> "~$" Then names.Add fileName
        fileName = Dir()
    Loop

    ' The report gets its own workbook so the run never touches an open
    ' workbook; it is saved into the output folder at the end.
    Set reportWb = Workbooks.Add
    Set report = reportWb.Worksheets(1)
    On Error Resume Next
    report.Name = "报告"
    On Error GoTo Failed
    report.Cells.Clear
    report.Cells(1, 1).Value = "文件"
    report.Cells(1, 2).Value = "状态"
    report.Cells(1, 3).Value = "处理说明"
    repRow = 2
    processed = 0
    skipped = 0

    For i = 1 To names.Count
        fileName = names(i)
        dotPos = InStrRev(fileName, ".")
        If dotPos > 1 Then
            srcExt = LCase$(Mid$(fileName, dotPos + 1))
            If srcExt = "xls" Or srcExt = "xlsx" Or srcExt = "xlsm" Or srcExt = "xlsb" Then
                baseName = Left$(fileName, dotPos - 1)
                outName = fileName
                suffix = 0
                Do While Dir(outDir & "\" & outName) <> ""
                    suffix = suffix + 1
                    outName = baseName & "_" & CStr(suffix) & "." & srcExt
                Loop
                fileFormat = Clara_PipelineFormat(srcExt)
                Set wb = Nothing
                On Error Resume Next
                Set wb = app.Workbooks.Open( _
                    FileName:=folderPath & "\" & fileName, ReadOnly:=True, UpdateLinks:=0)
                On Error GoTo Failed
                If wb Is Nothing Then
                    report.Cells(repRow, 1).Value = fileName
                    report.Cells(repRow, 2).Value = "跳过"
                    report.Cells(repRow, 3).Value = "无法打开"
                    repRow = repRow + 1
                    skipped = skipped + 1
                Else
                    notes = ""
                    If doCalc Then
                        app.Calculate
                        notes = notes & "重算 "
                    End If
                    If doRows Then
                        removedRows = Clara_PipelineBlankRows(wb)
                        If removedRows > 0 Then notes = notes & "删除空行" & CStr(removedRows) & " "
                    End If
                    If doText Then
                        cleanedCells = Clara_PipelineCleanText(wb)
                        If cleanedCells > 0 Then notes = notes & "清洗单元格" & CStr(cleanedCells) & " "
                    End If
                    If doSheets Then
                        removedSheets = Clara_PipelineBlankSheets(wb)
                        If removedSheets > 0 Then notes = notes & "删除空表" & CStr(removedSheets) & " "
                    End If
                    If Len(notes) = 0 Then notes = "无变化"
                    outPath = outDir & "\" & outName
                    wb.SaveAs FileName:=outPath, FileFormat:=fileFormat
                    wb.Close SaveChanges:=False
                    Set wb = Nothing
                    report.Cells(repRow, 1).Value = fileName
                    report.Cells(repRow, 2).Value = "已处理"
                    report.Cells(repRow, 3).Value = notes
                    repRow = repRow + 1
                    processed = processed + 1
                    app.StatusBar = "ClaraEasyExcel: processed " & CStr(processed) & " file(s)"
                End If
            End If
        End If
    Next i

    report.Columns.AutoFit
    reportWb.SaveAs FileName:=Clara_PipelineReportPath(outDir, reportName), FileFormat:=51
    reportWb.Close SaveChanges:=False
    Set reportWb = Nothing
    app.StatusBar = "ClaraEasyExcel: processed " & CStr(processed) & " file(s), skipped " & CStr(skipped)
    app.AutomationSecurity = oldSecurity
    app.ScreenUpdating = True
    app.DisplayAlerts = True
    app.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Set wb = Nothing
    If Not reportWb Is Nothing Then reportWb.Close SaveChanges:=False
    Set reportWb = Nothing
    app.AutomationSecurity = oldSecurity
    app.ScreenUpdating = True
    app.DisplayAlerts = True
    app.EnableEvents = True
    On Error GoTo 0
    Err.Raise vbObjectError + 669, "Clara_FolderPipeline", message
End Sub

Private Function Clara_PipelineReportPath(ByVal folder As String, ByVal baseName As String) As String
    Dim safeName As String
    Dim candidate As String
    Dim suffix As Long
    safeName = Clara_PipelineSafe(baseName)
    candidate = folder & "\" & safeName & ".xlsx"
    suffix = 1
    Do While Dir(candidate) <> ""
        suffix = suffix + 1
        If suffix > 999 Then
            Err.Raise vbObjectError + 670, "Clara_FolderPipeline", "Too many report files named " & safeName
        End If
        candidate = folder & "\" & safeName & "_" & CStr(suffix) & ".xlsx"
    Loop
    Clara_PipelineReportPath = candidate
End Function

Private Function Clara_PipelineSafe(ByVal value As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        value = Replace(value, CStr(bad(i)), "_")
    Next i
    value = Trim$(value)
    If Len(value) = 0 Then value = "报告"
    Clara_PipelineSafe = value
End Function

Private Function Clara_PipelineFormat(ByVal ext As String) As Long
    If ext = "xlsm" Then
        Clara_PipelineFormat = 52
    ElseIf ext = "xlsb" Then
        Clara_PipelineFormat = 50
    ElseIf ext = "xls" Then
        Clara_PipelineFormat = 56
    Else
        Clara_PipelineFormat = 51
    End If
End Function

Private Function Clara_PipelineBlankRows(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim src As Range
    Dim r As Long
    Dim firstRow As Long
    Dim lastRow As Long
    Dim colCount As Long
    Dim removed As Long

    For Each ws In wb.Worksheets
        If ws.Type = xlWorksheet Then
            If Not ws.ProtectContents Then
                Set src = ws.UsedRange
                If src.Cells.Count > 1 Then
                    firstRow = src.Row
                    lastRow = firstRow + src.Rows.Count - 1
                    colCount = src.Columns.Count
                    For r = lastRow To firstRow Step -1
                        If Application.WorksheetFunction.CountA(ws.Cells(r, 1).Resize(1, colCount)) = 0 Then
                            ws.Rows(r).Delete
                            removed = removed + 1
                        End If
                    Next r
                End If
            End If
        End If
    Next ws
    Clara_PipelineBlankRows = removed
End Function

Private Function Clara_PipelineCleanText(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim texts As Range
    Dim c As Range
    Dim txt As String
    Dim cleaned As Long

    For Each ws In wb.Worksheets
        If ws.Type = xlWorksheet Then
            If Not ws.ProtectContents Then
                Set texts = Nothing
                On Error Resume Next
                Set texts = ws.UsedRange.SpecialCells(xlCellTypeConstants, xlTextValues)
                On Error GoTo 0
                If Not texts Is Nothing Then
                    For Each c In texts
                        txt = Clara_PipelineText(CStr(c.Value))
                        If StrComp(txt, CStr(c.Value), vbBinaryCompare) <> 0 Then
                            c.Value = txt
                            cleaned = cleaned + 1
                        End If
                    Next c
                End If
            End If
        End If
    Next ws
    Clara_PipelineCleanText = cleaned
End Function

Private Function Clara_PipelineText(ByVal text As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim cleaned As String

    text = Replace(text, ChrW$(160), " ")
    text = Replace(text, ChrW$(12288), " ")
    cleaned = ""
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If code >= 32 Or code = 9 Or code = 10 Or code = 13 Then
            cleaned = cleaned & ch
        End If
    Next i
    text = cleaned
    text = Replace(text, vbCrLf, " ")
    text = Replace(text, vbCr, " ")
    text = Replace(text, vbLf, " ")
    text = Replace(text, vbTab, " ")
    text = Trim$(text)
    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop
    Clara_PipelineText = text
End Function

Private Function Clara_PipelineBlankSheets(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim removed As Long

    For Each ws In wb.Worksheets
        If ws.Type = xlWorksheet Then
            If ws.Visible = xlSheetVisible Then
                If Not ws.ProtectContents Then
                    If Clara_PipelineVisibleCount(wb) > 1 Then
                        If Application.WorksheetFunction.CountA(ws.UsedRange) = 0 Then
                            ws.Delete
                            removed = removed + 1
                        End If
                    End If
                End If
            End If
        End If
    Next ws
    Clara_PipelineBlankSheets = removed
End Function

Private Function Clara_PipelineVisibleCount(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim total As Long

    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then total = total + 1
    Next ws
    Clara_PipelineVisibleCount = total
End Function'''
        return module_code(
            subtitle_zh=f"批处理「{folder or '所选文件夹'}」里的工作簿并另存副本",
            subtitle_en=f"Batch-clean workbooks in {folder or 'the chosen folder'} and save copies",
            procedure="Clara_FolderPipeline",
            body=body,
        )


@register("SheetManager")
class SheetManager(VbaTemplate):
    name = "SheetManager"
    level = "advanced"
    popularity = 720
    zh_title = "工作表整理：排序、隐藏与删除"
    en_title = "Tidy worksheets: sort, hide, or delete"
    needs_workbook = False  # works on the file picked in the form
    preview_after_run = False  # the tidied file is saved; no Excel preview
    zh_desc = (
        "按名称把所有工作表升序或降序排序；也可以按名字前缀批量隐藏、恢复显示或删除工作表，"
        "并始终保留至少一个可见工作表。"
    )
    en_desc = (
        "Sorts every worksheet by name in ascending or descending order, or hides, shows, "
        "and deletes sheets by a name prefix while always keeping one visible worksheet."
    )
    zh_tips = [
        "文件框默认填入正在打开的工作簿，也支持把 Excel 文件拖进框里。",
        "文件没在 Excel 中打开时，整理完会自动保存；已在 Excel 中打开时只改动当前内容，是否保存由你决定。",
        "排序会移动工作表位置，依赖表顺序的公式或外部引用请先备份。",
        "隐藏和删除按名称前缀匹配；删除动作无法撤销，建议先另存副本。",
        "为免 Excel 报错，始终至少保留一个可见工作表。",
    ]
    en_tips = [
        "The file box defaults to the open workbook; dragging a file in works too.",
        "If the file was not open, it is saved automatically; if it was open, only the "
        "in-memory copy changes and you decide whether to save.",
        "Sorting moves sheets; back up first if formulas depend on sheet order.",
        "Hide and delete match by name prefix; deletion cannot be undone.",
        "At least one visible worksheet is always kept so Excel stays valid.",
    ]

    _ACTION_LABELS = {
        "sort_asc": ("按名称升序排序工作表", "Sort worksheets by name (A to Z)"),
        "sort_desc": ("按名称降序排序工作表", "Sort worksheets by name (Z to A)"),
        "show_all": ("显示所有工作表", "Show every worksheet"),
    }

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "source",
                "Excel 文件",
                "Excel file",
                zh_hint="默认填入最前端打开的工作簿；也可以把文件拖到这个框里",
                en_hint="Defaults to the frontmost open workbook; drag a file in too",
                required=True,
                role="excel_file",
                autofill_source=True,
            ),
            VbaArg(
                "action",
                "操作",
                "Action",
                kind="choice",
                default="sort_asc",
                choices=[
                    ("sort_asc", "按名称升序排序", "Sort by name (A to Z)"),
                    ("sort_desc", "按名称降序排序", "Sort by name (Z to A)"),
                    ("hide_prefix", "隐藏指定前缀的工作表", "Hide sheets with a prefix"),
                    ("show_all", "显示所有工作表", "Show every worksheet"),
                    ("delete_prefix", "删除指定前缀的工作表", "Delete sheets with a prefix"),
                ],
            ),
            VbaArg(
                "prefix",
                "工作表名前缀",
                "Sheet name prefix",
                zh_hint="隐藏或删除时必填，例如「临时」",
                en_hint="Required for hide/delete, e.g. temp",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        source = str(values.get("source", "")).strip()
        if not source:
            errors.append(
                "请选择要整理的 Excel 文件（可直接拖入）/ Choose the Excel file to tidy"
            )
        elif not Path(source).is_file():
            errors.append("找不到这个 Excel 文件 / This Excel file does not exist")
        elif Path(source).suffix.lower() not in (".xlsx", ".xlsm", ".xlsb", ".xls"):
            errors.append(
                "文件必须是 .xlsx / .xlsm / .xlsb / .xls / "
                "The file must be an .xlsx, .xlsm, .xlsb or .xls workbook"
            )
        action = str(values.get("action", "sort_asc")).strip().lower()
        if action not in (
            "sort_asc",
            "sort_desc",
            "hide_prefix",
            "show_all",
            "delete_prefix",
        ):
            errors.append("请选择有效的操作 / Choose a valid action")
        prefix = str(values.get("prefix", "")).strip()
        if action in ("hide_prefix", "delete_prefix") and not prefix:
            errors.append(
                "按前缀隐藏或删除时请填写工作表名前缀 / "
                "Provide a sheet-name prefix for hide/delete"
            )
        return errors

    def build(self, **kwargs) -> str:
        source = str(kwargs.get("source", "")).strip()
        action = str(kwargs.get("action", "sort_asc")).strip().lower()
        if action not in (
            "sort_asc",
            "sort_desc",
            "hide_prefix",
            "show_all",
            "delete_prefix",
        ):
            action = "sort_asc"
        prefix = str(kwargs.get("prefix", "")).strip()
        if action == "hide_prefix":
            zh_action = f"隐藏以「{prefix}」开头的工作表"
            en_action = f"Hide worksheets whose name starts with {prefix}"
        elif action == "delete_prefix":
            zh_action = f"删除以「{prefix}」开头的工作表"
            en_action = f"Delete worksheets whose name starts with {prefix}"
        else:
            zh_action, en_action = self._ACTION_LABELS[action]
        body = rf'''Public Sub Clara_SheetManager()
    Dim wb As Workbook
    Dim srcWb As Workbook
    Dim ws As Worksheet
    Dim firstWs As Worksheet
    Dim secondWs As Worksheet
    Dim actionName As String
    Dim prefixText As String
    Dim sourcePath As String
    Dim openedHere As Boolean
    Dim i As Long
    Dim j As Long
    Dim total As Long
    Dim visibleCount As Long
    Dim changed As Long
    Dim message As String

    actionName = {vba_literal(action)}
    prefixText = {vba_literal(prefix)}
    sourcePath = {vba_literal(source)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: tidying worksheets..."

    If Len(sourcePath) = 0 Then
        Err.Raise vbObjectError + 670, "Clara_SheetManager", "Please choose the Excel file to tidy"
    End If
    Set srcWb = Clara_SheetFindOpen(sourcePath)
    openedHere = srcWb Is Nothing
    If openedHere Then
        On Error Resume Next
        Set srcWb = Workbooks.Open(FileName:=sourcePath, UpdateLinks:=0)
        On Error GoTo Failed
    End If
    If srcWb Is Nothing Then
        Err.Raise vbObjectError + 671, "Clara_SheetManager", "Cannot open " & sourcePath
    End If
    Set wb = srcWb

    total = wb.Worksheets.Count
    If total = 0 Then
        Err.Raise vbObjectError + 672, "Clara_SheetManager", "The workbook has no worksheets"
    End If
    visibleCount = Clara_SheetVisibleCount(wb)

    If actionName = "sort_asc" Or actionName = "sort_desc" Then
        If total > 1 Then
            For i = 1 To total - 1
                For j = 1 To total - i
                    Set firstWs = wb.Worksheets(j)
                    Set secondWs = wb.Worksheets(j + 1)
                    If Clara_SheetOutOfOrder(firstWs.Name, secondWs.Name, actionName) Then
                        secondWs.Move Before:=firstWs
                        changed = changed + 1
                    End If
                Next j
            Next i
        End If
    ElseIf actionName = "hide_prefix" Then
        If Len(prefixText) = 0 Then
            Err.Raise vbObjectError + 673, "Clara_SheetManager", "Please provide a sheet name prefix"
        End If
        For i = total To 1 Step -1
            Set ws = wb.Worksheets(i)
            If Left$(ws.Name, Len(prefixText)) = prefixText Then
                If ws.Visible = xlSheetVisible Then
                    If visibleCount > 1 Then
                        ws.Visible = xlSheetHidden
                        visibleCount = visibleCount - 1
                        changed = changed + 1
                    End If
                End If
            End If
        Next i
    ElseIf actionName = "show_all" Then
        For i = 1 To total
            Set ws = wb.Worksheets(i)
            If ws.Visible <> xlSheetVisible Then
                ws.Visible = xlSheetVisible
                changed = changed + 1
            End If
        Next i
    ElseIf actionName = "delete_prefix" Then
        If Len(prefixText) = 0 Then
            Err.Raise vbObjectError + 674, "Clara_SheetManager", "Please provide a sheet name prefix"
        End If
        For i = total To 1 Step -1
            Set ws = wb.Worksheets(i)
            If Left$(ws.Name, Len(prefixText)) = prefixText Then
                If wb.Worksheets.Count > 1 Then
                    If ws.Visible = xlSheetVisible Then
                        If visibleCount > 1 Then
                            ws.Delete
                            visibleCount = visibleCount - 1
                            changed = changed + 1
                        End If
                    Else
                        ws.Delete
                        changed = changed + 1
                    End If
                End If
            End If
        Next i
    Else
        Err.Raise vbObjectError + 675, "Clara_SheetManager", "Unknown action: " & actionName
    End If

    message = "ClaraEasyExcel: " & CStr(changed) & " worksheet change(s)"
    Application.StatusBar = message
    ' A workbook opened just for this run is saved and closed so the tidy-up
    ' sticks; a workbook that was already open keeps its unsaved state.
    If openedHere Then
        srcWb.Save
        srcWb.Close SaveChanges:=False
    End If
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If openedHere And Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 679, "Clara_SheetManager", message
End Sub

Private Function Clara_SheetFindOpen(ByVal fullName As String) As Workbook
    ' A file already open in Excel is used as-is and left open afterwards.
    Dim openWb As Workbook
    On Error Resume Next
    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, fullName, vbTextCompare) = 0 Then
            Set Clara_SheetFindOpen = openWb
            Exit For
        End If
    Next openWb
    On Error GoTo 0
End Function

Private Function Clara_SheetOutOfOrder(ByVal aName As String, ByVal bName As String, ByVal mode As String) As Boolean
    Dim diff As Long

    diff = StrComp(aName, bName, vbTextCompare)
    If mode = "sort_desc" Then
        Clara_SheetOutOfOrder = (diff < 0)
    Else
        Clara_SheetOutOfOrder = (diff > 0)
    End If
End Function

Private Function Clara_SheetVisibleCount(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim total As Long

    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then total = total + 1
    Next ws
    Clara_SheetVisibleCount = total
End Function'''
        return module_code(
            subtitle_zh=zh_action,
            subtitle_en=en_action,
            procedure="Clara_SheetManager",
            body=body,
        )


@register("FixTextNumbers")
class FixTextNumbers(VbaTemplate):
    name = "FixTextNumbers"
    level = "advanced"
    popularity = 740
    zh_title = "修正文本型数字与日期"
    en_title = "Convert text numbers and dates"
    zh_desc = (
        "把以文本形式保存的数字和日期改回真正的数值/日期，方便求和与筛选；"
        "会跳过以 0 开头的编号，避免丢失前导零。也能反向：把选定区域的数字与日期全部变成文本。"
    )
    en_desc = (
        "Turns numbers and dates stored as text back into real values so sums and filters "
        "work; codes with a leading zero are skipped to keep their zeros. Also works in "
        "reverse: turn numbers and dates into text."
    )
    zh_tips = [
        "可以只处理一张表或其局部区域，留空则处理所有可见工作表。",
        "以 0 开头的编号（如 00123）会跳过，不会被转成数字。",
        "日期要求至少 8 位且含 -、/ 或「年」，普通的一串数字不会被当作日期。",
        "把「处理方向」选成「全部转成文本」就是反向操作：数值、日期都写成文本，公式不动。",
    ]
    en_tips = [
        "Process one sheet or a sub-range; leave both blank to handle every visible sheet.",
        "Codes starting with 0 (e.g. 00123) are skipped so leading zeros survive.",
        "Dates need at least 8 characters plus - / or 年; plain digit runs are not dates.",
        "Pick 「Everything → text」 to reverse it: numbers and dates become text, formulas stay.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示所有可见工作表",
                en_hint="Leave blank to process every visible worksheet",
            ),
            VbaArg(
                "range",
                "处理区域",
                "Range",
                zh_hint="如 A1:D500；留空表示整张已用区域",
                en_hint="e.g. A1:D500; leave blank for the used range",
            ),
            VbaArg(
                "mode",
                "处理方向",
                "Direction",
                kind="choice",
                default="to_value",
                choices=[
                    ("to_value", "文本 → 数值 / 日期", "Text → numbers and dates"),
                    ("to_text", "全部转成文本（反向）", "Everything → text (reverse)"),
                ],
                zh_hint="反向操作：数字和日期都变成文本，方便按原样导出或保留前导零",
                en_hint="Reverse: numbers and dates become text, e.g. to keep "
                "leading zeros or export as-is",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append(
                "工作表名称不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                "Use a sheet name without \\ / ? * [ ] : and no more than 28 characters"
            )
        address = str(values.get("range", "")).strip()
        if address and not re.fullmatch(_RANGE_PATTERN, address):
            errors.append(
                "区域格式不正确，请用 A1:B9、A:A 或 3:9 / Use a range like A1:B9, A:A, or 3:9"
            )
        mode = str(values.get("mode", "to_value")).strip()
        if mode not in ("to_value", "to_text"):
            errors.append(
                "处理方向只能是 to_value 或 to_text / "
                "Direction must be to_value or to_text"
            )
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("range", "")).strip()
        mode = str(kwargs.get("mode", "to_value")).strip() or "to_value"
        to_text = mode == "to_text"
        if to_text:
            if sheet:
                zh_subtitle = f"把「{sheet}」里的数字与日期都变成文本"
                en_subtitle = f"Turn numbers and dates in {sheet} into text"
            else:
                zh_subtitle = "把所有可见工作表中的数字与日期都变成文本"
                en_subtitle = "Turn numbers and dates on every visible sheet into text"
        elif sheet:
            zh_subtitle = f"修正「{sheet}」里的文本型数字与日期"
            en_subtitle = f"Fix text numbers and dates in {sheet}"
        else:
            zh_subtitle = "修正所有可见工作表中的文本型数字与日期"
            en_subtitle = "Fix text numbers and dates on every visible sheet"
        body = rf'''Public Sub Clara_FixTextNumbers()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim sourceName As String
    Dim address As String
    Dim modeName As String
    Dim numberFixes As Long
    Dim dateFixes As Long
    Dim textFixes As Long
    Dim sheetCount As Long
    Dim i As Long
    Dim message As String

    sourceName = {vba_literal(sheet)}
    address = {vba_literal(address)}
    modeName = {vba_literal(mode)}

    On Error GoTo Failed
    Set wb = ThisWorkbook
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: working on numbers, dates and text..."

    If Len(sourceName) = 0 Then
        For i = 1 To wb.Worksheets.Count
            Set ws = wb.Worksheets(i)
            If ws.Type = xlWorksheet Then
                If ws.Visible = xlSheetVisible Then
                    If Not ws.ProtectContents Then
                        If modeName = "to_text" Then
                            Clara_TextSheet ws, address, textFixes
                        Else
                            Clara_FixSheetText ws, address, numberFixes, dateFixes
                        End If
                        sheetCount = sheetCount + 1
                    End If
                End If
            End If
        Next i
    Else
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Worksheets(sourceName)
        On Error GoTo Failed
        If ws Is Nothing Then
            Err.Raise vbObjectError + 680, "Clara_FixTextNumbers", "Worksheet not found: " & sourceName
        End If
        If ws.Type <> xlWorksheet Then
            Err.Raise vbObjectError + 681, "Clara_FixTextNumbers", "Not a worksheet: " & sourceName
        End If
        If ws.ProtectContents Then
            Err.Raise vbObjectError + 682, "Clara_FixTextNumbers", "Worksheet is protected: " & sourceName
        End If
        If modeName = "to_text" Then
            Clara_TextSheet ws, address, textFixes
        Else
            Clara_FixSheetText ws, address, numberFixes, dateFixes
        End If
        sheetCount = 1
    End If

    If modeName = "to_text" Then
        message = CStr(sheetCount) & " sheet(s), " & CStr(textFixes) & " cell(s) turned into text"
    Else
        message = CStr(sheetCount) & " sheet(s), " & CStr(numberFixes) & " number(s), "
        message = message & CStr(dateFixes) & " date(s)"
    End If
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    On Error GoTo 0
    Err.Raise vbObjectError + 689, "Clara_FixTextNumbers", message
End Sub

Private Sub Clara_FixSheetText(ByVal ws As Worksheet, ByVal address As String, _
        ByRef numberFixes As Long, ByRef dateFixes As Long)
    Dim target As Range
    Dim texts As Range
    Dim c As Range
    Dim txt As String

    If Len(address) = 0 Then
        Set target = ws.UsedRange
    Else
        Set target = Nothing
        On Error Resume Next
        Set target = ws.Range(address)
        On Error GoTo 0
        If target Is Nothing Then Exit Sub
        Set target = Application.Intersect(target, ws.UsedRange)
        If target Is Nothing Then Exit Sub
    End If

    Set texts = Nothing
    On Error Resume Next
    Set texts = target.SpecialCells(xlCellTypeConstants, xlTextValues)
    On Error GoTo 0
    If texts Is Nothing Then Exit Sub
    Set texts = Application.Intersect(texts, target)
    If texts Is Nothing Then Exit Sub

    For Each c In texts
        txt = Trim$(CStr(c.Value))
        If Len(txt) > 0 Then
            If Clara_LooksLikeNumber(txt) Then
                c.Value = CDbl(txt)
                numberFixes = numberFixes + 1
            ElseIf Clara_LooksLikeDate(txt) Then
                c.NumberFormat = "yyyy-mm-dd"
                c.Value = CDate(txt)
                dateFixes = dateFixes + 1
            End If
        End If
    Next c
End Sub

Private Sub Clara_TextSheet(ByVal ws As Worksheet, ByVal address As String, _
        ByRef converted As Long)
    Dim target As Range
    Dim c As Range
    Dim value As Variant
    Dim written As String

    If Len(address) = 0 Then
        Set target = ws.UsedRange
    Else
        Set target = Nothing
        On Error Resume Next
        Set target = ws.Range(address)
        On Error GoTo 0
        If target Is Nothing Then Exit Sub
        Set target = Application.Intersect(target, ws.UsedRange)
        If target Is Nothing Then Exit Sub
    End If

    ' Text format per cell, after reading its value: the format has to change
    ' first so what we write stays text, but a date must be read before its
    ' format is replaced or it comes back as a serial number.
    For Each c In target
        If c.HasFormula Then
            c.NumberFormat = "@"
        Else
            value = c.Value
            written = ""
            If VarType(value) <> vbEmpty And VarType(value) <> vbError Then
                written = Clara_TextOf(value)
            End If
            c.NumberFormat = "@"
            If Len(written) > 0 Then
                c.Value = written
                converted = converted + 1
            End If
        End If
    Next c
End Sub

Private Function Clara_TextOf(ByVal value As Variant) As String
    Select Case VarType(value)
        Case vbDate
            Clara_TextOf = Format$(value, "yyyy-mm-dd")
        Case vbDouble, vbSingle, vbCurrency, vbDecimal, vbInteger, vbLong
            Clara_TextOf = CStr(value)
        Case Else
            Clara_TextOf = Trim$(CStr(value))
    End Select
End Function

Private Function Clara_LooksLikeNumber(ByVal text As String) As Boolean
    If Len(text) > 1 Then
        If Left$(text, 1) = "0" Then
            If Mid$(text, 2, 1) <> "." Then Exit Function
        End If
    End If
    Clara_LooksLikeNumber = IsNumeric(text)
End Function

Private Function Clara_LooksLikeDate(ByVal text As String) As Boolean
    If Len(text) < 8 Then Exit Function
    If InStr(text, "-") = 0 Then
        If InStr(text, "/") = 0 Then
            If InStr(text, ChrW$(24180)) = 0 Then Exit Function
        End If
    End If
    Clara_LooksLikeDate = IsDate(text)
End Function'''
        return module_code(
            subtitle_zh=zh_subtitle,
            subtitle_en=en_subtitle,
            procedure="Clara_FixTextNumbers",
            body=body,
        )


@register("ConditionalRows")
class ConditionalRows(VbaTemplate):
    name = "ConditionalRows"
    level = "advanced"
    popularity = 760
    zh_title = "按条件删除或插入行"
    en_title = "Delete or insert rows by a condition"
    zh_desc = (
        "按指定列的取值条件（等于、不等于、大于、小于、包含、为空、不为空）"
        "批量删除整行，或在匹配行上方插入若干空行。"
    )
    en_desc = (
        "Matches values in one column (equals, not equals, greater, less, contains, "
        "blank, not blank), then deletes those rows or inserts blank rows above them."
    )
    zh_tips = [
        "表头行数内的行不参与判断，例如 1 表示首行是表头。",
        "删除动作无法撤销，建议先另存副本；插行是在匹配行上方插入。",
        "大于/小于会优先按数字比较，两边不都是数字时再按文本比较。",
    ]
    en_tips = [
        "Rows inside the header count are skipped, e.g. 1 means the first row is a header.",
        "Deletion cannot be undone — save a copy first; insertion goes above matches.",
        "Greater/less compare numbers when both sides are numeric, otherwise text.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表名称",
                "Worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "column",
                "判断列",
                "Column",
                default="A",
                required=True,
                zh_hint="只看这一列的值，如 A 或 AB",
                en_hint="Only this column is checked, e.g. A or AB",
            ),
            VbaArg(
                "operator",
                "比较方式",
                "Comparison",
                kind="choice",
                default="eq",
                choices=[
                    ("eq", "等于", "Equals"),
                    ("ne", "不等于", "Does not equal"),
                    ("gt", "大于", "Greater than"),
                    ("lt", "小于", "Less than"),
                    ("contains", "包含", "Contains"),
                    ("blank", "为空", "Is blank"),
                    ("notblank", "不为空", "Is not blank"),
                ],
            ),
            VbaArg(
                "value",
                "比较值",
                "Value",
                zh_hint="选择「为空/不为空」时可留空",
                en_hint="Blank is fine for Is blank / Is not blank",
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="这些行不参与判断，如 1",
                en_hint="These rows are skipped, e.g. 1",
            ),
            VbaArg(
                "action",
                "处理方式",
                "Action",
                kind="choice",
                default="delete",
                choices=[
                    ("delete", "删除匹配的整行", "Delete matching rows"),
                    ("insert_before", "在匹配行上方插入空行", "Insert blank rows above matches"),
                ],
            ),
            VbaArg(
                "count",
                "插入行数",
                "Insert count",
                default="1",
                zh_hint="仅插行时生效，如 2",
                en_hint="Only used when inserting, e.g. 2",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append(
                "工作表名称不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                "Use a sheet name without \\ / ? * [ ] : and no more than 28 characters"
            )
        column = str(values.get("column", "")).strip()
        column_error = _column_error(column)
        if column_error:
            errors.append(column_error)
        operator = str(values.get("operator", "eq")).strip().lower()
        if operator not in (
            "eq",
            "ne",
            "gt",
            "lt",
            "contains",
            "blank",
            "notblank",
        ):
            errors.append("请选择有效的比较方式 / Choose a valid comparison")
        value = str(values.get("value", "")).strip()
        if operator not in ("blank", "notblank") and not value:
            errors.append("请填写比较值 / Provide a value to compare")
        header = str(values.get("header_rows", "1")).strip()
        if not header.isdigit():
            errors.append("表头行数请填 0 或正整数 / Header rows must be 0 or a positive integer")
        action = str(values.get("action", "delete")).strip().lower()
        if action not in ("delete", "insert_before"):
            errors.append("请选择有效的处理方式 / Choose a valid action")
        if action == "insert_before":
            count = str(values.get("count", "1")).strip()
            if not count.isdigit() or not 1 <= int(count) <= 100:
                errors.append("插入行数请填 1–100 / Insert count must be 1-100")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        column = str(kwargs.get("column", "A")).strip().upper() or "A"
        operator = str(kwargs.get("operator", "eq")).strip().lower()
        if operator not in ("eq", "ne", "gt", "lt", "contains", "blank", "notblank"):
            operator = "eq"
        value = str(kwargs.get("value", "")).strip()
        header = str(kwargs.get("header_rows", "1")).strip()
        header_rows = int(header) if header.isdigit() else 1
        action = str(kwargs.get("action", "delete")).strip().lower()
        insert_count = 1
        if action == "insert_before":
            count = str(kwargs.get("count", "1")).strip()
            if count.isdigit() and 1 <= int(count) <= 100:
                insert_count = int(count)
        do_delete = action != "insert_before"
        if do_delete:
            zh_action = f"删除 {column} 列满足条件的整行"
            en_action = f"Delete rows that match a condition in column {column}"
        else:
            zh_action = f"在 {column} 列匹配行上方插入 {insert_count} 行"
            en_action = f"Insert {insert_count} blank row(s) above matches in column {column}"
        body = rf'''Public Sub Clara_ConditionalRows()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim sourceName As String
    Dim colLetter As String
    Dim opName As String
    Dim cmpText As String
    Dim insertCount As Long
    Dim headerRows As Long
    Dim doDelete As Boolean
    Dim colIndex As Long
    Dim firstRow As Long
    Dim lastRow As Long
    Dim r As Long
    Dim changed As Long
    Dim message As String

    sourceName = {vba_literal(sheet)}
    colLetter = {vba_literal(column)}
    opName = {vba_literal(operator)}
    cmpText = {vba_literal(value)}
    headerRows = {header_rows}
    doDelete = {do_delete}
    insertCount = {insert_count}

    On Error GoTo Failed
    Set wb = ThisWorkbook
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: scanning rows..."

    If Len(sourceName) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sourceName)
    End If
    If ws.Type <> xlWorksheet Then
        Err.Raise vbObjectError + 690, "Clara_ConditionalRows", "Not a worksheet: " & ws.Name
    End If
    If ws.ProtectContents Then
        Err.Raise vbObjectError + 691, "Clara_ConditionalRows", "Worksheet is protected: " & ws.Name
    End If

    colIndex = ws.Range(colLetter & "1").Column
    lastRow = ws.Cells(ws.Rows.Count, colIndex).End(xlUp).Row
    firstRow = headerRows + 1
    If lastRow >= firstRow Then
        If doDelete Then
            For r = lastRow To firstRow Step -1
                If Clara_RowMatches(ws.Cells(r, colIndex).Value, opName, cmpText) Then
                    ws.Rows(r).Delete
                    changed = changed + 1
                End If
            Next r
        Else
            For r = lastRow To firstRow Step -1
                If Clara_RowMatches(ws.Cells(r, colIndex).Value, opName, cmpText) Then
                    ws.Rows(r).Resize(insertCount).Insert Shift:=xlDown
                    changed = changed + insertCount
                End If
            Next r
        End If
    End If

    message = CStr(changed) & " row(s) changed on " & ws.Name
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    On Error GoTo 0
    Err.Raise vbObjectError + 699, "Clara_ConditionalRows", message
End Sub

Private Function Clara_RowMatches(ByVal rawVal As Variant, ByVal opName As String, ByVal goal As String) As Boolean
    Dim text As String
    Dim diff As Long

    text = Trim$(CStr(rawVal))
    If opName = "blank" Then
        Clara_RowMatches = (Len(text) = 0)
        Exit Function
    End If
    If opName = "notblank" Then
        Clara_RowMatches = (Len(text) > 0)
        Exit Function
    End If
    If opName = "contains" Then
        Clara_RowMatches = (InStr(1, text, goal, vbTextCompare) > 0)
        Exit Function
    End If
    If opName = "ne" Then
        Clara_RowMatches = (StrComp(text, goal, vbTextCompare) <> 0)
        Exit Function
    End If
    If opName = "gt" Or opName = "lt" Then
        If IsNumeric(text) Then
            If IsNumeric(goal) Then
                If opName = "gt" Then
                    Clara_RowMatches = (CDbl(text) > CDbl(goal))
                Else
                    Clara_RowMatches = (CDbl(text) < CDbl(goal))
                End If
                Exit Function
            End If
        End If
        diff = StrComp(text, goal, vbTextCompare)
        If opName = "gt" Then
            Clara_RowMatches = (diff > 0)
        Else
            Clara_RowMatches = (diff < 0)
        End If
        Exit Function
    End If
    Clara_RowMatches = (StrComp(text, goal, vbTextCompare) = 0)
End Function'''
        return module_code(
            subtitle_zh=zh_action,
            subtitle_en=en_action,
            procedure="Clara_ConditionalRows",
            body=body,
        )


@register("SheetIndex")
class SheetIndex(VbaTemplate):
    name = "SheetIndex"
    level = "advanced"
    popularity = 780
    zh_title = "生成工作表Sheet目录超链接"
    en_title = "Build a clickable worksheet index"
    zh_desc = (
        "在当前工作簿里重建一张目录表，为每个可见工作表生成可点击的超链接；"
        "重复运行会先清空旧目录再生成，不会产生重复条目。"
    )
    en_desc = (
        "Rebuilds an index sheet with one clickable hyperlink per visible worksheet; "
        "running it again clears the old index first, so entries never pile up."
    )
    zh_tips = [
        "目录表不存在时会自动新建并放到最前面，已存在时原地重建。",
        "隐藏的工作表不会进入目录，目录表自身也不会列进去。",
        "工作表名里的单引号会自动转义，链接仍然有效。",
    ]
    en_tips = [
        "A missing index sheet is created in front; an existing one is rebuilt in place.",
        "Hidden worksheets are skipped, and the index sheet never links to itself.",
        "Single quotes in sheet names are escaped automatically so links still work.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "index_sheet",
                "目录表名称",
                "Index sheet name",
                default="目录",
                required=True,
                zh_hint="例如「目录」或「导航」",
                en_hint="e.g. Index or Navigation",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        index_sheet = str(values.get("index_sheet", "")).strip()
        if _bad_sheet_name(index_sheet):
            return [
                "目录表名称不能为空、不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                "Use a non-empty name without \\ / ? * [ ] : and no more than 28 characters"
            ]
        return []

    def build(self, **kwargs) -> str:
        index_sheet = str(kwargs.get("index_sheet", "")).strip() or "目录"
        body = rf'''Public Sub Clara_SheetIndex()
    Dim wb As Workbook
    Dim indexWs As Worksheet
    Dim ws As Worksheet
    Dim anchorCell As Range
    Dim indexName As String
    Dim rowIndex As Long
    Dim message As String

    indexName = {vba_literal(index_sheet)}

    On Error GoTo Failed
    Set wb = ThisWorkbook
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: building sheet index..."

    Set indexWs = Nothing
    On Error Resume Next
    Set indexWs = wb.Worksheets(indexName)
    On Error GoTo Failed
    If indexWs Is Nothing Then
        Set indexWs = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        indexWs.Name = indexName
    Else
        If indexWs.Type <> xlWorksheet Then
            Err.Raise vbObjectError + 700, "Clara_SheetIndex", "Not a worksheet: " & indexName
        End If
    End If

    indexWs.Cells.Clear
    indexWs.Cells(1, 1).Value = "工作表"
    indexWs.Rows(1).Font.Bold = True

    rowIndex = 2
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, indexName, vbTextCompare) <> 0 Then
            If ws.Type = xlWorksheet Then
                If ws.Visible = xlSheetVisible Then
                    Set anchorCell = indexWs.Cells(rowIndex, 1)
                    anchorCell.Value = ws.Name
                    indexWs.Hyperlinks.Add Anchor:=anchorCell, Address:="", _
                        SubAddress:=Clara_IndexSubAddress(ws.Name), _
                        TextToDisplay:=ws.Name
                    rowIndex = rowIndex + 1
                End If
            End If
        End If
    Next ws

    indexWs.Columns(1).AutoFit
    message = CStr(rowIndex - 2) & " sheet(s) listed"
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    On Error GoTo 0
    Err.Raise vbObjectError + 709, "Clara_SheetIndex", message
End Sub

Private Function Clara_IndexSubAddress(ByVal sheetName As String) As String
    Clara_IndexSubAddress = "'" & Replace(sheetName, "'", "''") & "'!A1"
End Function'''
        return module_code(
            subtitle_zh=f"生成「{index_sheet}」工作表目录",
            subtitle_en=f"Build a clickable index on {index_sheet}",
            procedure="Clara_SheetIndex",
            body=body,
        )


@register("PaySlips")
class PaySlips(VbaTemplate):
    name = "PaySlips"
    level = "advanced"
    popularity = 800
    zh_title = "工资条：每条记录重复表头"
    en_title = "Pay slips: repeat the header for each record"
    zh_desc = (
        "把工资表按人展开成工资条：每人依次复制表头、数据行和一行空白，"
        "结果写入新工作表，原始数据保持不变。"
    )
    en_desc = (
        "Expands a payroll table into pay slips: each record is preceded by the header "
        "rows and followed by a blank row, written to a new sheet; the source stays intact."
    )
    zh_tips = [
        "表头行数可设为 1 或更多，多行表头会为每条记录完整重复。",
        "结果表每次运行都会先清空再写入，重复执行不会累积旧内容。",
        "结果表保留原表的字体、边框和文本/数字格式；完全空白的数据行会被跳过。",
    ]
    en_tips = [
        "Header rows can be one or more; multi-row headers are repeated for every record.",
        "The target sheet is cleared on every run, so old output never piles up.",
        "Output keeps source fonts, borders, and text/number formats; blank rows are skipped.",
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工资表名称",
                "Payroll worksheet",
                zh_hint="留空表示当前活动工作表",
                en_hint="Leave blank to use the active worksheet",
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="每条记录前重复这些行，如 1",
                en_hint="Repeated above each record, e.g. 1",
            ),
            VbaArg(
                "target",
                "工资条表名",
                "Pay-slip sheet name",
                default="工资条",
                required=True,
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append(
                "工资表名称不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                "Use a sheet name without \\ / ? * [ ] : and no more than 28 characters"
            )
        target = str(values.get("target", "")).strip()
        if _bad_sheet_name(target):
            errors.append(
                "工资条表名不能为空、不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                "Use a non-empty name without \\ / ? * [ ] : and no more than 28 characters"
            )
        elif sheet and target.lower() == sheet.lower():
            errors.append("工资条表名不能与工资表相同 / The pay-slip sheet must differ from the source")
        header = str(values.get("header_rows", "1")).strip()
        if not header.isdigit() or not 1 <= int(header) <= 10:
            errors.append("表头行数请填 1–10 / Header rows must be 1-10")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        target = str(kwargs.get("target", "")).strip() or "工资条"
        header = str(kwargs.get("header_rows", "1")).strip()
        header_rows = int(header) if header.isdigit() and 1 <= int(header) <= 10 else 1
        if sheet:
            zh_subtitle = f"按「{sheet}」生成工资条到「{target}」"
            en_subtitle = f"Build pay slips from {sheet} into {target}"
        else:
            zh_subtitle = f"按当前表生成工资条到「{target}」"
            en_subtitle = f"Build pay slips from the active sheet into {target}"
        body = rf'''Public Sub Clara_PaySlips()
    Dim wb As Workbook
    Dim src As Worksheet
    Dim dst As Worksheet
    Dim sourceName As String
    Dim targetName As String
    Dim headerRows As Long
    Dim firstRow As Long
    Dim lastRow As Long
    Dim firstCol As Long
    Dim lastCol As Long
    Dim colCount As Long
    Dim r As Long
    Dim t As Long
    Dim h As Long
    Dim c As Long
    Dim count As Long
    Dim message As String

    sourceName = {vba_literal(sheet)}
    targetName = {vba_literal(target)}
    headerRows = {header_rows}

    On Error GoTo Failed
    Set wb = ThisWorkbook
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: building pay slips..."

    If Len(sourceName) = 0 Then
        Set src = wb.ActiveSheet
    Else
        Set src = wb.Worksheets(sourceName)
    End If
    If src.Type <> xlWorksheet Then
        Err.Raise vbObjectError + 710, "Clara_PaySlips", "Not a worksheet: " & src.Name
    End If
    If StrComp(src.Name, targetName, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 711, "Clara_PaySlips", "Pay-slip sheet must differ from the source"
    End If

    firstRow = headerRows + 1
    lastRow = src.UsedRange.Row + src.UsedRange.Rows.Count - 1
    If lastRow < firstRow Then
        Err.Raise vbObjectError + 712, "Clara_PaySlips", "No data rows after the header"
    End If
    firstCol = src.UsedRange.Column
    lastCol = firstCol + src.UsedRange.Columns.Count - 1
    colCount = lastCol - firstCol + 1

    Set dst = Nothing
    On Error Resume Next
    Set dst = wb.Worksheets(targetName)
    On Error GoTo Failed
    If dst Is Nothing Then
        Set dst = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        dst.Name = targetName
    Else
        If dst.Type <> xlWorksheet Then
            Err.Raise vbObjectError + 713, "Clara_PaySlips", "Not a worksheet: " & targetName
        End If
        dst.Cells.Clear
    End If

    t = 1
    For r = firstRow To lastRow
        If Application.WorksheetFunction.CountA(src.Cells(r, firstCol).Resize(1, colCount)) > 0 Then
            For h = 1 To headerRows
                src.Cells(h, firstCol).Resize(1, colCount).Copy
                dst.Cells(t, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
                dst.Cells(t, 1).PasteSpecial Paste:=xlPasteFormats
                dst.Rows(t).RowHeight = src.Rows(h).RowHeight
                t = t + 1
            Next h
            src.Cells(r, firstCol).Resize(1, colCount).Copy
            dst.Cells(t, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
            dst.Cells(t, 1).PasteSpecial Paste:=xlPasteFormats
            dst.Rows(t).RowHeight = src.Rows(r).RowHeight
            t = t + 2
            count = count + 1
        End If
    Next r
    Application.CutCopyMode = False
    For c = 1 To colCount
        dst.Columns(c).ColumnWidth = src.Columns(firstCol + c - 1).ColumnWidth
    Next c
    message = CStr(count) & " pay slip(s) written to " & targetName
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    On Error GoTo 0
    Err.Raise vbObjectError + 719, "Clara_PaySlips", message
End Sub'''
        return module_code(
            subtitle_zh=zh_subtitle,
            subtitle_en=en_subtitle,
            procedure="Clara_PaySlips",
            body=body,
        )


@register("MoveColumnsToSheet")
class MoveColumnsToSheet(VbaTemplate):
    name = "MoveColumnsToSheet"
    level = "intermediate"
    popularity = 610
    zh_title = "一列或多列数据移动到新表"
    en_title = "Move one or more columns into another table"
    zh_desc = (
        "把 A 表（源表）的一列或多列数据，按行顺序写入 B 表（新表）指定的列。"
        "可沿用 A 表的格式，也可保留 B 表自己的格式；设置能导出成配置文件，下次导入即可复用。"
    )
    en_desc = (
        "Copies one or more columns from table A row by row into the columns you pick in "
        "table B. Keep A's formatting or B's own; settings can be exported to a file and "
        "imported again later."
    )
    zh_tips = [
        "把 Excel 文件从资源管理器拖到文件框里即可填入路径。",
        "只搬运数据，不复制 A 表表头，也不改动 A 表本身。",
        "A 表表头下面的第 1 行数据写到 B 表表头下面的第 1 行，依次对齐。",
        "列可以写多个，如 B,D 或 B:D；A 表列数和 B 表列数要一样多。",
        "B 表没在 Excel 中打开时会自动保存；已打开时只改当前内容，是否保存由你决定。",
        "「写入文件」选「创造新文件」时，会先复制一份 B 表再写入 B 表所在文件夹的「移动结果」，B 文件保持原样。",
        "运行结束后结果会留在 Excel 里供你查看：直接写入时是 B 表，新建文件时是「移动结果」。",
        "预览窗口还开着时，从文件夹直接打开同名文件会提示「只读／正在编辑」，先关掉预览窗口再打开即可。",
        "调好一次后点「导出配置文件」，下次点「导入配置文件」就把路径和列号填回来。",
    ]
    en_tips = [
        "Drag a file from Explorer into a file box to fill in its path.",
        "Only data is copied: A's header row is not repeated and A itself is untouched.",
        "Row 1 below A's header goes to row 1 below B's header, and so on.",
        "Multiple columns are fine, e.g. B,D or B:D; A and B must list the same count.",
        "B is saved automatically when it was closed; an open B only changes in memory.",
        "With “create a new file”, B is copied first and the data goes into a 移动结果 file "
        "beside B, so B itself stays as it was.",
        "The result stays open in Excel after the run: B when writing directly, the new "
        "移动结果 file when creating one.",
        "While that preview is open, opening the same file from Explorer asks for "
        "read-only — close the preview window first.",
        "Export the settings once, then import the file next time to restore every field.",
    ]

    needs_workbook = False
    preview_after_run = True  # the result workbook is left open to be checked
    supports_config = True
    form_columns = [
        ["file_a", "sheet_a", "columns_a", "header_rows_a"],
        ["file_b", "sheet_b", "columns_b", "header_rows_b"],
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "file_a",
                "A 表文件",
                "A file",
                required=True,
                zh_hint="把 Excel 文件拖到这个框里，会自动填入路径",
                en_hint="Drag an Excel file into this box to fill in its path",
                role="excel_file",
            ),
            VbaArg(
                "sheet_a",
                "A 表工作表名",
                "A worksheet",
                zh_hint="留空表示用该文件当前显示的工作表",
                en_hint="Leave blank to use the sheet the file currently shows",
            ),
            VbaArg(
                "columns_a",
                "A 表需要移动的列",
                "A columns to move",
                default="A",
                required=True,
                zh_hint="填列字母，如 B 或 B,D 或 B:D",
                en_hint="Column letters such as B, B,D or B:D",
            ),
            VbaArg(
                "header_rows_a",
                "A 表表头行数",
                "A header rows",
                default="1",
                zh_hint="表头占几行，填 0 表示没有表头",
                en_hint="How many header rows; 0 means no header",
            ),
            VbaArg(
                "file_b",
                "B 表文件",
                "B file",
                required=True,
                zh_hint="把 Excel 文件拖到这个框里，会自动填入路径",
                en_hint="Drag an Excel file into this box to fill in its path",
                role="excel_file",
            ),
            VbaArg(
                "sheet_b",
                "B 表工作表名",
                "B worksheet",
                zh_hint="留空表示用该文件当前显示的工作表",
                en_hint="Leave blank to use the sheet the file currently shows",
            ),
            VbaArg(
                "columns_b",
                "移动到B表哪些列",
                "B target columns",
                default="A",
                required=True,
                zh_hint="填列字母，如 F 或 F,G；数量要和 A 表一致",
                en_hint="Column letters such as F or F,G; same count as A",
            ),
            VbaArg(
                "header_rows_b",
                "B 表表头行数",
                "B header rows",
                default="1",
                zh_hint="表头占几行，填 0 表示没有表头",
                en_hint="How many header rows; 0 means no header",
            ),
            VbaArg(
                "keep_format",
                "格式选项",
                "Formatting",
                kind="choice",
                default="keep_a",
                choices=[
                    ("keep_a", "保留源表A表格式", "Keep table A's formatting"),
                    ("keep_b", "使用新表B表格式", "Keep table B's formatting"),
                ],
                zh_hint="保留 A 表格式会同时复制字体、填充、数字格式和边框",
                en_hint="Keeping A's formatting copies font, fill, number format and borders",
            ),
            VbaArg(
                "write_mode",
                "写入文件",
                "Write to",
                kind="choice",
                default="new_file",
                choices=[
                    (
                        "new_file",
                        "创造新文件「移动结果」",
                        "Create a new file “move result”",
                    ),
                    (
                        "direct_b",
                        "直接写入B文件",
                        "Write into the B file directly",
                    ),
                ],
                zh_hint=(
                    "默认先复制一份 B 表，把数据写进「移动结果」，B 文件保持原样；"
                    "选“直接写入”则改 B 文件本身"
                ),
                en_hint=(
                    "By default B is copied first and the data goes into 移动结果, "
                    "leaving B untouched; write directly to change B itself"
                ),
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        paths = {
            "file_a": str(values.get("file_a", "")).strip(),
            "file_b": str(values.get("file_b", "")).strip(),
        }
        for key, label in (("file_a", "A"), ("file_b", "B")):
            path = paths[key]
            if not path:
                errors.append(
                    f"请选择 {label} 表文件（可直接拖入）/ "
                    f"Choose the {label} table file (drag it in)"
                )
            elif not Path(path).is_file():
                errors.append(
                    f"找不到 {label} 表文件 / The {label} table file does not exist"
                )
            elif Path(path).suffix.lower() not in (".xlsx", ".xlsm", ".xlsb", ".xls"):
                errors.append(
                    f"{label} 表必须是 .xlsx / .xlsm / .xlsb / .xls / "
                    f"The {label} file must be an .xlsx, .xlsm, .xlsb or .xls workbook"
                )
        if paths["file_a"] and paths["file_a"].lower() == paths["file_b"].lower():
            errors.append("A 表和 B 表不能是同一个文件 / A and B must be different files")
        cols_a = _column_numbers(str(values.get("columns_a", "")))
        cols_b = _column_numbers(str(values.get("columns_b", "")))
        if cols_a is None:
            errors.append(
                "A 表需要移动的列请填列字母，如 B,D 或 B:D / "
                "A columns: use letters such as B,D or B:D"
            )
        if cols_b is None:
            errors.append(
                "移动到B表哪些列请填列字母，如 F,G / B target columns: use letters such as F,G"
            )
        if cols_a is not None and cols_b is not None and len(cols_a) != len(cols_b):
            errors.append(
                "A 表列数与 B 表列数必须一致 / A and B must list the same number of columns"
            )
        for key, label in (("header_rows_a", "A"), ("header_rows_b", "B")):
            raw = str(values.get(key, "1")).strip() or "1"
            if not raw.isdigit() or not 0 <= int(raw) <= 10:
                errors.append(
                    f"{label} 表表头行数请填 0–10 / {label} header rows must be 0-10"
                )
        if str(values.get("keep_format", "keep_a")).strip().lower() not in (
            "keep_a",
            "keep_b",
        ):
            errors.append("格式选项不认识 / Unknown formatting option")
        if str(values.get("write_mode", "new_file")).strip().lower() not in (
            "direct_b",
            "new_file",
        ):
            errors.append("写入文件选项不认识 / Unknown write-target option")
        return errors

    def build(self, **kwargs) -> str:
        file_a = str(kwargs.get("file_a", "")).strip()
        file_b = str(kwargs.get("file_b", "")).strip()
        sheet_a = str(kwargs.get("sheet_a", "")).strip()
        sheet_b = str(kwargs.get("sheet_b", "")).strip()
        header_a = _header_rows(kwargs.get("header_rows_a", "1"))
        header_b = _header_rows(kwargs.get("header_rows_b", "1"))
        cols_a = _column_numbers(str(kwargs.get("columns_a", ""))) or [1]
        cols_b = _column_numbers(str(kwargs.get("columns_b", ""))) or [1]
        count = min(len(cols_a), len(cols_b))
        array_a = "Array(" + ", ".join(str(number) for number in cols_a[:count]) + ")"
        array_b = "Array(" + ", ".join(str(number) for number in cols_b[:count]) + ")"
        keep_a = str(kwargs.get("keep_format", "keep_a")).strip().lower() != "keep_b"
        keep_a_code = "True" if keep_a else "False"
        write_new = str(kwargs.get("write_mode", "new_file")).strip().lower() == "new_file"
        write_new_code = "True" if write_new else "False"

        body = f'''Public Sub Clara_MoveColumnsToSheet()
    Dim srcWb As Workbook
    Dim dstWb As Workbook
    Dim src As Worksheet
    Dim dst As Worksheet
    Dim pathA As String
    Dim pathB As String
    Dim nameA As String
    Dim nameB As String
    Dim srcCols As Variant
    Dim dstCols As Variant
    Dim headerA As Long
    Dim headerB As Long
    Dim keepA As Boolean
    Dim openedA As Boolean
    Dim openedB As Boolean
    Dim copyWb As Workbook
    Dim copyOpened As Boolean
    Dim writeNew As Boolean
    Dim outPath As String
    Dim lastA As Long
    Dim dstRow As Long
    Dim moved As Long
    Dim i As Long
    Dim j As Long
    Dim message As String

    pathA = Replace({vba_literal(file_a)}, "/", Chr$(92))
    pathB = Replace({vba_literal(file_b)}, "/", Chr$(92))
    nameA = {vba_literal(sheet_a)}
    nameB = {vba_literal(sheet_b)}
    headerA = {header_a}
    headerB = {header_b}
    srcCols = {array_a}
    dstCols = {array_b}
    keepA = {keep_a_code}
    writeNew = {write_new_code}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: moving columns..."

    If Len(pathA) = 0 Or Len(pathB) = 0 Then
        Err.Raise vbObjectError + 730, "Clara_MoveColumnsToSheet", "Please provide both Excel files"
    End If
    If StrComp(pathA, pathB, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 731, "Clara_MoveColumnsToSheet", "A and B must be different files"
    End If

    ' A is only read; B is written and saved when this run had to open it.
    Set srcWb = Clara_MoveFindOpen(pathA)
    openedA = srcWb Is Nothing
    If openedA Then
        Set srcWb = Workbooks.Open(FileName:=pathA, ReadOnly:=True, UpdateLinks:=0)
    End If
    If srcWb Is Nothing Then
        Err.Raise vbObjectError + 732, "Clara_MoveColumnsToSheet", "Cannot open " & pathA
    End If
    If writeNew Then
        ' Copy B first, then write into that copy, so B itself is never changed.
        Set copyWb = Clara_MoveFindOpen(pathB)
        copyOpened = copyWb Is Nothing
        If copyOpened Then
            Set copyWb = Workbooks.Open(FileName:=pathB, ReadOnly:=True, UpdateLinks:=0)
        End If
        If copyWb Is Nothing Then
            Err.Raise vbObjectError + 737, "Clara_MoveColumnsToSheet", "Cannot copy " & pathB
        End If
        outPath = Clara_MoveOutPath(pathB, "移动结果")
        copyWb.SaveCopyAs outPath
        If copyOpened Then copyWb.Close SaveChanges:=False
        Set copyWb = Nothing
        Set dstWb = Workbooks.Open(FileName:=outPath, UpdateLinks:=0)
        openedB = True
    Else
        Set dstWb = Clara_MoveFindOpen(pathB)
        openedB = dstWb Is Nothing
        If openedB Then
            Set dstWb = Workbooks.Open(FileName:=pathB, UpdateLinks:=0)
        End If
    End If
    If dstWb Is Nothing Then
        Err.Raise vbObjectError + 733, "Clara_MoveColumnsToSheet", "Cannot open " & pathB
    End If
    Set src = Clara_MoveSheet(srcWb, nameA)
    Set dst = Clara_MoveSheet(dstWb, nameB)
    If src Is Nothing Then
        Err.Raise vbObjectError + 734, "Clara_MoveColumnsToSheet", "Worksheet not found in " & pathA
    End If
    If dst Is Nothing Then
        Err.Raise vbObjectError + 735, "Clara_MoveColumnsToSheet", "Worksheet not found in " & pathB
    End If

    lastA = src.UsedRange.Row + src.UsedRange.Rows.Count - 1
    If lastA <= headerA Then
        Err.Raise vbObjectError + 736, "Clara_MoveColumnsToSheet", _
            "The A sheet has no data rows below its header"
    End If

    moved = 0
    For i = headerA + 1 To lastA
        dstRow = headerB + (i - headerA)
        For j = LBound(srcCols) To UBound(srcCols)
            dst.Cells(dstRow, dstCols(j)).Value = src.Cells(i, srcCols(j)).Value
            If keepA Then
                Call Clara_MoveStyle(src.Cells(i, srcCols(j)), dst.Cells(dstRow, dstCols(j)))
            End If
        Next j
        moved = moved + 1
    Next i

    If openedB Then
        dstWb.Save
        ' The result stays open in Excel so the user can check it right away.
    End If
    If openedA Then srcWb.Close SaveChanges:=False

    message = CStr(moved) & " row(s) x " & CStr(UBound(srcCols) - LBound(srcCols) + 1) & " column(s) moved"
    If writeNew Then
        message = message & " -> " & outPath
    End If
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True

    ' Preview: table B when writing directly, the new 移动结果 file when one
    ' was created. Screen updating must be back on first, otherwise the
    ' window is activated without being redrawn and the run looks like
    ' nothing happened.
    On Error Resume Next
    Application.Visible = True
    If Application.WindowState = xlMinimized Then Application.WindowState = xlNormal
    dstWb.Activate
    If dstWb.Windows.Count > 0 Then
        dstWb.Windows(1).Visible = True
        dstWb.Windows(1).Activate
    End If
    AppActivate Application.Caption
    On Error GoTo 0
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If copyOpened And Not copyWb Is Nothing Then copyWb.Close SaveChanges:=False
    If openedB And Not dstWb Is Nothing Then dstWb.Close SaveChanges:=False
    If openedA And Not srcWb Is Nothing Then srcWb.Close SaveChanges:=False
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 739, "Clara_MoveColumnsToSheet", message
End Sub

Private Function Clara_MoveFindOpen(ByVal fullName As String) As Workbook
    ' A file already open in Excel is used as-is and left open afterwards.
    Dim openWb As Workbook
    On Error Resume Next
    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, fullName, vbTextCompare) = 0 Then
            Set Clara_MoveFindOpen = openWb
            Exit For
        End If
    Next openWb
    On Error GoTo 0
End Function

Private Function Clara_MoveOutPath(ByVal sourcePath As String, ByVal baseName As String) As String
    ' Picks a free file name beside table B, keeping B's own workbook format.
    Dim folder As String
    Dim ext As String
    Dim dot As Long
    Dim candidate As String
    Dim n As Long
    folder = Clara_MoveFolderOf(sourcePath)
    dot = InStrRev(sourcePath, ".")
    If dot > 0 Then ext = LCase$(Mid$(sourcePath, dot)) Else ext = ".xlsx"
    If ext <> ".xlsx" And ext <> ".xlsm" And ext <> ".xlsb" And ext <> ".xls" Then ext = ".xlsx"
    candidate = folder & Chr$(92) & baseName & ext
    n = 1
    Do While Len(Dir$(candidate)) > 0
        n = n + 1
        candidate = folder & Chr$(92) & baseName & "_" & CStr(n) & ext
    Loop
    Clara_MoveOutPath = candidate
End Function

Private Function Clara_MoveFolderOf(ByVal fullPath As String) As String
    Dim cut As Long
    cut = InStrRev(fullPath, Chr$(92))
    If cut > 0 Then
        Clara_MoveFolderOf = Left$(fullPath, cut - 1)
    Else
        Clara_MoveFolderOf = CurDir$
    End If
End Function

Private Function Clara_MoveSheet(ByVal book As Workbook, ByVal wanted As String) As Worksheet
    On Error Resume Next
    If Len(wanted) = 0 Then
        Set Clara_MoveSheet = book.ActiveSheet
    Else
        Set Clara_MoveSheet = book.Worksheets(wanted)
    End If
    On Error GoTo 0
End Function

Private Sub Clara_MoveStyle(ByVal src As Range, ByVal dst As Range)
    ' Copies the cell look from table A so the moved values keep their style.
    On Error Resume Next
    dst.Font.Name = src.Font.Name
    dst.Font.Size = src.Font.Size
    dst.Font.Bold = src.Font.Bold
    dst.Font.Italic = src.Font.Italic
    dst.Font.Underline = src.Font.Underline
    dst.Font.Strikethrough = src.Font.Strikethrough
    dst.Font.Color = src.Font.Color
    dst.Interior.Pattern = src.Interior.Pattern
    dst.Interior.Color = src.Interior.Color
    dst.HorizontalAlignment = src.HorizontalAlignment
    dst.VerticalAlignment = src.VerticalAlignment
    dst.WrapText = src.WrapText
    dst.IndentLevel = src.IndentLevel
    dst.NumberFormat = src.NumberFormat
    dst.Borders.LineStyle = src.Borders.LineStyle
    dst.Borders.Color = src.Borders.Color
    On Error GoTo 0
End Sub'''

        return module_code(
            subtitle_zh="把 A 表选中的列按行写入 B 表",
            subtitle_en="Copy the chosen A columns into the chosen B columns",
            procedure="Clara_MoveColumnsToSheet",
            body=body,
        )


@register("SplitCellText")
class SplitCellText(VbaTemplate):
    name = "SplitCellText"
    level = "simple"
    popularity = 110
    zh_title = "一列拆成多列或多行（分列）"
    en_title = "Split one column into several columns or rows"
    zh_desc = (
        "把一列里的文字按分隔符、固定宽度或「键=值」拆开：可以拆成右侧的多列，"
        "也可以拆成新表里一段一行的多行，或者把「颜色:红;尺寸:L」这类内容摊成多列。"
    )
    en_desc = (
        "Splits the text in one column by a delimiter, by fixed widths, or by key=value "
        "pairs. The parts can go into new columns on the right, into rows on a new sheet, "
        "or into one column per key."
    )
    zh_tips = [
        "只处理选中的那一列，其他列保持原样；拆分出的新列都插在它的右边。",
        "「按分隔符」：分隔符填一个字符或一小段文字，如 , 或 ； 或 / 。",
        "「按固定宽度」：宽度从左到右累加，如 3,4,2 表示第 1–3 位、第 4–7 位、第 8–9 位。",
        "「键=值」：每段写成 颜色:红 这样的形式，冒号、等号都能识别。",
        "拆成多行或多列时，目标工作表不存在会新建；已存在则先清空再写入。",
        "同一列里每行拆出的段数可以不同，多出的列会留空。",
    ]
    en_tips = [
        "Only the chosen column is read; every other column stays untouched.",
        "Delimiter mode: one character or a short text such as , ; or /.",
        "Fixed width: widths add up from the left, e.g. 3,4,2 means 1-3, 4-7, 8-9.",
        "Key=value: each part looks like 颜色:红; both : and = are recognised.",
        "Rows/keys modes create the target sheet, or clear it when it already exists.",
        "Rows may produce different numbers of parts; extra cells stay empty.",
    ]

    form_columns = [
        ["sheet", "column", "header_rows"],
        ["mode", "separator", "widths"],
        ["output", "target"],
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表",
                "Worksheet",
                zh_hint="留空表示当前工作表",
                en_hint="Leave blank to use the active sheet",
            ),
            VbaArg(
                "column",
                "要拆分的列",
                "Column to split",
                default="B",
                required=True,
                zh_hint="填列字母，如 B",
                en_hint="A column letter such as B",
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="表头占几行，填 0 表示没有表头（拆成新表时至少要 1 行）",
                en_hint="How many header rows; 0 means none (new sheets need at least 1)",
            ),
            VbaArg(
                "mode",
                "拆分方式",
                "Split by",
                kind="choice",
                default="sep",
                choices=[
                    ("sep", "按分隔符", "A delimiter"),
                    ("fixed", "按固定宽度", "Fixed widths"),
                    ("kv", "键=值（属性摊成列）", "Key=value pairs"),
                ],
                zh_hint="分隔符适合「北京/上海」，固定宽度适合拼接的编码",
                en_hint="A delimiter suits 北京/上海; fixed widths suit packed codes",
            ),
            VbaArg(
                "separator",
                "分隔符",
                "Delimiter",
                default=",",
                zh_hint="按分隔符拆分时使用，如 , 或 ； 或 /",
                en_hint="Used by delimiter mode, e.g. , ; or /",
            ),
            VbaArg(
                "widths",
                "固定宽度",
                "Fixed widths",
                default="3,4",
                zh_hint="按固定宽度拆分时使用，如 3,4,2",
                en_hint="Used by fixed-width mode, e.g. 3,4,2",
            ),
            VbaArg(
                "output",
                "输出位置",
                "Output",
                kind="choice",
                default="columns",
                choices=[
                    ("columns", "在原列右侧插入新列", "New columns on the right"),
                    ("rows", "新表：每段一行", "New sheet: one row per part"),
                    ("keys", "新表：每个键一列（键=值）", "New sheet: one column per key"),
                ],
                zh_hint="选「键=值」时固定写到新表，每个键一列",
                en_hint="Key=value mode always writes a new sheet with one column per key",
            ),
            VbaArg(
                "target",
                "结果工作表名",
                "Result sheet",
                default="拆分结果",
                zh_hint="拆成新表时使用；已存在会先清空",
                en_hint="Used when writing a new sheet; an existing one is cleared first",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        column = str(values.get("column", "B")).strip()
        if _column_error(column):
            errors.append("要拆分的列请填列字母，如 B / Use a column letter such as B")
        raw_header = str(values.get("header_rows", "1")).strip() or "1"
        if not raw_header.isdigit() or not 0 <= int(raw_header) <= 10:
            errors.append("表头行数请填 0–10 / Header rows must be 0-10")
        mode = str(values.get("mode", "sep")).strip().lower() or "sep"
        if mode not in ("sep", "fixed", "kv"):
            errors.append("拆分方式不认识 / Unknown split mode")
        if mode == "sep" and not str(values.get("separator", "")).strip():
            errors.append("按分隔符拆分时请填写分隔符 / Provide the delimiter")
        widths = str(values.get("widths", "")).strip()
        if mode == "fixed":
            parts = [part.strip() for part in re.split(r"[,，;；\s]+", widths) if part]
            if not parts or not all(part.isdigit() and int(part) > 0 for part in parts):
                errors.append("固定宽度请填正整数，如 3,4,2 / Fixed widths must be positive numbers")
        output = str(values.get("output", "columns")).strip().lower() or "columns"
        if output not in ("columns", "rows", "keys"):
            errors.append("输出位置不认识 / Unknown output option")
        if mode == "kv" and output != "keys":
            errors.append(
                "「键=值」只能输出成「新表：每个键一列」/"
                "Key=value mode only supports the one-column-per-key output"
            )
        if mode != "kv" and output == "keys":
            errors.append(
                "「每个键一列」只用于「键=值」拆分方式 / "
                "The key output needs the key=value split mode"
            )
        if output != "columns":
            if raw_header.isdigit() and int(raw_header) == 0:
                errors.append(
                    "写新表时表头行数至少填 1 / Use at least one header row for a new sheet"
                )
            if _bad_sheet_name(str(values.get("target", "")).strip()):
                errors.append("结果工作表名不合法 / Invalid result worksheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        column = str(kwargs.get("column", "B")).strip().upper() or "B"
        header = _header_rows(kwargs.get("header_rows", "1"))
        mode = str(kwargs.get("mode", "sep")).strip().lower() or "sep"
        if mode not in ("sep", "fixed", "kv"):
            mode = "sep"
        separator = str(kwargs.get("separator", ","))
        if not separator:
            separator = ","
        widths = str(kwargs.get("widths", "3,4")).strip() or "3,4"
        output = str(kwargs.get("output", "columns")).strip().lower() or "columns"
        if output not in ("columns", "rows", "keys"):
            output = "columns"
        if mode == "kv":
            output = "keys"
        target = str(kwargs.get("target", "拆分结果")).strip() or "拆分结果"

        body = f'''Public Sub Clara_SplitCellText()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim resultWs As Worksheet
    Dim sheetKey As String
    Dim colLetter As String
    Dim splitMode As String
    Dim outMode As String
    Dim sepText As String
    Dim widthsText As String
    Dim widths As Variant
    Dim targetName As String
    Dim headerRows As Long
    Dim colIndex As Long
    Dim firstRow As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim maxParts As Long
    Dim parts As Variant
    Dim pairs As Variant
    Dim keyMap As Object
    Dim keyList As Collection
    Dim keyName As String
    Dim pairText As String
    Dim cut As Long
    Dim i As Long
    Dim j As Long
    Dim c As Long
    Dim outRow As Long
    Dim text As String
    Dim headText As String
    Dim created As Boolean
    Dim message As String

    sheetKey = {vba_literal(sheet)}
    colLetter = {vba_literal(column)}
    headerRows = {header}
    splitMode = {vba_literal(mode)}
    outMode = {vba_literal(output)}
    sepText = {vba_literal(separator)}
    widthsText = {vba_literal(widths)}
    targetName = {vba_literal(target)}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: splitting one column..."

    Set wb = ThisWorkbook
    If Len(sheetKey) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sheetKey)
    End If
    colIndex = ws.Range(colLetter & "1").Column
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastCol < colIndex Then lastCol = colIndex
    firstRow = headerRows + 1
    If lastRow < firstRow Then
        Err.Raise vbObjectError + 740, "Clara_SplitCellText", "No data rows below the header"
    End If

    If splitMode = "fixed" Then
        widths = Clara_SplitTextWidths(widthsText)
        If Not IsArray(widths) Then
            Err.Raise vbObjectError + 741, "Clara_SplitCellText", "Check the fixed-width list"
        End If
    End If

    If outMode = "columns" Then
        maxParts = 0
        For i = firstRow To lastRow
            text = Clara_SplitTextValue(ws.Cells(i, colIndex))
            parts = Clara_SplitTextParts(text, splitMode, sepText, widths)
            If IsArray(parts) Then
                If UBound(parts) + 1 > maxParts Then maxParts = UBound(parts) + 1
            End If
        Next i
        If maxParts < 2 Then
            Err.Raise vbObjectError + 742, "Clara_SplitCellText", _
                "Nothing to split: check the delimiter or the width list"
        End If
        ws.Columns(colIndex + 1).Resize(, maxParts).Insert Shift:=xlToRight
        If headerRows >= 1 Then
            headText = CStr(ws.Cells(headerRows, colIndex).Value)
            For j = 1 To maxParts
                If Len(headText) > 0 Then
                    ws.Cells(headerRows, colIndex + j).Value = headText & "_" & CStr(j)
                End If
            Next j
        End If
        For i = firstRow To lastRow
            text = Clara_SplitTextValue(ws.Cells(i, colIndex))
            parts = Clara_SplitTextParts(text, splitMode, sepText, widths)
            If IsArray(parts) Then
                For j = 0 To UBound(parts)
                    Clara_SplitTextWrite ws.Cells(i, colIndex + 1 + j), CStr(parts(j))
                Next j
            End If
        Next i
        message = CStr(maxParts) & " new column(s) at the right of column " & colLetter

    ElseIf outMode = "rows" Then
        Set resultWs = Clara_SplitTextResult(wb, targetName, created)
        For j = 1 To headerRows
            For c = 1 To lastCol
                resultWs.Cells(j, c).Value = ws.Cells(j, c).Value
            Next c
        Next j
        outRow = headerRows
        For i = firstRow To lastRow
            text = Clara_SplitTextValue(ws.Cells(i, colIndex))
            parts = Clara_SplitTextParts(text, splitMode, sepText, widths)
            If Not IsArray(parts) Then
                outRow = outRow + 1
                For c = 1 To lastCol
                    resultWs.Cells(outRow, c).Value = ws.Cells(i, c).Value
                Next c
            Else
                For j = 0 To UBound(parts)
                    outRow = outRow + 1
                    For c = 1 To lastCol
                        If c = colIndex Then
                            Clara_SplitTextWrite resultWs.Cells(outRow, c), CStr(parts(j))
                        Else
                            resultWs.Cells(outRow, c).Value = ws.Cells(i, c).Value
                        End If
                    Next c
                Next j
            End If
        Next i
        message = CStr(outRow - headerRows) & " row(s) written to " & targetName

    Else
        Set keyMap = CreateObject("Scripting.Dictionary")
        Set keyList = New Collection
        For i = firstRow To lastRow
            text = Clara_SplitTextValue(ws.Cells(i, colIndex))
            pairs = Clara_SplitTextPairs(text, sepText)
            If IsArray(pairs) Then
                For j = 0 To UBound(pairs)
                    pairText = CStr(pairs(j))
                    cut = InStr(pairText, Chr$(1))
                    If cut > 1 Then
                        keyName = Left$(pairText, cut - 1)
                        If Not keyMap.Exists(keyName) Then
                            keyMap.Add keyName, keyList.Count + 1
                            keyList.Add keyName
                        End If
                    End If
                Next j
            End If
        Next i
        If keyList.Count = 0 Then
            Err.Raise vbObjectError + 743, "Clara_SplitCellText", _
                "No key=value pairs found: check the delimiter and the colon/equals sign"
        End If
        Set resultWs = Clara_SplitTextResult(wb, targetName, created)
        For c = 1 To lastCol
            For j = 1 To headerRows
                resultWs.Cells(j, c).Value = ws.Cells(j, c).Value
            Next j
        Next c
        For j = 1 To keyList.Count
            resultWs.Cells(headerRows, lastCol + j).Value = keyList(j)
        Next j
        outRow = headerRows
        For i = firstRow To lastRow
            outRow = outRow + 1
            For c = 1 To lastCol
                If c <> colIndex Then
                    resultWs.Cells(outRow, c).Value = ws.Cells(i, c).Value
                End If
            Next c
            text = Clara_SplitTextValue(ws.Cells(i, colIndex))
            pairs = Clara_SplitTextPairs(text, sepText)
            If IsArray(pairs) Then
                For j = 0 To UBound(pairs)
                    pairText = CStr(pairs(j))
                    cut = InStr(pairText, Chr$(1))
                    If cut > 1 Then
                        keyName = Left$(pairText, cut - 1)
                        Clara_SplitTextWrite resultWs.Cells(outRow, lastCol + CLng(keyMap(keyName))), _
                            Mid$(pairText, cut + 1)
                    End If
                Next j
            End If
        Next i
        message = CStr(keyList.Count) & " key column(s) written to " & targetName
    End If

    If outMode = "columns" Then
        ws.Activate
    Else
        resultWs.Activate
    End If
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True

    On Error Resume Next
    Application.Visible = True
    If Application.WindowState = xlMinimized Then Application.WindowState = xlNormal
    AppActivate Application.Caption
    On Error GoTo 0
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If created And Not resultWs Is Nothing Then resultWs.Delete
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 749, "Clara_SplitCellText", message
End Sub

Private Sub Clara_SplitTextWrite(ByVal cell As Range, ByVal text As String)
    ' 01, 002 ... must stay text instead of turning into 1 / 2.
    If Len(text) > 1 Then
        If Left$(text, 1) = "0" Then cell.NumberFormat = "@"
    End If
    cell.Value = text
End Sub

Private Function Clara_SplitTextValue(ByVal cell As Range) As String
    ' Cell text as a plain string; errors and blanks become an empty string.
    If IsError(cell.Value) Then
        Clara_SplitTextValue = ""
    ElseIf IsEmpty(cell.Value) Then
        Clara_SplitTextValue = ""
    Else
        Clara_SplitTextValue = Trim$(CStr(cell.Value))
    End If
End Function

Private Function Clara_SplitTextParts(ByVal text As String, ByVal modeName As String, _
    ByVal sepText As String, ByVal widths As Variant) As Variant
    If Len(Trim$(text)) = 0 Then Exit Function
    If modeName = "fixed" Then
        If IsArray(widths) Then Clara_SplitTextParts = Clara_SplitTextByWidth(text, widths)
        Exit Function
    End If
    Clara_SplitTextParts = Clara_SplitTextBySep(text, sepText)
End Function

Private Function Clara_SplitTextBySep(ByVal text As String, ByVal sepText As String) As Variant
    Dim work As String
    Dim items() As String
    Dim result() As String
    Dim i As Long
    If Len(sepText) = 0 Then Exit Function
    work = Replace(text, sepText, vbTab)
    items = Split(work, vbTab)
    ReDim result(0 To UBound(items)) As String
    For i = 0 To UBound(items)
        result(i) = Trim$(items(i))
    Next i
    Clara_SplitTextBySep = result
End Function

Private Function Clara_SplitTextByWidth(ByVal text As String, ByVal widths As Variant) As Variant
    Dim result() As String
    Dim pos As Long
    Dim size As Long
    Dim i As Long
    pos = 1
    ReDim result(LBound(widths) To UBound(widths)) As String
    For i = LBound(widths) To UBound(widths)
        size = CLng(widths(i))
        If size < 1 Then size = 1
        result(i) = Trim$(Mid$(text, pos, size))
        pos = pos + size
    Next i
    Clara_SplitTextByWidth = result
End Function

Private Function Clara_SplitTextWidths(ByVal text As String) As Variant
    Dim chunks As Variant
    Dim sizes() As Long
    Dim found As Boolean
    Dim i As Long
    If Len(Trim$(text)) = 0 Then Exit Function
    chunks = Split(Replace(Trim$(text), "，", ","), ",")
    ReDim sizes(LBound(chunks) To UBound(chunks)) As Long
    found = False
    For i = LBound(chunks) To UBound(chunks)
        If Len(Trim$(chunks(i))) > 0 Then
            If Not IsNumeric(Trim$(chunks(i))) Then Exit Function
            sizes(i) = CLng(Trim$(chunks(i)))
            If sizes(i) > 0 Then found = True
        End If
    Next i
    If Not found Then Exit Function
    Clara_SplitTextWidths = sizes
End Function

Private Function Clara_SplitTextPairs(ByVal text As String, ByVal sepText As String) As Variant
    ' Returns "key" & Chr$(1) & "value" per pair; 键:值 / 键=值 both work.
    Dim chunks As Variant
    Dim result() As String
    Dim pair As String
    Dim keyText As String
    Dim valText As String
    Dim cut As Long
    Dim i As Long
    Dim used As Long
    If Len(Trim$(text)) = 0 Then Exit Function
    chunks = Clara_SplitTextBySep(text, sepText)
    If Not IsArray(chunks) Then Exit Function
    ReDim result(LBound(chunks) To UBound(chunks)) As String
    used = 0
    For i = LBound(chunks) To UBound(chunks)
        pair = Trim$(CStr(chunks(i)))
        If Len(pair) > 0 Then
            cut = InStr(pair, "=")
            If cut = 0 Then cut = InStr(pair, "：")
            If cut = 0 Then cut = InStr(pair, ":")
            If cut > 1 Then
                keyText = Trim$(Left$(pair, cut - 1))
                valText = Trim$(Mid$(pair, cut + 1))
                If Len(keyText) > 0 Then
                    result(used) = keyText & Chr$(1) & valText
                    used = used + 1
                End If
            End If
        End If
    Next i
    If used = 0 Then Exit Function
    ReDim Preserve result(LBound(chunks) To LBound(chunks) + used - 1) As String
    Clara_SplitTextPairs = result
End Function

Private Function Clara_SplitTextResult(ByVal book As Workbook, ByVal wanted As String, _
    ByRef created As Boolean) As Worksheet
    Dim existing As Worksheet
    On Error Resume Next
    Set existing = book.Worksheets(wanted)
    On Error GoTo 0
    If existing Is Nothing Then
        Set existing = book.Worksheets.Add(After:=book.Worksheets(book.Worksheets.Count))
        existing.Name = Clara_SplitTextSafeName(wanted)
        created = True
    Else
        If existing.Type <> xlWorksheet Then
            Err.Raise vbObjectError + 744, "Clara_SplitCellText", "Not a worksheet: " & wanted
        End If
        existing.Cells.Clear
        created = False
    End If
    Set Clara_SplitTextResult = existing
End Function

Private Function Clara_SplitTextSafeName(ByVal wanted As String) As String
    Dim clean As String
    Dim bad As Variant
    Dim i As Long
    clean = Trim$(wanted)
    bad = Array(Chr$(92), "/", "?", "*", "[", "]", ":")
    For i = LBound(bad) To UBound(bad)
        clean = Replace(clean, CStr(bad(i)), "_")
    Next i
    If Len(clean) = 0 Then clean = "拆分结果"
    If Len(clean) > 28 Then clean = Left$(clean, 28)
    Clara_SplitTextSafeName = clean
End Function'''

        return module_code(
            subtitle_zh="把一列文字拆成多列、多行，或把键=值摊成多列",
            subtitle_en="Split one column into columns, rows, or one column per key",
            procedure="Clara_SplitCellText",
            body=body,
        )


@register("TieredCalc")
class TieredCalc(VbaTemplate):
    name = "TieredCalc"
    level = "intermediate"
    popularity = 605
    zh_title = "阶梯计算（佣金 / 累进税率 / 运费）"
    en_title = "Tiered calculation (commission, progressive tax, freight)"
    zh_desc = (
        "按一张「下限 / 上限 / 费率」的档位表，给整列数值算阶梯结果："
        "累进模式每段只按落在本段的金额乘费率（累进税率、阶梯电费），"
        "整笔模式按所在档的费率乘全部金额（达到某档全额按该费率）。"
    )
    en_desc = (
        "Calculates a whole column against a 下限/上限/费率 tier table. Progressive mode "
        "charges each band's rate only on the amount inside that band (progressive tax, "
        "tiered power bills); flat mode applies the hit band's rate to the whole amount."
    )
    zh_tips = [
        "档位表放在任意工作表都行，三列依次是下限、上限、费率，上限留空表示没有上限。",
        "档位表请按下限从小到大排列；有表头也没关系，下限不是数字的行会自动跳过。",
        "累进模式：只有落在本档区间里的金额才乘本档费率，再加总（累进税率就是这样算的）。",
        "整笔模式：金额落在哪一档，就用该档费率乘全部金额（常见于阶梯佣金）。",
        "结果写在「结果列」的同一行上，原数据列不动；空单元格和非数字会被跳过。",
        "结果按「保留小数位」四舍五入，0 表示取整。",
    ]
    en_tips = [
        "The tier table can live on any sheet: lower bound, upper bound, rate; a blank "
        "upper bound means no limit.",
        "Keep the table sorted by the lower bound; a header row is skipped automatically.",
        "Progressive: only the amount inside each band is multiplied by that band's rate.",
        "Flat: the whole amount is multiplied by the rate of the band it falls into.",
        "Results go to the result column on the same row; the data column is untouched.",
        "Results are rounded to the chosen number of decimals; 0 rounds to a whole number.",
    ]

    form_columns = [
        ["sheet", "value_column", "header_rows"],
        ["tier_range", "result_column", "decimals"],
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表",
                "Worksheet",
                zh_hint="留空表示当前工作表",
                en_hint="Leave blank to use the active sheet",
            ),
            VbaArg(
                "value_column",
                "要计算的数值列",
                "Value column",
                default="B",
                required=True,
                zh_hint="填列字母，如 B",
                en_hint="A column letter such as B",
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="数据前面有几行不参与计算（标题、档位表、表头都算），0–50",
                en_hint="Rows before the data that must be skipped (titles, tier table, headers); 0-50",
            ),
            VbaArg(
                "tier_range",
                "档位表区域",
                "Tier table range",
                default="F2:H6",
                required=True,
                zh_hint="先点这个框，再到 Excel 里框选档位表即可自动识别；三列：下限、上限、费率，可带工作表名",
                en_hint="Click this box, then drag over the tier table in Excel to fill it in; "
                        "three columns: lower, upper, rate",
            ),
            VbaArg(
                "result_column",
                "结果列",
                "Result column",
                default="C",
                required=True,
                zh_hint="填列字母，如 C：先点这个框，再到 Excel 里点一个单元格或框选一列即自动识别；不能和数据列相同",
                en_hint="A column letter such as C: click this box, then click a cell or drag a column in "
                        "Excel; it must differ from the value column",
            ),
            VbaArg(
                "method",
                "计算方式",
                "Method",
                kind="choice",
                default="progressive",
                choices=[
                    ("progressive", "分段累进（每段各按本段费率）", "Progressive per band"),
                    ("flat", "整笔按所在档费率", "Flat at the hit band's rate"),
                ],
                zh_hint="累进税率选第一项；达到某档全额按该费率选第二项",
                en_hint="Progressive tax uses the first; full-amount commission uses the second",
            ),
            VbaArg(
                "decimals",
                "保留小数位",
                "Decimals",
                default="2",
                zh_hint="0–6，0 表示取整",
                en_hint="0–6; 0 rounds to a whole number",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        value_column = str(values.get("value_column", "")).strip()
        result_column = str(values.get("result_column", "")).strip()
        if _column_error(value_column):
            errors.append("数值列请填列字母，如 B / Use a column letter such as B")
        if _column_error(result_column):
            errors.append("结果列请填列字母，如 C / Use a column letter such as C")
        if (
            not _column_error(value_column)
            and not _column_error(result_column)
            and value_column.strip().upper() == result_column.strip().upper()
        ):
            errors.append(
                "结果列不能和数值列相同 / The result column must differ from the value column"
            )
        raw_header = str(values.get("header_rows", "1")).strip() or "1"
        if not raw_header.isdigit() or not 0 <= int(raw_header) <= 50:
            errors.append("表头行数请填 0–50 / Header rows must be 0-50")
        address = str(values.get("tier_range", "")).strip()
        if ":" not in address or not re.fullmatch(
            r"(?:[^!]+!)?\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+", address
        ):
            errors.append(
                "档位表请写成 A1:C6 这样的区域（三列）/ Tier table must be a range such as A1:C6"
            )
        if str(values.get("method", "progressive")).strip().lower() not in (
            "progressive",
            "flat",
        ):
            errors.append("计算方式不认识 / Unknown calculation method")
        raw_decimals = str(values.get("decimals", "2")).strip() or "2"
        if not raw_decimals.isdigit() or not 0 <= int(raw_decimals) <= 6:
            errors.append("保留小数位请填 0–6 / Decimals must be 0-6")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        value_column = str(kwargs.get("value_column", "B")).strip().upper() or "B"
        result_column = str(kwargs.get("result_column", "C")).strip().upper() or "C"
        # The tier sheet often carries a title block plus the tier table above
        # the data, so this template allows a much taller header than others.
        raw_header = str(kwargs.get("header_rows", "1")).strip() or "1"
        header = int(raw_header) if raw_header.isdigit() and 0 <= int(raw_header) <= 50 else 1
        address = str(kwargs.get("tier_range", "F2:H6")).strip() or "F2:H6"
        method = str(kwargs.get("method", "progressive")).strip().lower()
        if method not in ("progressive", "flat"):
            method = "progressive"
        raw_decimals = str(kwargs.get("decimals", "2")).strip() or "2"
        decimals = int(raw_decimals) if raw_decimals.isdigit() and 0 <= int(raw_decimals) <= 6 else 2
        value_col_num = _column_number(value_column)
        result_col_num = _column_number(result_column)
        scan_left = min(value_col_num, result_col_num)
        scan_right = max(value_col_num, result_col_num)

        body = f'''Public Sub Clara_TieredCalc()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim tiers As Variant
    Dim sheetKey As String
    Dim valueCol As Long
    Dim resultCol As Long
    Dim headerRows As Long
    Dim tierAddress As String
    Dim methodName As String
    Dim decimals As Long
    Dim lastRow As Long
    Dim tierRows As Long
    Dim tierCount As Long
    Dim tierRange As Range
    Dim tierFirstRow As Long
    Dim tierLastRow As Long
    Dim tierOnDataSheet As Boolean
    Dim tierHitsColumns As Boolean
    Dim lower() As Double
    Dim upper() As Double
    Dim rate() As Double
    Dim i As Long
    Dim j As Long
    Dim value As Double
    Dim total As Double
    Dim part As Double
    Dim bandTop As Double
    Dim matched As Boolean
    Dim rowsDone As Long
    Dim message As String

    sheetKey = {vba_literal(sheet)}
    valueCol = {_column_number(value_column)}
    resultCol = {_column_number(result_column)}
    headerRows = {header}
    tierAddress = {vba_literal(address)}
    methodName = {vba_literal(method)}
    decimals = {decimals}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: tiered calculation..."

    Set wb = ThisWorkbook
    If Len(sheetKey) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sheetKey)
    End If

    tiers = ws.Range(tierAddress).Value
    Set tierRange = ws.Range(tierAddress)
    tierFirstRow = tierRange.Row
    tierLastRow = tierRange.Row + tierRange.Rows.Count - 1
    ' Only rows that really sit in the value/result columns are protected: a
    ' tier table parked to the side (G2:I5 next to data in A2:E5) must not
    ' hide the data rows from the calculation.
    tierHitsColumns = Not (tierRange.Column + tierRange.Columns.Count - 1 < {scan_left} _
        Or tierRange.Column > {scan_right})
    tierOnDataSheet = (StrComp(tierRange.Worksheet.Name, ws.Name, vbTextCompare) = 0)
    If IsArray(tiers) Then
        tierRows = UBound(tiers, 1)
    Else
        tierRows = 0
    End If
    If tierRows < 1 Then
        Err.Raise vbObjectError + 750, "Clara_TieredCalc", "The tier table is empty"
    End If
    ReDim lower(1 To tierRows)
    ReDim upper(1 To tierRows)
    ReDim rate(1 To tierRows)
    tierCount = 0
    For i = 1 To tierRows
        If IsNumeric(tiers(i, 1)) And IsNumeric(tiers(i, 3)) Then
            If Len(Trim$(CStr(tiers(i, 1)))) > 0 Then
                tierCount = tierCount + 1
                lower(tierCount) = CDbl(tiers(i, 1))
                If IsNumeric(tiers(i, 2)) And Len(Trim$(CStr(tiers(i, 2)))) > 0 Then
                    upper(tierCount) = CDbl(tiers(i, 2))
                Else
                    upper(tierCount) = 1E+300
                End If
                rate(tierCount) = CDbl(tiers(i, 3))
            End If
        End If
    Next i
    If tierCount < 1 Then
        Err.Raise vbObjectError + 751, "Clara_TieredCalc", _
            "No usable tier row: the lower bound and the rate must be numbers"
    End If
    For j = 2 To tierCount
        If lower(j) < lower(j - 1) Then
            Err.Raise vbObjectError + 752, "Clara_TieredCalc", _
                "Sort the tier table by the lower bound (small to large)"
        End If
    Next j

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    rowsDone = 0
    For i = headerRows + 1 To lastRow
        ' The tier table usually sits above the data and its bounds are numbers
        ' too: never read or overwrite the cells it actually occupies.
        If Not (tierOnDataSheet And tierHitsColumns And i >= tierFirstRow And i <= tierLastRow) Then
            If IsNumeric(ws.Cells(i, valueCol).Value) And Not IsEmpty(ws.Cells(i, valueCol).Value) Then
                value = CDbl(ws.Cells(i, valueCol).Value)
                total = 0
                matched = True
                If methodName = "progressive" Then
                    For j = 1 To tierCount
                        If value > lower(j) Then
                            bandTop = upper(j)
                            If value < bandTop Then bandTop = value
                            part = bandTop - lower(j)
                            If part > 0 Then total = total + part * rate(j)
                        End If
                    Next j
                Else
                    matched = False
                    For j = 1 To tierCount
                        If value >= lower(j) And value <= upper(j) Then
                            total = value * rate(j)
                            matched = True
                            Exit For
                        End If
                    Next j
                End If
                If matched Then
                    ws.Cells(i, resultCol).Value = Application.WorksheetFunction.Round(total, decimals)
                    rowsDone = rowsDone + 1
                End If
            End If
        End If
    Next i

    message = CStr(rowsDone) & " row(s) calculated with " & CStr(tierCount) & " tier(s)"
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    ws.Activate
    Exit Sub

Failed:
    message = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 759, "Clara_TieredCalc", message
End Sub'''

        return module_code(
            subtitle_zh="按档位表计算阶梯佣金、累进税率或运费",
            subtitle_en="Run a tier table over a whole column",
            procedure="Clara_TieredCalc",
            body=body,
        )


@register("DistanceMatrix")
class DistanceMatrix(VbaTemplate):
    name = "DistanceMatrix"
    level = "intermediate"
    popularity = 640
    zh_title = "坐标距离 / 运费矩阵"
    en_title = "Distance or freight matrix from coordinates"
    zh_desc = (
        "给一张「点位 / 纬度 / 经度」表，算出 N×N 的球面距离矩阵；"
        "也可以直接按「起步价 + 每公里单价」算成运费矩阵，表头是点位名称。"
    )
    en_desc = (
        "Turns a point / latitude / longitude table into an N×N great-circle distance "
        "matrix, or into a freight matrix using a base fee plus a per-unit price."
    )
    zh_tips = [
        "点位表三列依次是：名称、纬度、经度（如 31.23 / 121.47），从第一行数据开始选，不含表头。",
        "名称列可以留空，自动写成 点位1、点位2；纬度经度必须是数字，非数字行会被跳过。",
        "距离按球面大圆（Haversine）计算：公里用 6371 km 半径，英里按 1 公里 = 0.621371 英里换算。",
        "选「运费」时，每个格子 = 起步价 + 每公里单价 × 距离，再按小数位四舍五入。",
        "矩阵写在新工作表：第一行和第一列是点位名称，对角线是 0（自己到自己）。",
        "点位越多计算越慢：50 个点位就是 2500 个格子，属于正常范围。",
    ]
    en_tips = [
        "The point table has three columns: name, latitude, longitude (e.g. 31.23 / 121.47), "
        "selected from the first data row without the header.",
        "A blank name becomes 点位1, 点位2…; non-numeric coordinates are skipped.",
        "Distances use the Haversine great-circle formula (6371 km) and convert to miles at 0.621371.",
        "Freight mode writes base fee + price per unit × distance, rounded to the chosen decimals.",
        "The matrix is written to a new sheet: names in the first row and column, 0 on the diagonal.",
        "Many points mean real work: 50 points is 2,500 cells, which is still fast.",
    ]

    form_columns = [
        ["sheet", "point_range"],
        ["output", "unit"],
        ["base_fee", "unit_fee"],
        ["decimals", "target"],
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表",
                "Worksheet",
                zh_hint="点位表所在工作表，留空表示当前表",
                en_hint="Sheet holding the points; blank means the active sheet",
            ),
            VbaArg(
                "point_range",
                "点位表区域",
                "Point table range",
                default="A2:C11",
                required=True,
                zh_hint="先点这个框，再到 Excel 里框选点位表即可自动识别；三列：名称、纬度、经度，可带表名",
                en_hint="Click this box, then drag over the point table in Excel; "
                        "three columns: name, latitude, longitude",
            ),
            VbaArg(
                "output",
                "输出内容",
                "Output",
                kind="choice",
                default="distance",
                choices=[
                    ("distance", "距离矩阵", "Distance matrix"),
                    ("fee", "运费矩阵（起步价 + 单价 × 距离）", "Freight matrix (base + unit × distance)"),
                ],
                zh_hint="先算距离，再按单价翻成运费",
                en_hint="Distances first, then priced with the unit fee",
            ),
            VbaArg(
                "unit",
                "距离单位",
                "Distance unit",
                kind="choice",
                default="km",
                choices=[
                    ("km", "公里（km）", "Kilometres (km)"),
                    ("mile", "英里（mile）", "Miles"),
                ],
                zh_hint="按公里或英里输出",
                en_hint="Output in kilometres or miles",
            ),
            VbaArg(
                "base_fee",
                "起步价",
                "Base fee",
                default="0",
                zh_hint="只有运费矩阵使用；不填按 0 处理",
                en_hint="Only used by the freight matrix; blank means 0",
            ),
            VbaArg(
                "unit_fee",
                "每单位距离单价",
                "Price per unit",
                default="0",
                zh_hint="如每公里 2.5 元，填 2.5",
                en_hint="For example 2.5 per kilometre",
            ),
            VbaArg(
                "decimals",
                "保留小数位",
                "Decimals",
                default="2",
                zh_hint="0–3，距离一般 1 位、运费一般 2 位",
                en_hint="0–3; distances usually use 1, money 2",
            ),
            VbaArg(
                "target",
                "矩阵工作表名",
                "Matrix sheet",
                default="距离矩阵",
                zh_hint="不存在会新建，已存在会先清空",
                en_hint="Created when missing, cleared when it exists",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        address = str(values.get("point_range", "")).strip()
        if not re.fullmatch(
            r"(?:[^!]+!)?\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+", address
        ):
            errors.append(
                "点位表请写成 A2:C11 这样的区域 / Point table must be a range such as A2:C11"
            )
        if str(values.get("output", "distance")).strip().lower() not in ("distance", "fee"):
            errors.append("输出内容不认识 / Unknown output option")
        if str(values.get("unit", "km")).strip().lower() not in ("km", "mile"):
            errors.append("距离单位不认识 / Unknown distance unit")
        for key, label in (("base_fee", "起步价 / Base fee"), ("unit_fee", "单价 / Price per unit")):
            raw = str(values.get(key, "0")).strip() or "0"
            try:
                if float(raw) < 0:
                    errors.append(f"{label} 不能是负数 / must not be negative")
            except ValueError:
                errors.append(f"{label} 请填数字 / must be a number")
        raw_decimals = str(values.get("decimals", "2")).strip() or "2"
        if not raw_decimals.isdigit() or not 0 <= int(raw_decimals) <= 3:
            errors.append("保留小数位请填 0–3 / Decimals must be 0-3")
        if _bad_sheet_name(str(values.get("target", "")).strip()):
            errors.append("矩阵工作表名不合法 / Invalid matrix sheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("point_range", "A2:C11")).strip() or "A2:C11"
        output = str(kwargs.get("output", "distance")).strip().lower()
        if output not in ("distance", "fee"):
            output = "distance"
        unit = str(kwargs.get("unit", "km")).strip().lower()
        if unit not in ("km", "mile"):
            unit = "km"
        try:
            base_fee = float(str(kwargs.get("base_fee", "0")).strip() or "0")
        except ValueError:
            base_fee = 0.0
        try:
            unit_fee = float(str(kwargs.get("unit_fee", "0")).strip() or "0")
        except ValueError:
            unit_fee = 0.0
        raw_decimals = str(kwargs.get("decimals", "2")).strip() or "2"
        decimals = int(raw_decimals) if raw_decimals.isdigit() and 0 <= int(raw_decimals) <= 3 else 2
        target = str(kwargs.get("target", "距离矩阵")).strip() or "距离矩阵"

        body = f'''Public Sub Clara_DistanceMatrix()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim outWs As Worksheet
    Dim points As Variant
    Dim sheetKey As String
    Dim pointAddress As String
    Dim outMode As String
    Dim unitName As String
    Dim targetName As String
    Dim matrixTitle As String
    Dim baseFee As Double
    Dim unitFee As Double
    Dim decimals As Long
    Dim numFormat As String
    Dim rowsTotal As Long
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim cityNames() As String
    Dim latArr() As Double
    Dim lonArr() As Double
    Dim dist As Double
    Dim value As Double
    Dim created As Boolean
    Dim message As String

    sheetKey = {vba_literal(sheet)}
    pointAddress = {vba_literal(address)}
    outMode = {vba_literal(output)}
    unitName = {vba_literal(unit)}
    targetName = {vba_literal(target)}
    baseFee = {base_fee}
    unitFee = {unit_fee}
    decimals = {decimals}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: building the distance matrix..."

    Set wb = ThisWorkbook
    If Len(sheetKey) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sheetKey)
    End If

    points = ws.Range(pointAddress).Value
    If IsArray(points) Then
        rowsTotal = UBound(points, 1)
        If UBound(points, 2) < 3 Then
            Err.Raise vbObjectError + 763, "Clara_DistanceMatrix", _
                "The point table needs three columns: name, latitude, longitude"
        End If
    Else
        rowsTotal = 0
    End If
    If rowsTotal < 2 Then
        Err.Raise vbObjectError + 760, "Clara_DistanceMatrix", _
            "Select at least two points (name, latitude, longitude)"
    End If

    ReDim cityNames(1 To rowsTotal)
    ReDim latArr(1 To rowsTotal)
    ReDim lonArr(1 To rowsTotal)
    n = 0
    For i = 1 To rowsTotal
        If IsNumeric(points(i, 2)) And IsNumeric(points(i, 3)) Then
            If Len(Trim$(CStr(points(i, 2)))) > 0 And Len(Trim$(CStr(points(i, 3)))) > 0 Then
                n = n + 1
                cityNames(n) = Trim$(CStr(points(i, 1)))
                If Len(cityNames(n)) = 0 Then cityNames(n) = "点位" & CStr(n)
                latArr(n) = CDbl(points(i, 2))
                lonArr(n) = CDbl(points(i, 3))
            End If
        End If
    Next i
    If n < 2 Then
        Err.Raise vbObjectError + 761, "Clara_DistanceMatrix", _
            "No usable points: latitude and longitude must be numbers"
    End If

    If unitName = "mile" Then
        matrixTitle = "英里"
    Else
        matrixTitle = "公里"
    End If
    If outMode = "fee" Then matrixTitle = "运费"

    Set outWs = Clara_DistanceSheet(wb, targetName, created)
    outWs.Cells(1, 1).Value = matrixTitle
    For i = 1 To n
        outWs.Cells(1, i + 1).Value = cityNames(i)
        outWs.Cells(i + 1, 1).Value = cityNames(i)
    Next i

    For i = 1 To n
        If outMode = "fee" Then
            ' Same place: no distance to charge, but the base fee still applies.
            outWs.Cells(i + 1, i + 1).Value = _
                Application.WorksheetFunction.Round(baseFee, decimals)
        Else
            outWs.Cells(i + 1, i + 1).Value = 0
        End If
        For j = i + 1 To n
            dist = Clara_DistanceKm(latArr(i), lonArr(i), latArr(j), lonArr(j))
            If unitName = "mile" Then dist = dist * 0.621371
            If outMode = "fee" Then
                value = baseFee + unitFee * dist
            Else
                value = dist
            End If
            value = Application.WorksheetFunction.Round(value, decimals)
            outWs.Cells(i + 1, j + 1).Value = value
            outWs.Cells(j + 1, i + 1).Value = value
        Next j
    Next i

    If decimals > 0 Then
        numFormat = "0." & String$(decimals, "0")
    Else
        numFormat = "0"
    End If
    outWs.Range(outWs.Cells(2, 2), outWs.Cells(n + 1, n + 1)).NumberFormat = numFormat
    outWs.Rows(1).Font.Bold = True
    outWs.Columns(1).Font.Bold = True
    outWs.Columns(1).ColumnWidth = 16
    outWs.Columns(2).Resize(, n).ColumnWidth = 11

    message = CStr(n) & " x " & CStr(n) & " " & matrixTitle & " matrix written to " & targetName
    outWs.Activate
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If created And Not outWs Is Nothing Then outWs.Delete
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 769, "Clara_DistanceMatrix", message
End Sub

Private Function Clara_DistanceKm(ByVal lat1 As Double, ByVal lon1 As Double, _
    ByVal lat2 As Double, ByVal lon2 As Double) As Double
    ' Haversine great-circle distance; 6371 km is the mean earth radius.
    Dim factor As Double
    Dim dLat As Double
    Dim dLon As Double
    Dim a As Double
    factor = 3.14159265358979 / 180
    dLat = (lat2 - lat1) * factor
    dLon = (lon2 - lon1) * factor
    a = Sin(dLat / 2) ^ 2 + Cos(lat1 * factor) * Cos(lat2 * factor) * Sin(dLon / 2) ^ 2
    If a <= 0 Then
        Clara_DistanceKm = 0
    ElseIf a >= 1 Then
        Clara_DistanceKm = 20015
    Else
        Clara_DistanceKm = 12742 * Atn(Sqr(a) / Sqr(1 - a))
    End If
End Function

Private Function Clara_DistanceSheet(ByVal book As Workbook, ByVal wanted As String, _
    ByRef created As Boolean) As Worksheet
    Dim existing As Worksheet
    On Error Resume Next
    Set existing = book.Worksheets(wanted)
    On Error GoTo 0
    If existing Is Nothing Then
        Set existing = book.Worksheets.Add(After:=book.Worksheets(book.Worksheets.Count))
        existing.Name = Clara_DistanceSafeName(wanted)
        created = True
    Else
        If existing.Type <> xlWorksheet Then
            Err.Raise vbObjectError + 762, "Clara_DistanceMatrix", "Not a worksheet: " & wanted
        End If
        existing.Cells.Clear
        created = False
    End If
    Set Clara_DistanceSheet = existing
End Function

Private Function Clara_DistanceSafeName(ByVal wanted As String) As String
    Dim clean As String
    Dim bad As Variant
    Dim i As Long
    clean = Trim$(wanted)
    bad = Array(Chr$(92), "/", "?", "*", "[", "]", ":")
    For i = LBound(bad) To UBound(bad)
        clean = Replace(clean, CStr(bad(i)), "_")
    Next i
    If Len(clean) = 0 Then clean = "距离矩阵"
    If Len(clean) > 28 Then clean = Left$(clean, 28)
    Clara_DistanceSafeName = clean
End Function'''

        return module_code(
            subtitle_zh="按点位坐标算 N×N 距离或运费矩阵",
            subtitle_en="Build an N×N distance or freight matrix from coordinates",
            procedure="Clara_DistanceMatrix",
            body=body,
        )


@register("SearchRows")
class SearchRows(VbaTemplate):
    name = "SearchRows"
    level = "simple"
    popularity = 45
    # Most people search every column, so never fill this box from a selection.
    no_pick = frozenset({"column"})
    zh_title = "快速展示：跨Sheet工作表查找：命中多处整行（连表头）复制到新Sheet工作表"
    en_title = "Search every sheet and collect the matching rows"
    zh_desc = (
        "在本工作簿的所有工作表里找某个值（如学号），把命中的整行连同表头"
        "抄到一张新工作表：按来源工作表分块，命中的格子用金色标出来。"
    )
    en_desc = (
        "Looks for a value such as a student ID in every worksheet, then copies each "
        "matching row plus its header into a new sheet, grouped by source and highlighted."
    )
    zh_tips = [
        "表头行数按每个工作表分别算，例如 1 表示首行是表头、从第 2 行开始比较。",
        "「包含即可」查 2023001 也会命中 20230011；要精确请选「完全一致」。",
        "结果写在新工作表里，原表不动；同名结果表会先删掉再重建。",
        "命中的行里，凡是空白（含公式算出空文本）的单元格都不搬过去：整列都空的列直接不出现。",
    ]
    en_tips = [
        "Header rows apply to each sheet separately, e.g. 1 means compare from row 2.",
        "Contains mode also finds 20230011 when searching 2023001; pick Exact to avoid that.",
        "The result goes to a new sheet; the sources are not touched. An old result is rebuilt.",
        "Blank cells of a matched row are left out (including formulas that return empty "
        "text), and a column that stays blank is dropped from the result.",
    ]

    form_columns = [
        ["keyword", "match", "column"],
        ["skip", "header_rows", "copy_rows", "target"],
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "keyword",
                "查找内容",
                "Search for",
                required=True,
                zh_hint="如学号 2023001；数字和文字都能查",
                en_hint="A student ID such as 2023001; numbers and text both work",
            ),
            VbaArg(
                "match",
                "匹配方式",
                "Match",
                kind="choice",
                default="contains",
                choices=[
                    ("contains", "包含即可", "Contains"),
                    ("exact", "完全一致", "Exact"),
                ],
                zh_hint="包含更宽松；完全一致要求整格相同",
                en_hint="Contains is looser; Exact needs the whole cell to match",
            ),
            VbaArg(
                "column",
                "只在哪一列找",
                "Only in column",
                default="",
                zh_hint="留空＝每一列都找；确实要限定时才手填，如 A",
                en_hint="Blank searches every column; type a letter only to narrow it",
            ),
            VbaArg(
                "skip",
                "跳过的工作表",
                "Skip sheets",
                default="",
                zh_hint="可留空；多个用逗号分隔，如 汇总,说明",
                en_hint="Optional; separate several names with commas, e.g. 汇总,说明",
            ),
            VbaArg(
                "header_rows",
                "表头行数",
                "Header rows",
                default="1",
                zh_hint="每个工作表最前面几行是表头，不参与比较，如 1 或 7",
                en_hint="Leading header rows in each sheet are skipped, e.g. 1 or 7",
            ),
            VbaArg(
                "copy_rows",
                "表头抄几行",
                "Header rows to copy",
                default="1",
                zh_hint="从表头块的最后一行往前数，通常 1；标题、说明那种装饰行不想抄就留 1",
                en_hint="Counted back from the last header row; usually 1 so title banners stay out",
            ),
            VbaArg(
                "target",
                "结果工作表名",
                "Result sheet",
                default="查找结果",
                zh_hint="不存在会新建，已存在会先删掉重建",
                en_hint="Created when missing, rebuilt when it already exists",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        if not str(values.get("keyword", "")).strip():
            errors.append("请填写要查找的内容 / Provide what to search for")
        match = str(values.get("match", "contains")).strip().lower()
        if match not in ("contains", "exact"):
            errors.append("请选择有效的匹配方式 / Choose a valid match mode")
        column = str(values.get("column", "")).strip()
        if column:
            column_error = _column_error(column)
            if column_error:
                errors.append(column_error)
        header = str(values.get("header_rows", "1")).strip() or "1"
        if not header.isdigit() or not 0 <= int(header) <= 10:
            errors.append("表头行数请填 0–10 / Header rows must be 0-10")
        copy_rows = str(values.get("copy_rows", "1")).strip() or "0"
        if not copy_rows.isdigit() or not 0 <= int(copy_rows) <= 10:
            errors.append("表头抄几行请填 0–10 / Header rows to copy must be 0-10")
        for name in _skip_names(values.get("skip", "")):
            if _bad_sheet_name(name):
                errors.append(
                    f"跳过的工作表名不合法：{name} / Invalid sheet name to skip: {name}"
                )
        target = str(values.get("target", "")).strip()
        if not target:
            errors.append("请填写结果工作表名 / Provide a result sheet name")
        elif _bad_sheet_name(target):
            errors.append(
                "结果工作表名不能含 \\ / ? * [ ] :，且不超过 28 个字符 / "
                "Use a result sheet name without \\ / ? * [ ] : and no more than 28 characters"
            )
        return errors

    def build(self, **kwargs) -> str:
        keyword = str(kwargs.get("keyword", "")).strip()
        match = str(kwargs.get("match", "contains")).strip().lower()
        if match not in ("contains", "exact"):
            match = "contains"
        column = str(kwargs.get("column", "")).strip().upper()
        header_rows = _header_rows(kwargs.get("header_rows", "1"))
        copy_rows = str(kwargs.get("copy_rows", "1")).strip() or "0"
        copy_rows = copy_rows if copy_rows.isdigit() else "1"
        if int(copy_rows) > header_rows:
            copy_rows = str(header_rows)
        target = str(kwargs.get("target", "查找结果")).strip() or "查找结果"
        skip_csv = "," + ",".join(_skip_names(kwargs.get("skip", ""))) + ","
        if skip_csv == ",,":
            skip_csv = ","
        zh_action = f"在所有工作表里找「{keyword}」，命中行连表头抄到「{target}」"
        en_action = f"Find {keyword} in every sheet and copy the rows to {target}"
        body = rf'''Public Sub Clara_SearchRows()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim oldWs As Worksheet
    Dim outWs As Worksheet
    Dim keyText As String
    Dim matchMode As String
    Dim colLetter As String
    Dim skipNames As String
    Dim headerRows As Long
    Dim copyRows As Long
    Dim targetName As String
    Dim outRow As Long
    Dim outCols As Long
    Dim totalHits As Long
    Dim sheetCount As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim firstRow As Long
    Dim r As Long
    Dim c As Long
    Dim hr As Long
    Dim colIndex As Long
    Dim hitRow As Boolean
    Dim hitRows() As Long
    Dim keepCol() As Boolean
    Dim mapCol() As Long
    Dim hitCount As Long
    Dim keepCount As Long
    Dim i As Long
    Dim paint As Range
    Dim srcAll As Range
    Dim grid As Variant
    Dim oldCalc As Long
    Dim titleText As String
    Dim subText As String
    Dim message As String
    Dim fillTitle As Long
    Dim fillBand As Long
    Dim fillHead As Long
    Dim fillAlt As Long
    Dim fillHit As Long
    Dim inkLight As Long
    Dim lineColor As Long

    keyText = {vba_literal(keyword)}
    matchMode = {vba_literal(match)}
    colLetter = {vba_literal(column)}
    skipNames = {vba_literal(skip_csv)}
    headerRows = {header_rows}
    copyRows = {copy_rows}
    targetName = {vba_literal(target)}

    fillTitle = RGB(59, 31, 92)
    fillBand = RGB(31, 78, 121)
    fillHead = RGB(78, 37, 120)
    fillAlt = RGB(247, 242, 255)
    fillHit = RGB(255, 210, 122)
    inkLight = RGB(255, 255, 255)
    lineColor = RGB(201, 182, 228)

    On Error GoTo Failed
    Set wb = ThisWorkbook
    oldCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If Len(keyText) = 0 Then
        Err.Raise vbObjectError + 800, "Clara_SearchRows", "Type what to look for"
    End If
    Application.StatusBar = "ClaraEasyExcel: searching " & keyText & "..."

    ' Start from a clean result sheet so reruns never pile up.
    On Error Resume Next
    Set oldWs = wb.Worksheets(targetName)
    On Error GoTo Failed
    If Not oldWs Is Nothing Then
        If wb.Worksheets.Count > 1 Then oldWs.Delete
        Set oldWs = Nothing
    End If

    Set outWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    outWs.Name = targetName

    outRow = 4
    outCols = 3
    totalHits = 0
    sheetCount = 0

    For Each ws In wb.Worksheets
        If ws.Name <> targetName Then
            If InStr(1, skipNames, "," & ws.Name & ",", vbTextCompare) = 0 Then
                If ws.Type = xlWorksheet Then
                lastRow = Clara_LastRow(ws)
                lastCol = Clara_LastCol(ws)
                If lastRow * lastCol > 2000000 Then
                    ' Stray formatting can inflate UsedRange; fall back to the last
                    ' cell that really holds something before reading the block.
                    lastRow = Clara_LastFilledRow(ws)
                    lastCol = Clara_LastFilledCol(ws)
                End If
                firstRow = headerRows + 1
                If lastRow >= firstRow And lastCol >= 1 Then
                    ' Read the sheet once instead of touching cell by cell: one COM
                    ' call for the whole block makes big sheets many times faster.
                    Set srcAll = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
                    If lastRow = 1 And lastCol = 1 Then
                        ReDim grid(1 To 1, 1 To 1)
                        grid(1, 1) = srcAll.Value
                    Else
                        grid = srcAll.Value
                    End If
                    colIndex = 0
                    If Len(colLetter) > 0 Then
                        colIndex = ws.Range(colLetter & "1").Column
                        If colIndex > lastCol Then colIndex = 0
                    End If
                    ' Pass 1: which rows match, and which columns hold anything at all.
                    ReDim hitRows(1 To lastRow - firstRow + 1)
                    ReDim keepCol(1 To lastCol)
                    ReDim mapCol(1 To lastCol)
                    hitCount = 0
                    For r = firstRow To lastRow
                        hitRow = False
                        If colIndex > 0 Then
                            If Clara_HasKey(grid(r, colIndex), keyText, matchMode) Then
                                hitRow = True
                            End If
                        Else
                            For c = 1 To lastCol
                                If Clara_HasKey(grid(r, c), keyText, matchMode) Then
                                    hitRow = True
                                    Exit For
                                End If
                            Next c
                        End If
                        If hitRow Then
                            hitCount = hitCount + 1
                            hitRows(hitCount) = r
                            For c = 1 To lastCol
                                If Not keepCol(c) Then
                                    If Clara_HasText(grid(r, c)) Then keepCol(c) = True
                                End If
                            Next c
                        End If
                    Next r
                    If hitCount > 0 Then
                        ' Pass 2: a column that stays blank in every matching row is
                        ' dropped, so the empty cells never show up in the result.
                        keepCount = 0
                        For c = 1 To lastCol
                            If keepCol(c) Then
                                keepCount = keepCount + 1
                                mapCol(c) = keepCount
                            End If
                        Next c
                        ' Section band: which sheet these rows came from.
                        Set paint = outWs.Range(outWs.Cells(outRow, 1), _
                            outWs.Cells(outRow, keepCount))
                        paint.Merge
                        outWs.Cells(outRow, 1).Value = ws.Name
                        With paint
                            .Font.Bold = True
                            .Font.Size = 11
                            .Font.Color = inkLight
                            .Interior.Color = fillBand
                            .HorizontalAlignment = xlLeft
                            .VerticalAlignment = xlCenter
                        End With
                        outWs.Rows(outRow).RowHeight = 22
                        outRow = outRow + 1
                        ' Header rows, copied verbatim so each block reads alone.
                        For hr = firstRow - copyRows To firstRow - 1
                            If Clara_RowFilled(grid, hr, lastCol, keepCol) Then
                                Clara_WriteRow outWs, outRow, ws, hr, lastCol, keepCol, mapCol
                                Set paint = outWs.Range(outWs.Cells(outRow, 1), _
                                    outWs.Cells(outRow, keepCount))
                                With paint
                                    .Font.Bold = True
                                    .Font.Color = inkLight
                                    .Interior.Color = fillHead
                                    .VerticalAlignment = xlCenter
                                End With
                                Clara_Box paint, lineColor, xlThin
                                outRow = outRow + 1
                            End If
                        Next hr
                        For i = 1 To hitCount
                            r = hitRows(i)
                            Clara_WriteRow outWs, outRow, ws, r, lastCol, keepCol, mapCol
                            ' Band and border only on filled cells: blanks stay invisible.
                            For c = 1 To lastCol
                                If keepCol(c) Then
                                    If Clara_HasText(grid(r, c)) Then
                                        Set paint = outWs.Cells(outRow, mapCol(c))
                                        If i Mod 2 = 0 Then paint.Interior.Color = fillAlt
                                        Clara_Box paint, lineColor, xlThin
                                    End If
                                End If
                            Next c
                            ' Gold mark on the cells that actually matched.
                            If colIndex > 0 Then
                                If keepCol(colIndex) Then
                                    With outWs.Cells(outRow, mapCol(colIndex))
                                        .Interior.Color = fillHit
                                        .Font.Bold = True
                                        .Font.Color = fillTitle
                                    End With
                                End If
                            Else
                                For c = 1 To lastCol
                                    If keepCol(c) Then
                                        If Clara_HasKey(grid(r, c), keyText, matchMode) Then
                                            With outWs.Cells(outRow, mapCol(c))
                                                .Interior.Color = fillHit
                                                .Font.Bold = True
                                                .Font.Color = fillTitle
                                            End With
                                        End If
                                    End If
                                Next c
                            End If
                            outRow = outRow + 1
                        Next i
                        sheetCount = sheetCount + 1
                        totalHits = totalHits + hitCount
                        If keepCount > outCols Then outCols = keepCount
                        outRow = outRow + 1
                    End If
                End If
            End If
        End If
    End If
    Next ws

    If totalHits = 0 Then
        titleText = "查找「" & keyText & "」：没有找到"
        subText = "换个关键词试试；若编号前后可能带文字，用「包含即可」更宽松。"
    Else
        titleText = "查找「" & keyText & "」：" & CStr(totalHits) & " 行，来自 " & _
            CStr(sheetCount) & " 个工作表"
        subText = "每块上方一行是来源工作表，金色的格子就是命中的位置。"
    End If
    Set paint = outWs.Range(outWs.Cells(1, 1), outWs.Cells(1, outCols))
    paint.Merge
    outWs.Cells(1, 1).Value = titleText
    With paint
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = inkLight
        .Interior.Color = fillTitle
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
    outWs.Rows(1).RowHeight = 32

    Set paint = outWs.Range(outWs.Cells(2, 1), outWs.Cells(2, outCols))
    paint.Merge
    outWs.Cells(2, 1).Value = subText
    With paint
        .Font.Size = 10
        .Font.Color = fillTitle
        .Interior.Color = fillHit
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
    outWs.Rows(2).RowHeight = 20

    outWs.Columns(1).ColumnWidth = 16
    If outCols > 1 Then
        outWs.Columns(2).Resize(, outCols - 1).ColumnWidth = 14
    End If
    outWs.Columns(outCols + 1).Resize(, 12).ColumnWidth = 2

    outWs.Activate
    ActiveWindow.DisplayGridlines = False
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    outWs.Range("A4").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
    outWs.Range("A1").Select

    If totalHits = 0 Then
        message = "No match for " & keyText
    Else
        message = CStr(totalHits) & " row(s) from " & CStr(sheetCount) & " sheet(s) copied to " & targetName
    End If
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If Not outWs Is Nothing Then
        If wb.Worksheets.Count > 1 Then outWs.Delete
    End If
    On Error GoTo 0
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 809, "Clara_SearchRows", message
End Sub

Private Function Clara_LastRow(ByVal ws As Worksheet) As Long
    Dim used As Range
    On Error Resume Next
    Set used = ws.UsedRange
    On Error GoTo 0
    If used Is Nothing Then
        Clara_LastRow = 0
    Else
        Clara_LastRow = used.Row + used.Rows.Count - 1
    End If
End Function

Private Function Clara_LastCol(ByVal ws As Worksheet) As Long
    Dim used As Range
    On Error Resume Next
    Set used = ws.UsedRange
    On Error GoTo 0
    If used Is Nothing Then
        Clara_LastCol = 0
    Else
        Clara_LastCol = used.Column + used.Columns.Count - 1
    End If
End Function

Private Function Clara_HasKey(ByVal rawVal As Variant, ByVal goal As String, _
    ByVal mode As String) As Boolean
    Dim text As String
    If IsError(rawVal) Then Exit Function
    If IsEmpty(rawVal) Then Exit Function
    text = Trim$(CStr(rawVal))
    If Len(text) = 0 Then Exit Function
    If mode = "exact" Then
        Clara_HasKey = (StrComp(text, goal, vbTextCompare) = 0)
    Else
        Clara_HasKey = (InStr(1, text, goal, vbTextCompare) > 0)
    End If
End Function

Private Function Clara_LastFilledRow(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not found Is Nothing Then Clara_LastFilledRow = found.Row
End Function

Private Function Clara_LastFilledCol(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If Not found Is Nothing Then Clara_LastFilledCol = found.Column
End Function

Private Function Clara_HasText(ByVal rawVal As Variant) As Boolean
    If IsError(rawVal) Then Exit Function
    If IsEmpty(rawVal) Then Exit Function
    If IsNull(rawVal) Then Exit Function
    If VarType(rawVal) = vbString Then
        Clara_HasText = (Len(Trim$(CStr(rawVal))) > 0)
    Else
        Clara_HasText = True
    End If
End Function

Private Function Clara_RowFilled(ByRef grid As Variant, ByVal srcRow As Long, _
    ByVal lastCol As Long, ByRef keepCol As Variant) As Boolean
    Dim c As Long
    If srcRow < 1 Then Exit Function
    For c = 1 To lastCol
        If keepCol(c) Then
            If Clara_HasText(grid(srcRow, c)) Then
                Clara_RowFilled = True
                Exit Function
            End If
        End If
    Next c
End Function

Private Sub Clara_WriteRow(ByVal outWs As Worksheet, ByVal outRow As Long, _
    ByVal ws As Worksheet, ByVal srcRow As Long, ByVal lastCol As Long, _
    ByRef keepCol As Variant, ByRef mapCol As Variant)
    Dim srcCell As Range
    Dim srcVal As Variant
    Dim c As Long
    ' Cell by cell, so mixed formats inside one row survive: IDs keep their leading
    ' zeros, dates stay dates, money keeps its decimals and the alignment matches.
    ' Formats go in first, otherwise "00123" would be stored as the number 123.
    For c = 1 To lastCol
        If keepCol(c) Then
            Set srcCell = ws.Cells(srcRow, c)
            srcVal = srcCell.Value
            If Clara_HasText(srcVal) Then
                With outWs.Cells(outRow, mapCol(c))
                    .NumberFormat = srcCell.NumberFormat
                    .HorizontalAlignment = srcCell.HorizontalAlignment
                    .VerticalAlignment = srcCell.VerticalAlignment
                    .IndentLevel = srcCell.IndentLevel
                    .WrapText = srcCell.WrapText
                    .Font.Name = srcCell.Font.Name
                    .Font.Size = srcCell.Font.Size
                    .Font.Bold = srcCell.Font.Bold
                    .Font.Italic = srcCell.Font.Italic
                    .Value = srcVal
                End With
            End If
        End If
    Next c
End Sub

Private Sub Clara_Box(ByVal target As Range, ByVal lineColor As Long, ByVal weight As Long)
    With target.Borders
        .LineStyle = xlContinuous
        .Color = lineColor
        .Weight = weight
    End With
End Sub'''
        return module_code(
            subtitle_zh=zh_action,
            subtitle_en=en_action,
            procedure="Clara_SearchRows",
            body=body,
        )


@register("MonteCarlo")
class MonteCarlo(VbaTemplate):
    name = "MonteCarlo"
    level = "intermediate"
    popularity = 650
    zh_title = "蒙特卡洛模拟（风险区间）"
    en_title = "Monte Carlo simulation (risk range)"
    zh_desc = (
        "给每个事项填「最小 / 最可能 / 最大」，随机抽样几千次，算出总和的 P10 / P50 / P90、"
        "平均值与标准差，并给出分布直方图——回答「最坏大概多少、最可能多少」。"
    )
    en_desc = (
        "Give each item a minimum / most-likely / maximum, sample thousands of times and get "
        "the P10 / P50 / P90 of the total plus mean, standard deviation and a histogram."
    )
    zh_tips = [
        "事项表四列：名称、最小值、最可能、最大值；想加固定项就把三列填成同一个数。",
        "三角分布适合「最可能」很明确的事项（工期、成本）；拿不准就选均匀分布。",
        "模拟次数 100–200000：10000 次通常够用，次数越多 P10/P90 越稳。",
        "随机种子填 0 表示每次都不一样；填一个正整数可以复现同一批结果，方便核对。",
        "结果写在新工作表：左上角是指标（最小值、P10、P50、P90、平均值、标准差），右侧是直方图。",
        "模拟只回答「分布长什么样」，不会替你改任何原始数据。",
    ]
    en_tips = [
        "The item table has four columns: name, minimum, most likely, maximum. Use the same "
        "number three times for a fixed item.",
        "Triangular suits items with a clear most-likely value (duration, cost); pick uniform "
        "when you have no idea.",
        "Trials: 100–200,000. 10,000 is usually enough; more trials steady the P10/P90.",
        "Seed 0 means a fresh run each time; a positive seed reproduces the same numbers.",
        "Results go to a new sheet: metrics on the left, histogram on the right.",
        "The simulation only describes the distribution; it never edits the source data.",
    ]

    form_columns = [
        ["sheet", "item_range"],
        ["trials", "distribution"],
        ["seed", "decimals"],
        ["target"],
    ]

    def args(self) -> list[VbaArg]:
        return [
            VbaArg(
                "sheet",
                "工作表",
                "Worksheet",
                zh_hint="事项表所在工作表，留空表示当前表",
                en_hint="Sheet holding the items; blank means the active sheet",
            ),
            VbaArg(
                "item_range",
                "事项表区域",
                "Item table range",
                default="A2:D6",
                required=True,
                zh_hint="先点这个框，再到 Excel 里框选事项表即可自动识别；四列：名称、最小值、最可能、最大值",
                en_hint="Click this box, then drag over the item table in Excel; "
                "four columns: name, minimum, most likely, maximum",
            ),
            VbaArg(
                "trials",
                "模拟次数",
                "Trials",
                default="10000",
                zh_hint="100–200000，常用 10000",
                en_hint="100–200,000; 10,000 is typical",
            ),
            VbaArg(
                "distribution",
                "分布类型",
                "Distribution",
                kind="choice",
                default="triangular",
                choices=[
                    ("triangular", "三角分布（有最可能值）", "Triangular (has a mode)"),
                    ("uniform", "均匀分布（只给区间）", "Uniform (range only)"),
                ],
                zh_hint="三角分布更适合工期、成本这类估算",
                en_hint="Triangular suits duration and cost estimates",
            ),
            VbaArg(
                "seed",
                "随机种子",
                "Random seed",
                default="0",
                zh_hint="0 表示每次不同；填正整数可复现同一批结果",
                en_hint="0 means random each run; a positive number reproduces the run",
            ),
            VbaArg(
                "decimals",
                "保留小数位",
                "Decimals",
                default="2",
                zh_hint="0–4，结果按四舍五入显示",
                en_hint="0–4; results are rounded",
            ),
            VbaArg(
                "target",
                "结果工作表名",
                "Result sheet",
                default="模拟结果",
                zh_hint="不存在会新建，已存在会先清空",
                en_hint="Created when missing, cleared when it exists",
            ),
        ]

    def validate(self, values: dict[str, str]) -> list[str]:
        errors: list[str] = []
        sheet = str(values.get("sheet", "")).strip()
        if sheet and _bad_sheet_name(sheet):
            errors.append("工作表名称不合法 / Invalid worksheet name")
        address = str(values.get("item_range", "")).strip()
        if not re.fullmatch(
            r"(?:[^!]+!)?\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+", address
        ):
            errors.append("事项表请写成 A2:D6 这样的区域 / Item table must be a range such as A2:D6")
        raw_trials = str(values.get("trials", "10000")).strip() or "10000"
        if not raw_trials.isdigit() or not 100 <= int(raw_trials) <= 200000:
            errors.append("模拟次数请填 100–200000 / Trials must be 100-200000")
        if str(values.get("distribution", "triangular")).strip().lower() not in (
            "triangular",
            "uniform",
        ):
            errors.append("分布类型不认识 / Unknown distribution")
        raw_seed = str(values.get("seed", "0")).strip() or "0"
        if not raw_seed.isdigit():
            errors.append("随机种子请填 0 或正整数 / Seed must be 0 or a positive number")
        raw_decimals = str(values.get("decimals", "2")).strip() or "2"
        if not raw_decimals.isdigit() or not 0 <= int(raw_decimals) <= 4:
            errors.append("保留小数位请填 0–4 / Decimals must be 0-4")
        if _bad_sheet_name(str(values.get("target", "")).strip()):
            errors.append("结果工作表名不合法 / Invalid result sheet name")
        return errors

    def build(self, **kwargs) -> str:
        sheet = str(kwargs.get("sheet", "")).strip()
        address = str(kwargs.get("item_range", "A2:D6")).strip() or "A2:D6"
        raw_trials = str(kwargs.get("trials", "10000")).strip() or "10000"
        trials = int(raw_trials) if raw_trials.isdigit() else 10000
        trials = max(100, min(200000, trials))
        distribution = str(kwargs.get("distribution", "triangular")).strip().lower()
        if distribution not in ("triangular", "uniform"):
            distribution = "triangular"
        raw_seed = str(kwargs.get("seed", "0")).strip() or "0"
        seed = int(raw_seed) if raw_seed.isdigit() else 0
        raw_decimals = str(kwargs.get("decimals", "2")).strip() or "2"
        decimals = int(raw_decimals) if raw_decimals.isdigit() and 0 <= int(raw_decimals) <= 4 else 2
        target = str(kwargs.get("target", "模拟结果")).strip() or "模拟结果"

        body = f'''Public Sub Clara_MonteCarlo()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim outWs As Worksheet
    Dim tmpWs As Worksheet
    Dim items As Variant
    Dim sheetKey As String
    Dim itemAddress As String
    Dim targetName As String
    Dim distName As String
    Dim trials As Long
    Dim seedValue As Long
    Dim decimals As Long
    Dim rowsTotal As Long
    Dim itemCount As Long
    Dim itemNames() As String
    Dim lows() As Double
    Dim modes() As Double
    Dim highs() As Double
    Dim samples() As Double
    Dim pack() As Double
    Dim bins() As Long
    Dim binWidth As Double
    Dim binCount As Long
    Dim i As Long
    Dim j As Long
    Dim t As Long
    Dim total As Double
    Dim u As Double
    Dim lo As Double
    Dim md As Double
    Dim hi As Double
    Dim minTotal As Double
    Dim maxTotal As Double
    Dim sumTotal As Double
    Dim sqTotal As Double
    Dim meanVal As Double
    Dim sdVal As Double
    Dim p10 As Double
    Dim p50 As Double
    Dim p90 As Double
    Dim idx As Long
    Dim created As Boolean
    Dim tmpCreated As Boolean
    Dim message As String
    Dim chartObj As ChartObject
    Dim histChart As Chart
    Dim labels As Variant
    Dim labelFmt As String
    Dim barColor As Long
    Dim p10bin As Long
    Dim p50bin As Long
    Dim p90bin As Long

    sheetKey = {vba_literal(sheet)}
    itemAddress = {vba_literal(address)}
    targetName = {vba_literal(target)}
    distName = {vba_literal(distribution)}
    trials = {trials}
    seedValue = {seed}
    decimals = {decimals}

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "ClaraEasyExcel: running " & CStr(trials) & " trials..."

    Set wb = ThisWorkbook
    If Len(sheetKey) = 0 Then
        Set ws = wb.ActiveSheet
    Else
        Set ws = wb.Worksheets(sheetKey)
    End If

    items = ws.Range(itemAddress).Value
    If IsArray(items) Then
        rowsTotal = UBound(items, 1)
        If UBound(items, 2) < 4 Then
            Err.Raise vbObjectError + 770, "Clara_MonteCarlo", _
                "The item table needs four columns: name, minimum, most likely, maximum"
        End If
    Else
        rowsTotal = 0
    End If
    If rowsTotal < 1 Then
        Err.Raise vbObjectError + 771, "Clara_MonteCarlo", "The item table is empty"
    End If

    ReDim itemNames(1 To rowsTotal)
    ReDim lows(1 To rowsTotal)
    ReDim modes(1 To rowsTotal)
    ReDim highs(1 To rowsTotal)
    itemCount = 0
    For i = 1 To rowsTotal
        If IsNumeric(items(i, 2)) And IsNumeric(items(i, 4)) Then
            If Len(Trim$(CStr(items(i, 2)))) > 0 And Len(Trim$(CStr(items(i, 4)))) > 0 Then
                itemCount = itemCount + 1
                itemNames(itemCount) = Trim$(CStr(items(i, 1)))
                If Len(itemNames(itemCount)) = 0 Then itemNames(itemCount) = "事项" & CStr(itemCount)
                lows(itemCount) = CDbl(items(i, 2))
                highs(itemCount) = CDbl(items(i, 4))
                If IsNumeric(items(i, 3)) And Len(Trim$(CStr(items(i, 3)))) > 0 Then
                    modes(itemCount) = CDbl(items(i, 3))
                Else
                    modes(itemCount) = (lows(itemCount) + highs(itemCount)) / 2
                End If
                If highs(itemCount) < lows(itemCount) Then
                    u = highs(itemCount)
                    highs(itemCount) = lows(itemCount)
                    lows(itemCount) = u
                End If
                If modes(itemCount) < lows(itemCount) Then modes(itemCount) = lows(itemCount)
                If modes(itemCount) > highs(itemCount) Then modes(itemCount) = highs(itemCount)
            End If
        End If
    Next i
    If itemCount < 1 Then
        Err.Raise vbObjectError + 772, "Clara_MonteCarlo", _
            "No usable item: the minimum and maximum must be numbers"
    End If

    If seedValue > 0 Then
        Randomize seedValue
    Else
        Randomize
    End If

    ReDim samples(1 To trials)
    For t = 1 To trials
        total = 0
        For i = 1 To itemCount
            lo = lows(i)
            md = modes(i)
            hi = highs(i)
            u = Rnd()
            If hi <= lo Then
                total = total + lo
            ElseIf distName = "uniform" Then
                total = total + lo + (hi - lo) * u
            ElseIf u < (md - lo) / (hi - lo) Then
                total = total + lo + Sqr(u * (hi - lo) * (md - lo))
            Else
                total = total + hi - Sqr((1 - u) * (hi - lo) * (hi - md))
            End If
        Next i
        samples(t) = total
        sumTotal = sumTotal + total
        sqTotal = sqTotal + total * total
        If t = 1 Then
            minTotal = total
            maxTotal = total
        ElseIf total < minTotal Then
            minTotal = total
        ElseIf total > maxTotal Then
            maxTotal = total
        End If
    Next t

    meanVal = sumTotal / trials
    If trials > 1 Then
        sdVal = Sqr((sqTotal - trials * meanVal * meanVal) / (trials - 1))
    Else
        sdVal = 0
    End If

    ' Percentiles need sorted data; one temporary sheet is cheaper than a sort
    ' routine and it is deleted again before the macro returns.
    Set tmpWs = Clara_MonteTempSheet(wb, "ClaraMC临时")
    tmpCreated = True
    ReDim pack(1 To trials, 1 To 1)
    For t = 1 To trials
        pack(t, 1) = samples(t)
    Next t
    tmpWs.Range(tmpWs.Cells(1, 1), tmpWs.Cells(trials, 1)).Value = pack
    p10 = Application.WorksheetFunction.Percentile(tmpWs.Range(tmpWs.Cells(1, 1), _
        tmpWs.Cells(trials, 1)), 0.1)
    p50 = Application.WorksheetFunction.Percentile(tmpWs.Range(tmpWs.Cells(1, 1), _
        tmpWs.Cells(trials, 1)), 0.5)
    p90 = Application.WorksheetFunction.Percentile(tmpWs.Range(tmpWs.Cells(1, 1), _
        tmpWs.Cells(trials, 1)), 0.9)
    tmpWs.Delete
    tmpCreated = False

    binCount = 10
    binWidth = (maxTotal - minTotal) / binCount
    ReDim bins(1 To binCount)
    If binWidth > 0 Then
        For t = 1 To trials
            idx = Int((samples(t) - minTotal) / binWidth) + 1
            If idx < 1 Then idx = 1
            If idx > binCount Then idx = binCount
            bins(idx) = bins(idx) + 1
        Next t
    Else
        bins(1) = trials
    End If

    Set outWs = Clara_MonteSheet(wb, targetName, created)
    outWs.Cells(1, 1).Value = "蒙特卡洛模拟"
    outWs.Cells(2, 1).Value = "模拟次数"
    outWs.Cells(2, 2).Value = trials
    outWs.Cells(3, 1).Value = "分布"
    If distName = "uniform" Then
        outWs.Cells(3, 2).Value = "均匀分布"
    Else
        outWs.Cells(3, 2).Value = "三角分布"
    End If
    outWs.Cells(4, 1).Value = "事项数"
    outWs.Cells(4, 2).Value = itemCount
    outWs.Cells(5, 1).Value = "最小值"
    outWs.Cells(6, 1).Value = "P10（偏低）"
    outWs.Cells(7, 1).Value = "P50（中位数）"
    outWs.Cells(8, 1).Value = "P90（偏高，留余量）"
    outWs.Cells(9, 1).Value = "平均值"
    outWs.Cells(10, 1).Value = "标准差"
    outWs.Cells(5, 2).Value = Application.WorksheetFunction.Round(minTotal, decimals)
    outWs.Cells(6, 2).Value = Application.WorksheetFunction.Round(p10, decimals)
    outWs.Cells(7, 2).Value = Application.WorksheetFunction.Round(p50, decimals)
    outWs.Cells(8, 2).Value = Application.WorksheetFunction.Round(p90, decimals)
    outWs.Cells(9, 2).Value = Application.WorksheetFunction.Round(meanVal, decimals)
    outWs.Cells(10, 2).Value = Application.WorksheetFunction.Round(sdVal, decimals)

    outWs.Cells(12, 1).Value = "区间下限"
    outWs.Cells(12, 2).Value = "区间上限"
    outWs.Cells(12, 3).Value = "次数"
    outWs.Cells(12, 4).Value = "占比"
    For j = 1 To binCount
        outWs.Cells(12 + j, 1).Value = Application.WorksheetFunction.Round( _
            minTotal + binWidth * (j - 1), decimals)
        outWs.Cells(12 + j, 2).Value = Application.WorksheetFunction.Round( _
            minTotal + binWidth * j, decimals)
        outWs.Cells(12 + j, 3).Value = bins(j)
        outWs.Cells(12 + j, 4).Value = bins(j) / trials
        outWs.Cells(12 + j, 4).NumberFormat = "0.0%"
    Next j

    ' The table above is the data; the chart below is the picture of the same data.
    ' Percentile buckets are highlighted so the body of the distribution stands out.
    p10bin = 1
    p50bin = 1
    p90bin = 1
    If binWidth > 0 Then
        p10bin = Clara_MonteBin(p10, minTotal, binWidth, binCount)
        p50bin = Clara_MonteBin(p50, minTotal, binWidth, binCount)
        p90bin = Clara_MonteBin(p90, minTotal, binWidth, binCount)
    End If
    labelFmt = "0"
    If decimals > 0 Then labelFmt = "0." & String$(decimals, "0")
    ReDim labels(1 To binCount)
    For j = 1 To binCount
        labels(j) = Format$(minTotal + binWidth * (j - 1), labelFmt) & "-" & _
            Format$(minTotal + binWidth * j, labelFmt)
    Next j

    On Error Resume Next
    outWs.ChartObjects.Delete
    Set chartObj = outWs.ChartObjects.Add(Left:=outWs.Cells(24, 1).Left, _
        Top:=outWs.Cells(24, 1).Top, Width:=560, Height:=260)
    If Not chartObj Is Nothing Then
        Set histChart = chartObj.Chart
        histChart.ChartType = xlColumnClustered
        histChart.SetSourceData Source:=outWs.Range(outWs.Cells(13, 3), outWs.Cells(22, 3))
        histChart.SeriesCollection(1).Name = "次数"
        histChart.SeriesCollection(1).XValues = labels
        histChart.HasTitle = True
        histChart.ChartTitle.Text = "模拟结果分布（" & CStr(trials) & " 次）"
        histChart.HasLegend = False
        histChart.Axes(xlValue).HasTitle = True
        histChart.Axes(xlValue).AxisTitle.Text = "次数"
        histChart.Axes(xlCategory).HasTitle = True
        histChart.Axes(xlCategory).AxisTitle.Text = "结果区间"
        histChart.ChartGroups(1).GapWidth = 20
        For j = 1 To binCount
            barColor = RGB(107, 63, 160)
            If j = p10bin Or j = p90bin Then barColor = RGB(140, 104, 190)
            If j = p50bin Then barColor = RGB(255, 210, 122)
            histChart.SeriesCollection(1).Points(j).Format.Fill.ForeColor.RGB = barColor
        Next j
    End If
    On Error GoTo Failed

    outWs.Cells(1, 6).Value = "事项"
    outWs.Cells(1, 7).Value = "最小值"
    outWs.Cells(1, 8).Value = "最可能"
    outWs.Cells(1, 9).Value = "最大值"
    For i = 1 To itemCount
        outWs.Cells(i + 1, 6).Value = itemNames(i)
        outWs.Cells(i + 1, 7).Value = lows(i)
        outWs.Cells(i + 1, 8).Value = modes(i)
        outWs.Cells(i + 1, 9).Value = highs(i)
    Next i

    outWs.Rows(1).Font.Bold = True
    outWs.Rows(12).Font.Bold = True
    outWs.Columns(1).ColumnWidth = 16
    outWs.Columns(2).ColumnWidth = 14
    outWs.Columns(6).ColumnWidth = 16

    message = CStr(trials) & " trials: P10 " & Format$(p10, "0.0") & _
        ", P50 " & Format$(p50, "0.0") & ", P90 " & Format$(p90, "0.0")
    outWs.Activate
    Application.StatusBar = "ClaraEasyExcel: " & message
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub

Failed:
    message = Err.Description
    On Error Resume Next
    If tmpCreated And Not tmpWs Is Nothing Then tmpWs.Delete
    If created And Not outWs Is Nothing Then outWs.Delete
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Err.Raise vbObjectError + 779, "Clara_MonteCarlo", message
End Sub

Private Function Clara_MonteTempSheet(ByVal book As Workbook, ByVal wanted As String) As Worksheet
    Dim existing As Worksheet
    Dim counter As Long
    Dim sheetName As String
    On Error Resume Next
    Set existing = book.Worksheets(wanted)
    On Error GoTo 0
    If Not existing Is Nothing Then existing.Delete
    Set existing = book.Worksheets.Add(After:=book.Worksheets(book.Worksheets.Count))
    sheetName = wanted
    Do While Clara_MonteNameTaken(book, sheetName)
        counter = counter + 1
        sheetName = Left$(wanted, 20) & CStr(counter)
    Loop
    existing.Name = sheetName
    Set Clara_MonteTempSheet = existing
End Function

Private Function Clara_MonteNameTaken(ByVal book As Workbook, ByVal wanted As String) As Boolean
    Dim sheet As Worksheet
    On Error Resume Next
    Set sheet = book.Worksheets(wanted)
    On Error GoTo 0
    Clara_MonteNameTaken = Not sheet Is Nothing
End Function

Private Function Clara_MonteBin(ByVal value As Double, ByVal base As Double, _
    ByVal width As Double, ByVal count As Long) As Long
    Dim idx As Long
    idx = Int((value - base) / width) + 1
    If idx < 1 Then idx = 1
    If idx > count Then idx = count
    Clara_MonteBin = idx
End Function

Private Function Clara_MonteSheet(ByVal book As Workbook, ByVal wanted As String, _
    ByRef created As Boolean) As Worksheet
    Dim existing As Worksheet
    On Error Resume Next
    Set existing = book.Worksheets(wanted)
    On Error GoTo 0
    If existing Is Nothing Then
        Set existing = book.Worksheets.Add(After:=book.Worksheets(book.Worksheets.Count))
        existing.Name = Clara_MonteSafeName(wanted)
        created = True
    Else
        If existing.Type <> xlWorksheet Then
            Err.Raise vbObjectError + 773, "Clara_MonteCarlo", "Not a worksheet: " & wanted
        End If
        existing.Cells.Clear
        created = False
    End If
    Set Clara_MonteSheet = existing
End Function

Private Function Clara_MonteSafeName(ByVal wanted As String) As String
    Dim clean As String
    Dim bad As Variant
    Dim i As Long
    clean = Trim$(wanted)
    bad = Array(Chr$(92), "/", "?", "*", "[", "]", ":")
    For i = LBound(bad) To UBound(bad)
        clean = Replace(clean, CStr(bad(i)), "_")
    Next i
    If Len(clean) = 0 Then clean = "模拟结果"
    If Len(clean) > 28 Then clean = Left$(clean, 28)
    Clara_MonteSafeName = clean
End Function'''

        return module_code(
            subtitle_zh="随机抽样几千次，给出风险区间与直方图",
            subtitle_en="Sample thousands of trials for a risk range and histogram",
            procedure="Clara_MonteCarlo",
            body=body,
        )
