"""VBA template registry, argument validation, and static checks."""

import pytest

from mkr.vba import all_template_names, check_code, get_template

EXPECTED_ORDER = [
    "MERGESHEETS",
    "SPLITBYCOLUMN",
    "RENAMESHEETS",
    "DELETEBLANKROWS",
    "SEARCHROWS",
    "REPLACEINRANGE",
    "EXPORTPDF",
    "SERIALNUMBERS",
    "DEDUPEROWS",
    "MERGEDOWN",
    "UNMERGEANDFILL",
    "AMOUNTWORDS",
    "FILLBLANKS",
    "CLEANTEXT",
    "SPLITCELLTEXT",
    "MERGEFOLDERWORKBOOKS",
    "SPLITTOWORKBOOKS",
    "FUZZDATA",
    "MASKFIELDS",
    "TIEREDCALC",
    "MOVECOLUMNSTOSHEET",
    "RECONCILESHEETS",
    "SUBTOTALBYGROUP",
    "BATCHCONVERTFORMAT",
    "DISTANCEMATRIX",
    "MONTECARLO",
    "FOLDERPIPELINE",
    "SHEETMANAGER",
    "FIXTEXTNUMBERS",
    "CONDITIONALROWS",
    "SHEETINDEX",
    "PAYSLIPS",
]


def test_templates_are_ordered_by_beginner_frequency():
    assert all_template_names() == EXPECTED_ORDER


def test_every_template_builds_clean_compilable_code():
    for name in all_template_names():
        template = get_template(name)
        assert template is not None
        code = template.build()
        assert code.startswith("Option Explicit")
        assert f"Public Sub {template.module_name}()" in code
        assert "MsgBox" not in code
        assert "Attribute VB_Name" not in code  # set through VBComponents.Name
        issues = check_code(code)
        assert [i for i in issues if i.severity == "error"] == []
        assert issues == []


def test_merge_branch_uses_literal_header_and_prefix_choices():
    template = get_template("MergeSheets")
    kept = template.build(target="总表", keep_header="yes", prefix="月")
    skipped = template.build(target="总表", keep_header="no", prefix="")

    assert 'targetName = "总表"' in kept
    assert 'keepHeader = True' in kept
    assert 'prefixText = "月"' in kept
    assert 'keepHeader = False' in skipped
    assert 'prefixText = ""' in skipped
    assert "Paste:=xlPasteValuesAndNumberFormats" in kept
    assert "Paste:=xlPasteFormats" in kept
    assert "dst.Rows(dstRow).RowHeight = src.Rows(1).RowHeight" in kept
    assert "dst.Rows(dstRow + c - 1).RowHeight" in kept
    assert "dst.Columns(c).ColumnWidth = ws.Columns" in kept


def test_reserved_word_as_variable_name_is_blocked():
    # "Dim local As String" is a compile error in VBA, and one compile error
    # stops the whole module: the macro never runs.  It shipped once in
    # MASKFIELDS, so the validator has to catch it before the module is written.
    bad = 'Option Explicit\n\nPublic Sub Clara_Demo()\n    Dim local As String\nEnd Sub\n'
    issues = [issue for issue in check_code(bad) if issue.severity == "error"]

    assert len(issues) == 1
    assert "local" in issues[0].zh_message
    assert issues[0].line == 4


def test_contextual_keywords_stay_usable_as_names():
    # Name, Date and Format are legal identifiers — flagging them would block
    # templates that work fine in Excel.
    fine = (
        "Option Explicit\n\n"
        "Private Function Clara_Exists(ByVal wb As Workbook, ByVal name As String) As Boolean\n"
        "    Dim sheetName As String\n"
        "    Dim Date1 As Long\n"
        "    sheetName = name\n"
        "    Date1 = Len(sheetName)\n"
        "End Function\n"
    )

    assert [issue for issue in check_code(fine) if issue.severity == "error"] == []


def test_tiered_calc_skips_a_tall_title_and_tier_block():
    # The bundled example keeps titles, the tier table and the data header in
    # rows 1–14; header_rows must therefore accept more than ten rows, or the
    # tier table would be scanned as data and overwritten.
    template = get_template("TieredCalc")
    values = {
        "sheet": "案例数据",
        "value_column": "B",
        "header_rows": "14",
        "tier_range": "A7:C11",
        "result_column": "C",
        "method": "progressive",
        "decimals": "2",
    }

    assert template.validate(values) == []
    code = template.build(**values)
    assert "headerRows = 14" in code
    # The tier rows are numbers too: they must never be read or overwritten,
    # whatever the header count says.
    assert "Set tierRange = ws.Range(tierAddress)" in code
    assert "tierOnDataSheet" in code
    assert "tierHitsColumns" in code
    assert "i >= tierFirstRow And i <= tierLastRow" in code
    # A tier table parked beside the data (G2:I5 next to B/C) must not hide
    # the data rows: protection only applies when the columns overlap.
    side_by_side = template.build(**dict(values, value_column="B", result_column="C",
                                         tier_range="G2:I5"))
    assert "Or tierRange.Column > 3" in side_by_side
    assert template.validate(dict(values, header_rows="50")) == []
    assert template.validate(dict(values, header_rows="51"))
    assert "headerRows = 1" in template.build(**dict(values, header_rows="x"))


def test_split_column_and_rename_args_are_validated():
    split = get_template("SplitByColumn")
    rename = get_template("RenameSheets")

    assert split.validate({"column": "A", "sheet": "", "keep_header": "yes"}) == []
    assert split.validate({"column": "1", "sheet": "", "keep_header": "yes"})
    assert rename.validate({"prefix": "报表", "start": "1"}) == []
    assert rename.validate({"prefix": "", "start": "0"})


def test_split_by_column_compiles_and_retries_conflicting_sheet_names():
    code = get_template("SplitByColumn").build(column="J")
    # Worksheet has no Worksheet member; this used to break compilation at run time.
    assert "src.Worksheet" not in code
    assert 'src.Range(colLetter & "1").Column' in code
    # Excel treats full-width and half-width sheet names as duplicates.
    assert "Clara_UniqueSheetName dst, baseName" in code
    assert "Paste:=xlPasteValuesAndNumberFormats" in code
    assert "Paste:=xlPasteFormats" in code
    assert "dst.Columns(c).ColumnWidth = src.Columns" in code
    assert "dst.Rows(i).RowHeight = src.Rows" in code
    assert "keepSet.Exists(i)" in code


def test_replace_escapes_quotes_and_rejects_bad_range():
    template = get_template("ReplaceInRange")
    code = template.build(
        sheet="",
        range="A1:B9",
        find='a"b',
        replace="X",
        match_case="yes",
        whole_cell="no",
    )
    assert 'findText = "a""b"' in code
    assert 'matchCase = True' in code
    assert template.validate({"find": "x", "range": "A1:B9"}) == []
    assert template.validate({"find": "x", "range": "J:J"}) == []
    assert template.validate({"find": "x", "range": "A:C"}) == []
    assert template.validate({"find": "x", "range": "3:9"}) == []
    assert template.validate({"find": "x", "range": "$J:$J"}) == []
    assert template.validate({"find": "x", "range": "J"})
    assert template.validate({"find": "x", "range": "A1:"})
    assert template.validate({"find": "", "range": ""})


def test_pdf_template_can_export_a_file_without_an_open_workbook():
    template = get_template("ExportPdf")
    code = template.build(separate="yes", folder="", source=r"C:\报表\销售.xlsx")
    assert template.needs_workbook is False
    assert 'sourcePath = "C:\\报表\\销售.xlsx"' in code
    assert "ReadOnly:=True" in code
    assert "openedHere" in code
    assert "Clara_PdfOpenBook" in code
    assert "Clara_PdfPickFile" in code
    assert "Application.GetOpenFilename" in code
    assert r'outDir = wb.Path & "\PDF"' in code
    # A blank source falls back to the current/open workbook; keep the guard
    # for an unsaved live workbook.
    blank = template.build(separate="no", folder="")
    assert 'sourcePath = ""' in blank
    assert "Save the workbook before exporting" in blank
    assert template.validate({"source": "", "separate": "no", "folder": ""}) == []
    assert template.validate({"source": r"C:\nope.xlsx", "separate": "no", "folder": ""})


def test_validator_blocks_dialogs_and_unrestored_state():
    issues = check_code(
        "Option Explicit\n"
        "Public Sub Bad()\n"
        "    Application.ScreenUpdating = False\n"
        "    MsgBox \"hi\"\n"
        "End Sub\n"
    )
    messages = [(i.severity, i.zh_message) for i in issues]
    assert any(severity == "error" and "MsgBox" in text for severity, text in messages)
    assert any("屏幕刷新" in text for _, text in messages)


def test_validator_blocks_unbalanced_blocks():
    issues = check_code(
        "Option Explicit\n"
        "Public Sub Broken()\n"
        "    If True Then\n"
        "End Sub\n"
    )
    assert any(i.severity == "error" for i in issues)


def test_validator_accepts_single_block_and_inline_if():
    issues = check_code(
        "Option Explicit\n"
        "Public Sub Fine()\n"
        "    Dim i As Long\n"
        "    If i = 0 Then i = 1\n"
        "    If i > 0 Then\n"
        "        i = i + 1\n"
        "    End If\n"
        "End Sub\n"
    )
    assert issues == []


def test_merge_folder_workbooks_opens_read_only_and_closes(tmp_path):
    template = get_template("MergeFolderWorkbooks")
    code = template.build(
        folder=str(tmp_path),
        sheet="2",
        header_rows="1",
        add_source="yes",
        target="汇总",
    )
    assert f"folderPath = \"{tmp_path}\"" in code
    assert "ReadOnly:=True" in code
    assert "srcWb.Close SaveChanges:=False" in code
    assert "Set outWb = Workbooks.Add" in code
    assert "outWb.SaveAs" in code
    assert "FileFormat:=51" in code
    assert "wb.Name" not in code
    # The first file is the style base; appended files keep their own formats
    # and only their cell size follows the first file.
    assert "firstSheet.Copy After:=outWb.Worksheets(1)" in code
    assert "Paste:=xlPasteValuesAndNumberFormats" in code
    assert "Paste:=xlPasteFormats" in code
    assert "src.Cells(headerRows + 1, srcLastCol).Copy" in code
    assert "dst.Columns.AutoFit" not in code
    # The merged file is written into the folder, so no workbook is needed.
    assert template.needs_workbook is False
    assert "headerRows = 1" in code
    assert "addSource = True" in code
    assert "*.xls*" in code
    assert template.validate({"folder": str(tmp_path), "target": "汇总", "header_rows": "1"}) == []
    assert template.validate({"folder": "", "target": "汇总", "header_rows": "1"})
    assert template.validate({"folder": str(tmp_path), "target": "汇总", "header_rows": "11"})
    # The sheet box is optional: blank means each file's current sheet.
    sheet_arg = next(arg for arg in template.args() if arg.key == "sheet")
    assert sheet_arg.default == ""
    blank = template.build(
        folder=str(tmp_path), sheet="", header_rows="1", add_source="no", target="汇总",
    )
    assert 'sheetKey = ""' in blank
    assert "Set Clara_MergeFolderSheet = wb.ActiveSheet" in blank


def test_split_to_workbooks_validates_and_writes_xlsx(tmp_path):
    template = get_template("SplitToWorkbooks")
    source = tmp_path / "销售.xlsx"
    source.write_bytes(b"x")
    code = template.build(
        source=str(source),
        sheet="数据",
        column="B",
        header_rows="1",
        prefix_mode="custom",
        prefix_text="订单",
        folder=r"D:\输出",
    )
    assert 'colLetter = "B"' in code
    assert 'prefixText = "订单"' in code
    assert 'prefixMode = "custom"' in code
    assert 'prefixDigits = 2' in code
    assert f'sourcePath = "{source}"' in code
    assert 'outDir = "D:\\输出"' in code
    assert "FileFormat:=51" in code
    assert "Clara_SplitSetSheetName" in code
    assert "Clara_SplitBuildName" in code
    assert "Paste:=xlPasteValuesAndNumberFormats" in code
    assert "Paste:=xlPasteFormats" in code
    assert "dst.Rows(r).RowHeight = src.Rows" in code
    assert "keepSet.Exists(r)" in code
    # Same simplified logic as the folder merge: a source file is read and
    # the new files land beside it, so no workbook has to be open.
    assert template.needs_workbook is False
    assert "ReadOnly:=True" in code
    assert "Clara_SplitFindOpen" in code
    assert "Clara_SplitPickFile" in code
    assert "Clara_SplitSortArray" in code
    assert "openedHere" in code
    blank_folder = template.build(source=str(source), column="A", folder="")
    assert "If Len(outDir) = 0 Then outDir = Clara_SplitFolderOf(srcWb.FullName)" in blank_folder
    # Validate with new arg names
    good = {
        "source": str(source), "column": "A", "header_rows": "1",
        "prefix_mode": "custom", "prefix_text": "拆分", "prefix_digits": "2",
        "folder": "",
    }
    assert template.validate(good) == []
    # Numbered modes: pinyin and order both produce numbered files
    pinyin = template.build(source=str(source), column="A", prefix_mode="pinyin", prefix_text="", prefix_digits="3")
    assert 'prefixMode = "pinyin"' in pinyin
    assert 'prefixDigits = 3' in pinyin
    assert 'mask = String$(prefixDigits, "0")' in pinyin
    assert 'Case "pinyin"' in pinyin
    assert "Clara_SplitSortArray(orderedKeys)" in pinyin
    order = template.build(source=str(source), column="A", prefix_mode="order", prefix_text="批次A", prefix_digits="2")
    assert 'prefixMode = "order"' in order
    # The stroke style was removed: it is no longer offered and must be rejected.
    mode_arg = next(a for a in template.args() if a.key == "prefix_mode")
    assert "stroke" not in {c[0] for c in mode_arg.choices}
    assert template.validate(dict(good, prefix_mode="stroke"))
    assert template.validate(dict(good, prefix_mode="pinyin")) == []
    # Validation of the new args
    bad_mode = dict(good, prefix_mode="weird")
    assert template.validate(bad_mode)
    bad_chars = dict(good, prefix_text="a/b")
    assert template.validate(bad_chars)
    bad_digits = dict(good, prefix_digits="12")
    assert template.validate(bad_digits)
    bad_digits2 = dict(good, prefix_digits="x")
    assert template.validate(bad_digits2)
    # Old arg names still exist as defaults don't break the rest of the file
    assert template.validate({"column": "A", "header_rows": "1", "folder": ""}) == []
    assert template.validate({"source": r"C:\nope.xlsx", "column": "A", "header_rows": "1", "folder": ""})
    assert template.validate({"column": "1", "header_rows": "1", "folder": ""})
    assert template.validate({"column": "A", "header_rows": "x", "folder": ""})


def test_source_file_args_are_marked_so_the_gui_can_prefill_them():
    """Split/Export PDF's source-file box auto-fills the frontmost workbook."""
    split = get_template("SplitToWorkbooks")
    pdf = get_template("ExportPdf")
    split_source = next(a for a in split.args() if a.key == "source")
    pdf_source = next(a for a in pdf.args() if a.key == "source")
    assert split_source.role == "source_file"
    assert pdf_source.role == "source_file"
    # Ordinary fields carry no role, so nothing else gets auto-filled.
    assert all(a.role == "" for a in get_template("MergeSheets").args())


def test_dedupe_builds_first_or_last_and_validates_keys():
    template = get_template("DedupeRows")
    first = template.build(
        sheet="数据", key_columns="A,C", keep="first", header_rows="2", target="去重"
    )
    assert 'keysText = "A,C"' in first
    assert "keepLast = False" in first
    assert "headerRows = 2" in first
    assert 'targetName = "去重"' in first
    last = template.build(keep="last")
    assert "keepLast = True" in last
    nth = template.build(key_columns="J,K", keep="nth", occurrence="3")
    assert "keepLast = False" in nth
    assert "keepNth = True" in nth
    assert "nthKeep = 3" in nth
    assert "kept.Exists(keyText)" in nth
    assert "If CLng(dict(keyText)) <> i Then" in nth
    assert template.build(keep="first", occurrence="x").count("nthKeep = 1") == 1
    assert "Paste:=xlPasteValuesAndNumberFormats" in first
    assert "Paste:=xlPasteFormats" in first
    assert "dst.Columns(c).ColumnWidth = src.Columns" in first
    assert "dst.Rows(i).RowHeight = src.Rows" in first
    assert "If CLng(dict(keyText)) <> i Then" in first
    assert template.validate({"key_columns": "A,C", "header_rows": "1", "target": "去重"}) == []
    assert template.validate({"key_columns": "A,,C", "header_rows": "1", "target": "去重"})
    assert template.validate({"key_columns": "A1", "header_rows": "1", "target": "去重"})
    assert template.validate({"key_columns": "", "header_rows": "x", "target": "去重"})
    assert template.validate({"key_columns": "", "header_rows": "1", "sheet": "数据", "target": "数据"})
    assert template.validate(
        {"key_columns": "J,K", "header_rows": "1", "target": "去重", "keep": "nth", "occurrence": "2"}
    ) == []
    assert template.validate(
        {"key_columns": "J,K", "header_rows": "1", "target": "去重", "keep": "nth", "occurrence": "0"}
    )
    assert template.validate(
        {"key_columns": "J,K", "header_rows": "1", "target": "去重", "keep": "nth", "occurrence": "x"}
    )
    # The N value is irrelevant unless "nth" is chosen.
    assert template.validate(
        {"key_columns": "J,K", "header_rows": "1", "target": "去重", "keep": "first", "occurrence": "x"}
    ) == []


def test_unmerge_fill_intersects_used_range_and_fills_areas():
    template = get_template("UnmergeAndFill")
    code = template.build(sheet="数据", range="A1:B9")
    assert 'sourceName = "数据"' in code
    assert 'address = "A1:B9"' in code
    assert "Application.Intersect(target, ws.UsedRange)" in code
    assert "target.UnMerge" in code
    assert "ws.Range(CStr(pair(0))).Value = pair(1)" in code
    assert template.validate({"sheet": "数据", "range": "A1:B9"}) == []
    assert template.validate({"sheet": "", "range": "J:J"}) == []
    assert template.validate({"sheet": "", "range": "A1:"})
    assert template.validate({"sheet": "", "range": "not-a-range"})


@pytest.mark.parametrize(
    "align,horizontal,vertical",
    [
        ("left_top", "xlLeft", "xlTop"),
        ("center_top", "xlCenter", "xlTop"),
        ("right_top", "xlRight", "xlTop"),
        ("left_center", "xlLeft", "xlCenter"),
        ("center", "xlCenter", "xlCenter"),
        ("right_center", "xlRight", "xlCenter"),
        ("left_bottom", "xlLeft", "xlBottom"),
        ("center_bottom", "xlCenter", "xlBottom"),
        ("right_bottom", "xlRight", "xlBottom"),
    ],
)
def test_merge_down_supports_nine_alignments(align, horizontal, vertical):
    code = get_template("MergeDown").build(sheet="部门", range="A2:B20", align=align)
    assert f"block.HorizontalAlignment = {horizontal}" in code
    assert f"block.VerticalAlignment = {vertical}" in code


def test_merge_down_merges_runs_and_skips_blanks():
    template = get_template("MergeDown")
    code = template.build(sheet="部门", range="a2:b20")
    assert "Public Sub Clara_MergeDown()" in code
    assert 'sourceName = "部门"' in code
    assert 'address = "A2:B20"' in code
    assert "Application.Intersect(target, ws.UsedRange)" in code
    assert "block.Merge" in code
    # Every column is walked anchor by anchor: an anchor may absorb identical
    # values, the blanks right below it, or both, depending on the mode.
    assert "For columnIndex = 1 To colCount" in code
    assert 'If mergeType = "same" Or mergeType = "both" Then' in code
    assert 'If mergeType = "blank" Or mergeType = "both" Then' in code
    assert "i = runEnd + 1" in code
    assert "ClaraMergeKey" in code
    assert "If target.MergeCells Then GoTo Done" in code
    assert template.validate({"sheet": "", "range": "", "align": "center"}) == []
    assert template.validate({"align": "left_bottom"}) == []
    assert template.validate({"align": "diagonal"})
    assert template.validate({"range": "A1:"})


def test_merge_down_offers_three_merge_modes():
    template = get_template("MergeDown")
    assert [c[0] for c in template.args()[2].choices] == ["same", "blank", "both"]
    assert template.args()[2].default == "same"
    same = template.build(merge_type="same")
    blank = template.build(merge_type="blank")
    both = template.build(merge_type="both")
    assert 'mergeType = "same"' in same
    assert 'mergeType = "blank"' in blank
    assert 'mergeType = "both"' in both
    assert "自动向下合并 空白：" in blank or "自动向下合并 空白" in blank
    assert "相同值与空白" in both
    assert template.validate({"merge_type": "blank"}) == []
    assert template.validate({"merge_type": "both"}) == []
    assert template.validate({"merge_type": "all"})


def test_merge_down_blank_mode_absorbs_blanks_below_a_filled_cell():
    """Blank mode grows a filled cell downwards over the blanks right below it,
    rather than hunting for runs of blanks on their own."""
    code = get_template("MergeDown").build(merge_type="blank")
    assert "Do While i <= rowCount" in code
    assert "If Len(currentKey) = 0 Then" in code
    assert "If Len(nextKey) > 0 Then Exit Do" in code
    # The run always starts at the filled cell, so leading blanks stay alone.
    assert "runEnd = i" in code
    assert "If runEnd > i Then" in code


def test_serial_numbers_writes_into_the_picked_column():
    template = get_template("SerialNumbers")
    code = template.build(sheet="排班", range="a8:a13", number_style="arabic", start_number="2")
    assert "Public Sub Clara_SerialNumbers()" in code
    assert 'sourceName = "排班"' in code
    assert 'address = "A8:A13"' in code
    assert 'style = "arabic"' in code
    assert "counter = 2" in code
    # The numbers land in the picked column; column A must work, not error out.
    assert "numberColumn = target.Column" in code
    assert "dataColumn = numberColumn + 1" in code
    assert "ws.Cells(currentRow, numberColumn)" in code
    assert "numberColumn = target.Column - 1" not in code
    # A merged cell in the column on the right dictates how tall the number block is.
    assert "Set anchorCell = ws.Cells(currentRow, dataColumn)" in code
    assert "anchorCell.MergeArea.Row + anchorCell.MergeArea.Rows.Count - 1" in code
    assert "If block.MergeCells Then block.UnMerge" in code
    assert "block.Merge" in code
    # A wrong pick is refused instead of overwriting real data.
    assert "If Not hasRight Then" in code
    assert "If wrongColumn Then" in code
    assert template.validate({"range": "A8:A13", "start_number": "2"}) == []
    assert template.validate({"range": "A:A", "number_style": "lower"}) == []
    assert template.validate({"range": ""})
    assert template.validate({"range": "A2:B9"})
    assert template.validate({"range": "2:9"})
    assert template.validate({"range": "A2:A9", "start_number": "0"})
    assert template.validate({"range": "A2:A9", "number_style": "roman"})


def test_serial_numbers_offers_four_styles_as_radio_dots():
    template = get_template("SerialNumbers")
    style_arg = template.args()[2]
    assert style_arg.key == "number_style"
    assert style_arg.radios is True
    assert [choice[0] for choice in style_arg.choices] == ["arabic", "chinese", "upper", "lower"]
    assert style_arg.default == "arabic"


def test_serial_numbers_translates_styles_in_the_helpers():
    code = get_template("SerialNumbers").build(number_style="chinese", start_number="9")
    assert "Private Function ClaraSerialText(" in code
    assert "Private Function ClaraLetterNumber(" in code
    assert "Private Function ClaraChineseNumber(" in code
    assert 'Case "chinese"' in code
    # 12 becomes 十二: the leading 一 is dropped for 10-19 only.
    assert 'If Left$(text, 2) = "一十" Then text = Mid$(text, 2)' in code
    assert "Chr$(65 + ((rest - 1) Mod 26))" in code
    assert "counter = 9" in code


def test_amount_words_writes_below_or_replaces_the_cell():
    template = get_template("AmountWords")
    below = template.build(sheet="发票", range="d2:d9", output="below")
    replace = template.build(sheet="发票", range="D2:D9", output="replace")
    assert "Public Sub Clara_AmountWords()" in below
    assert 'sourceName = "发票"' in below
    assert 'address = "D2:D9"' in below
    assert 'mode = "below"' in below
    assert 'mode = "replace"' in replace
    # Values are read up front: writing below the cell would otherwise feed the
    # generated text back into the loop.
    assert "data = target.Value" in below
    # One picked cell yields a scalar, so it is wrapped before the loop reads it.
    assert "If Not IsArray(data) Then" in below
    assert "ReDim data(1 To 1, 1 To 1)" in below
    assert "data(1, 1) = target.Value" in below
    assert "data(rowIndex, colIndex)" in below
    assert "Set block = ws.Cells(cell.Row + 1, cell.Column)" in below
    assert "block.NumberFormat = \"@\"" in below


def test_amount_words_builds_financial_numerals():
    code = get_template("AmountWords").build(range="D2:D2")
    assert "Private Function ClaraAmountWords(" in code
    assert "Private Function ClaraGroupWords(" in code
    assert "Private Function ClaraYuanWords(" in code
    assert 'Array("零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖")' in code
    assert 'Array("", "拾", "佰", "仟")' in code
    # Whole yuan, missing fen, missing jiao and plain jiao+fen each get their
    # own wording, exactly like bookkeeping expects.
    assert 'text = text & "整"' in code
    assert 'text = text & ClaraDigitWords(jiao) & "角"' in code
    assert 'text = text & "零" & ClaraDigitWords(fen) & "分"' in code
    assert "ClaraAmountWords = \"负\" & text" in code
    assert 'ClaraAmountWords = "零元整"' in code
    assert 'text = ClaraGroupWords(CLng(yi)) & "亿"' in code
    assert 'text = text & ClaraGroupWords(wan) & "万"' in code


def test_amount_words_argument_choices():
    template = get_template("AmountWords")
    output_arg = template.args()[2]
    assert output_arg.key == "output"
    assert output_arg.radios is True
    assert [choice[0] for choice in output_arg.choices] == ["below", "replace"]
    assert output_arg.default == "below"
    assert template.validate({"range": "D2:D20", "output": "below"}) == []
    assert template.validate({"range": "D:D", "output": "replace"}) == []
    assert template.validate({"range": ""})
    assert template.validate({"range": "D2:", "output": "below"})
    assert template.validate({"range": "D2:D9", "output": "sideways"})


def test_fuzz_data_covers_range_sheet_and_workbook():
    template = get_template("FuzzData")
    for scope in ("selection", "sheet", "workbook"):
        code = template.build(sheet="客户", range="A2:F200", scope=scope, consistency="paired")
        assert "Public Sub Clara_FuzzData()" in code
        assert f'scope = "{scope}"' in code
    workbook = template.build(scope="workbook", consistency="random")
    assert "For Each sheetItem In wb.Worksheets" in workbook
    assert 'mode = "random"' in workbook or 'gMode = "random"' in workbook
    sheet = template.build(sheet="客户", scope="sheet", consistency="random")
    assert "ClaraFuzzSheet ws, ws.UsedRange" in sheet
    selection = template.build(sheet="客户", range="A2:F200", consistency="random")
    assert "Application.Intersect(ws.Range(address), ws.UsedRange)" in selection
    assert 'gMode = "random"' in selection


def test_fuzz_data_keeps_look_alike_shapes():
    code = get_template("FuzzData").build(range="A2:F200", scope="selection")
    # Numbers are scrambled digit by digit, institutions keep their suffix, and
    # identical values can map to one fake through the dictionary cache.
    assert "Private Function ClaraFuzzNumber(" in code
    assert 'Format$(whole, "0")' in code
    assert "Private Function ClaraFuzzSuffix(" in code
    assert '"股份有限公司", "有限责任公司", "有限公司"' in code
    assert "Private Function ClaraInstitution(" in code
    assert "Private Function ClaraIsPersonName(" in code
    assert "ClaraSurname() & ClaraGivenName(Len(text) - 1)" in code
    assert 'CreateObject("Scripting.Dictionary")' in code
    assert "If cell.HasFormula Then" in code
    assert "Private Function ClaraIsMergedTail(" in code


def test_fuzz_data_arguments_and_validation():
    template = get_template("FuzzData")
    scope_arg = template.args()[2]
    assert scope_arg.key == "scope"
    assert scope_arg.radios is True
    assert [choice[0] for choice in scope_arg.choices] == ["selection", "sheet", "workbook"]
    consistency_arg = template.args()[3]
    assert consistency_arg.key == "consistency"
    assert consistency_arg.radios is True
    assert [choice[0] for choice in consistency_arg.choices] == ["random", "paired"]
    assert template.validate({"scope": "selection", "range": "A2:F200"}) == []
    assert template.validate({"scope": "sheet", "range": ""}) == []
    assert template.validate({"scope": "workbook", "consistency": "paired"}) == []
    assert template.validate({"scope": "selection", "range": ""})
    assert template.validate({"scope": "selection", "range": "A2:"})
    assert template.validate({"scope": "planet"})
    assert template.validate({"scope": "sheet", "consistency": "maybe"})


def test_mask_fields_covers_range_sheet_and_workbook():
    template = get_template("MaskFields")
    for scope in ("selection", "sheet", "workbook"):
        code = template.build(sheet="客户", range="B2:F200", scope=scope, rule="auto")
        assert "Public Sub Clara_MaskFields()" in code
        assert f'scope = "{scope}"' in code
    workbook = template.build(scope="workbook", rule="auto")
    assert "For Each sheetItem In wb.Worksheets" in workbook
    sheet = template.build(sheet="客户", scope="sheet", rule="name")
    assert "ClaraMaskSheet ws, ws.UsedRange" in sheet
    assert 'gRule = "name"' in sheet
    selection = template.build(sheet="客户", range="B2:F200", rule="bank")
    assert "Application.Intersect(ws.Range(address), ws.UsedRange)" in selection
    assert 'gRule = "bank"' in selection


def test_mask_fields_arguments_and_validation():
    template = get_template("MaskFields")
    scope_arg = template.args()[2]
    assert scope_arg.key == "scope"
    assert scope_arg.radios is True
    assert [choice[0] for choice in scope_arg.choices] == ["selection", "sheet", "workbook"]
    rule_arg = template.args()[3]
    assert rule_arg.key == "rule"
    assert rule_arg.radios is True
    assert rule_arg.default == "auto"
    assert [choice[0] for choice in rule_arg.choices] == [
        "auto",
        "name",
        "phone",
        "idcard",
        "bank",
        "email",
    ]
    assert template.validate({"scope": "selection", "range": "B2:F200", "rule": "auto"}) == []
    assert template.validate({"scope": "sheet", "range": "", "rule": "email"}) == []
    assert template.validate({"scope": "workbook", "rule": "bank"}) == []
    assert template.validate({"scope": "selection", "range": "", "rule": "auto"})
    assert template.validate({"scope": "selection", "range": "A2:", "rule": "auto"})
    assert template.validate({"scope": "planet", "rule": "auto"})
    assert template.validate({"scope": "sheet", "rule": "everything"})


def test_mask_fields_skips_formulas_and_writes_text():
    code = get_template("MaskFields").build(range="A8:F11", scope="selection", rule="auto")
    # Formula cells are skipped and merged blocks only take the top-left cell.
    assert "If cell.HasFormula Then" in code
    assert "Private Function ClaraIsMergedTail(" in code
    # The mask is written as text, so a phone never becomes 1.38E+10.
    assert 'cell.NumberFormat = "@"' in code
    assert "Private Function ClaraMaskName(" in code
    assert "Private Function ClaraMaskKeepEnds(" in code
    assert "Private Function ClaraMaskEmail(" in code
    assert "ClaraMaskKeepEnds(text, 3, 4)" in code
    assert "ClaraMaskKeepEnds(text, 4, 4)" in code
    assert "ClaraMaskKeepEnds(text, 0, 4)" in code
    assert "Private Function ClaraLooksLikePhone(" in code
    assert "Private Function ClaraLooksLikeId(" in code
    assert "Private Function ClaraLooksLikeBank(" in code
    # A protected worksheet is an error, never a silent skip.
    assert 'Err.Raise vbObjectError + 812, "Clara_MaskFields"' in code
    assert "Worksheet is protected:" in code
    # The error codes 810–819 are MaskFields' own block: no clash with FuzzData (720–729).
    for taken in range(720, 730):
        assert f"vbObjectError + {taken}" not in code


def test_mask_fields_example_is_registered():
    from mkr.examples import example_path, has_example

    assert has_example("MASKFIELDS")
    path = example_path("MASKFIELDS")
    assert path is not None
    assert path.name == "MASKFIELDS.xlsx"


def test_fill_blanks_copies_formulas_and_only_touches_empty_cells():
    template = get_template("FillBlanks")
    down = template.build(sheet="数据", range="B2:B9", method="down", constant="")
    up = template.build(method="up")
    fixed = template.build(method="constant", constant="0")
    assert 'method = "down"' in down
    assert "formulas = target.Formula" in down
    assert "Clara_IsFormula(formulas(r, c))" in down
    assert "fillRange.FillDown" in down
    assert "fillRange.FillUp" in up
    assert ".MergeCells Then" in down
    # The neighbour is copied as a formula (relative refs adjust), not flattened to a value.
    assert "target.Value = data" not in down
    assert "Private Function Clara_FillBlank(" in down
    assert "Private Function Clara_IsFormula(" in down
    assert 'constantValue = "0"' in fixed
    assert "constantCell = CDbl(constantValue)" in fixed
    assert "clipToUsed = False" in down
    assert "clipToUsed = True" in template.build(range="J:J", method="down")
    assert template.validate({"range": "A1:B9", "method": "down", "constant": ""}) == []
    assert template.validate({"range": "J:J", "method": "constant", "constant": "0"}) == []
    assert template.validate({"range": "", "method": "constant", "constant": ""})
    assert template.validate({"range": "A1:", "method": "down"})
    assert template.validate({"range": "", "method": "sideways"})


def test_clean_text_only_touches_strings_and_handles_unicode_spaces():
    template = get_template("CleanText")
    code = template.build(sheet="数据", range="A2:D500")
    assert "trimSpaces = True" in code
    assert "removeBreaks = True" in code
    assert "removeInvisible = True" in code
    assert "removeZeroWidth = False" in code
    assert "removeAllSpaces = False" in code
    assert "removeSoftHyphen = False" in code
    assert "stripApostrophe = False" in code
    assert "VarType(data(r, c)) = vbString" in code
    assert "formulas = target.Formula" in code
    assert "ChrW$(160)" in code
    assert "ChrW$(12288)" in code
    no_trim = template.build(clean="breaks,control")
    assert "trimSpaces = False" in no_trim
    assert "removeBreaks = True" in no_trim
    no_space = template.build(clean="nospace")
    assert "removeAllSpaces = True" in no_space
    assert 'text = Replace(text, " ", "")' in no_space
    hidden = template.build(clean="trim,hidden,soft,apostrophe")
    assert "removeZeroWidth = True" in hidden
    assert "removeSoftHyphen = True" in hidden
    assert "stripApostrophe = True" in hidden
    assert "ChrW$(8203)" in hidden
    assert "ChrW$(65279)" in hidden
    assert "ChrW$(173)" in hidden
    assert 'Clara_IsQuoted' in hidden
    assert "Clara_WriteQuotedText" in hidden
    assert "Clara_ResetQuotePrefix" in hidden
    assert 'cell.NumberFormat = "@"' in hidden
    assert "CDbl(" not in hidden
    assert template.validate({"sheet": "数据", "range": "A2:D500"}) == []
    assert template.validate({"sheet": "", "range": "J:J"}) == []
    assert template.validate({"sheet": "", "range": "A2:"})


def test_reconcile_opens_two_files_and_validates_pairing(tmp_path):
    template = get_template("ReconcileSheets")
    file_a = tmp_path / "A表.xlsx"
    file_b = tmp_path / "B表.xlsx"
    file_a.write_bytes(b"x")
    file_b.write_bytes(b"x")
    base = {
        "file_a": str(file_a),
        "file_b": str(file_b),
        "sheet_a": "A表",
        "sheet_b": "",
        "key_a": "A",
        "key_b": "B",
        "value_a": "C",
        "value_b": "C",
        "header_rows_a": "1",
        "header_rows_b": "2",
        "output_mode": "all",
        "target": "对账",
    }
    code = template.build(**base)
    assert template.needs_workbook is False
    assert "headerRowsA = 1" in code and "headerRowsB = 2" in code
    assert "For i = headerRowsA + 1 To lastA" in code
    assert "For j = headerRowsB + 1 To lastB" in code
    assert "If lastA <= headerRowsA Or lastB <= headerRowsB Then" in code
    assert f'pathA = Replace("{file_a}", "/", Chr$(92))' in code
    assert "Workbooks.Open(FileName:=pathA, ReadOnly:=True, UpdateLinks:=0)" in code
    assert "Clara_ReconSheet(srcB, nameB)" in code
    # A blank worksheet name means "the sheet the file shows", not the first one.
    assert "Set found = book.ActiveSheet" in code
    assert "Set found = book.Worksheets(1)" in code
    assert 'nameA = "A表"' in code and 'nameB = ""' in code
    assert 'keyB = "B"' in code
    assert 'valueA = "C"' in code
    assert "dictB.Exists(keyText)" in code
    assert "仅A表有" in code and "仅B表有" in code and "值不同" in code
    assert "showAll = True" in code
    assert "outWb.SaveAs FileName:=outPath, FileFormat:=51" in code
    assert "StrComp(outWb.FullName, outPath, vbTextCompare) <> 0" in code
    # Output cells keep the source look: font, fill, alignment, number format, borders.
    assert "Private Sub Clara_ReconStyle" in code
    assert "dst.NumberFormat = src.NumberFormat" in code
    # Style is applied before the value, so a text key like "00123" stays text.
    assert "Call Clara_ReconStyle(src, dst)\n    dst.Value = cellValue" in code
    assert "Call Clara_ReconPut(wsA.Cells(i, colKeyA), dst.Cells(outRow, 2), dataA(i, colKeyA))" in code
    assert "Call Clara_ReconPut(wsB.Cells(j, colValB), dst.Cells(outRow, 4), dataB(j, colValB))" in code

    # Paths dropped from Explorer carry forward slashes; the macro must still
    # work out A's folder and write the file there.
    slashed = template.build(**dict(base, file_a=str(file_a).replace("\\", "/")))
    assert f'pathA = Replace("{file_a}", "/", Chr$(92))' in slashed

    presence = dict(base, value_a="", value_b="", output_mode="diff")
    presence_code = template.build(**presence)
    assert "colValA = 0" in presence_code
    assert "showAll = False" in presence_code

    assert template.validate(base) == []
    assert template.validate(dict(base, file_a=""))  # both files are required
    assert template.validate(dict(base, file_a=str(tmp_path / "缺失.xlsx")))  # must exist
    txt = tmp_path / "说明.txt"
    txt.write_text("x", encoding="utf-8")
    assert template.validate(dict(base, file_a=str(txt)))  # must be a workbook
    assert template.validate(dict(base, file_b=str(file_a)))  # A and B must differ
    assert template.validate(dict(base, value_b=""))  # value columns pair up
    assert template.validate(dict(base, key_a="1"))  # key must be a column letter
    assert template.validate(dict(base, sheet_a="坏/名字"))  # invalid worksheet name
    assert template.validate(dict(base, header_rows_a="11"))  # 0–10 only, per sheet
    assert template.validate(dict(base, header_rows_b="x"))


def test_subtotal_builds_group_and_value_logic():
    template = get_template("SubtotalByGroup")
    code = template.build(
        sheet="数据", group_columns="A,B", value_column="C",
        function="avg", header_rows="1", target="汇总",
    )
    assert 'groupText = "A,B"' in code
    assert 'funcName = "avg"' in code
    assert 'targetName = "汇总"' in code
    assert "Clara_SubNumber" in code
    assert "Clara_SubLabel" in code
    assert "firstRow.Keys" in code
    # The result keeps the source look: per-cell style and column widths.
    assert "Clara_SubStyle" in code
    assert "src.Cells(srcTop + i - 1" in code
    assert ".ColumnWidth =" in code
    # No .xlsm needed: the macro opens the source file and saves a new .xlsx.
    assert template.needs_workbook is False
    assert "ThisWorkbook" not in code
    assert "Workbooks.Open" in code
    assert "Clara_SubFindOpen" in code
    assert "SaveAs FileName:=outDir" in code and "FileFormat:=51" in code
    base = {"sheet": "数据", "group_columns": "A,B", "value_column": "C",
            "function": "sum", "header_rows": "1", "target": "汇总"}
    assert template.validate(base) == []
    assert template.validate(dict(base, group_columns=""))
    assert template.validate(dict(base, group_columns="A,"))
    assert template.validate(dict(base, value_column="1", function="median"))
    assert template.validate(dict(base, target="a/b"))  # result is a file name
    assert template.validate(dict(base, source="C:/nope/missing.xlsx"))


def test_batch_convert_builds_pattern_and_file_format(tmp_path):
    template = get_template("BatchConvertFormat")
    code = template.build(
        folder=str(tmp_path), source_type="xlsm", target_format="csv", output_folder=""
    )
    assert 'sourceType = "xlsm"' in code
    assert 'pattern = "*." & sourceType' in code
    assert "FileFormat:=fileFormat" in code
    assert "fileFormat = 6" in code
    assert "MkDir outDir" in code
    assert "Set names = New Collection" in code
    assert "names.Add fileName" in code
    # Folder-level conversion creates its own files, so no workbook is needed.
    assert template.needs_workbook is False
    # There is nothing to preview afterwards: do not leave Excel open.
    assert template.preview_after_run is False
    assert "ThisWorkbook" not in code
    # .xlsm is available as a target: format 52 keeps macros enabled.
    xlsm = template.build(
        folder=str(tmp_path), source_type="all", target_format="xlsm", output_folder=""
    )
    assert 'targetFormat = "xlsm"' in xlsm
    assert "fileFormat = 52" in xlsm
    assert template.validate(
        {"folder": str(tmp_path), "source_type": "all", "target_format": "xlsm", "output_folder": ""}
    ) == []
    assert template.validate(
        {"folder": str(tmp_path), "source_type": "all", "target_format": "xlsx", "output_folder": ""}
    ) == []
    assert template.validate(
        {"folder": "", "source_type": "all", "target_format": "xlsx", "output_folder": ""}
    )
    assert template.validate(
        {"folder": str(tmp_path), "source_type": "pdf", "target_format": "xlsx", "output_folder": ""}
    )
    assert template.validate(
        {"folder": str(tmp_path), "source_type": "all", "target_format": "pdf", "output_folder": ""}
    )


def test_folder_pipeline_combines_steps_and_saves_copies(tmp_path):
    template = get_template("FolderPipeline")
    code = template.build(
        folder=str(tmp_path),
        output_folder="",
        report_sheet="处理报告",
        delete_blank_rows="yes",
        clean_text="yes",
        remove_blank_sheets="no",
        recalc="yes",
    )
    assert 'reportName = "处理报告"' in code
    assert "doRows = True" in code
    assert "doText = True" in code
    assert "doSheets = False" in code
    assert "doCalc = True" in code
    assert "Clara_PipelineBlankRows" in code
    assert "Clara_PipelineCleanText" in code
    assert "Clara_PipelineBlankSheets" in code
    assert "AutomationSecurity" in code
    assert "Set names = New Collection" in code
    # The report is a separate workbook saved into the output folder, so the
    # template runs without any workbook open.
    assert template.needs_workbook is False
    assert "ThisWorkbook.Worksheets(reportName)" not in code
    assert "reportWb.SaveAs" in code
    assert "Clara_PipelineReportPath" in code
    assert template.validate(
        {
            "folder": str(tmp_path),
            "output_folder": "",
            "report_sheet": "处理报告",
            "delete_blank_rows": "yes",
            "clean_text": "yes",
            "remove_blank_sheets": "yes",
            "recalc": "yes",
        }
    ) == []
    assert template.validate({"folder": "", "report_sheet": "处理报告"})
    assert template.validate(
        {
            "folder": str(tmp_path),
            "report_sheet": "处理报告",
            "delete_blank_rows": "no",
            "clean_text": "no",
            "remove_blank_sheets": "no",
            "recalc": "no",
        }
    )
    assert template.validate({"folder": str(tmp_path), "report_sheet": "报告[1]"})


def test_sheet_manager_sorts_and_keeps_a_visible_sheet(tmp_path):
    template = get_template("SheetManager")
    source = tmp_path / "整理.xlsx"
    source.write_bytes(b"stub")
    src = str(source)
    asc = template.build(source=src, action="sort_asc", prefix="")
    desc = template.build(source=src, action="sort_desc", prefix="")
    hide = template.build(source=src, action="hide_prefix", prefix="临时")
    delete = template.build(source=src, action="delete_prefix", prefix="临时")
    show = template.build(source=src, action="show_all", prefix="")
    assert 'actionName = "sort_asc"' in asc
    assert "Clara_SheetOutOfOrder" in asc
    assert "secondWs.Move Before:=firstWs" in asc
    assert 'actionName = "sort_desc"' in desc
    assert 'prefixText = "临时"' in hide
    assert "visibleCount > 1" in hide
    assert "ws.Visible = xlSheetHidden" in hide
    assert "ws.Delete" in delete
    assert "ws.Visible = xlSheetVisible" in show
    # Works on the file chosen in the form instead of the open workbook.
    assert template.needs_workbook is False
    assert template.preview_after_run is False
    assert "ThisWorkbook" not in asc
    assert "Workbooks.Open" in asc
    assert "Clara_SheetFindOpen" in asc
    assert "srcWb.Save" in asc
    assert f'sourcePath = "{src}"' in asc
    assert template.validate({"source": src, "action": "sort_asc", "prefix": ""}) == []
    assert template.validate({"source": src, "action": "hide_prefix", "prefix": "临时"}) == []
    assert template.validate({"source": "", "action": "sort_asc", "prefix": ""})
    assert template.validate(
        {"source": str(tmp_path / "missing.xlsx"), "action": "sort_asc", "prefix": ""}
    )
    assert template.validate({"source": src, "action": "hide_prefix", "prefix": ""})
    assert template.validate({"source": src, "action": "delete_prefix", "prefix": ""})
    assert template.validate({"source": src, "action": "explode", "prefix": ""})


def test_fix_text_numbers_skips_leading_zero_codes():
    template = get_template("FixTextNumbers")
    code = template.build(sheet="数据", range="A2:D500")
    assert 'sourceName = "数据"' in code
    assert 'address = "A2:D500"' in code
    assert "SpecialCells(xlCellTypeConstants, xlTextValues)" in code
    assert "Application.Intersect(texts, target)" in code
    assert "Clara_LooksLikeNumber" in code
    assert "Clara_LooksLikeDate" in code
    assert "CDbl(txt)" in code
    assert "CDate(txt)" in code
    assert 'If Left$(text, 1) = "0" Then' in code
    assert "ws.Visible = xlSheetVisible" in code
    all_sheets = template.build(sheet="", range="")
    assert 'sourceName = ""' in all_sheets
    assert template.validate({"sheet": "数据", "range": "A2:D500"}) == []
    assert template.validate({"sheet": "", "range": ""}) == []
    assert template.validate({"sheet": "数据", "range": "A2:"})
    assert template.validate({"sheet": "数据[1]", "range": ""})


def test_fix_text_numbers_can_run_in_reverse_and_write_text():
    template = get_template("FixTextNumbers")
    reverse = template.build(sheet="数据", range="B2:B100", mode="to_text")
    assert 'modeName = "to_text"' in reverse
    assert 'c.NumberFormat = "@"' in reverse
    assert "Clara_TextSheet ws, address, textFixes" in reverse
    assert "If c.HasFormula Then" in reverse
    assert "Clara_TextOf" in reverse
    assert "vbDate" in reverse and 'Format$(value, "yyyy-mm-dd")' in reverse
    assert "turned into text" in reverse
    assert "把「数据」里的数字与日期都变成文本" in reverse

    forward = template.build(sheet="", range="")
    assert 'modeName = "to_value"' in forward
    assert "Clara_FixSheetText ws, address, numberFixes, dateFixes" in forward

    assert template.validate({"sheet": "", "range": "", "mode": "to_text"}) == []
    assert template.validate({"sheet": "", "range": "", "mode": "to_value"}) == []
    assert template.validate({"sheet": "", "range": "", "mode": "sideways"})


def test_conditional_rows_scans_bottom_up_and_supports_insert():
    template = get_template("ConditionalRows")
    delete = template.build(
        sheet="数据", column="C", operator="eq", value="作废",
        header_rows="1", action="delete", count="1",
    )
    insert = template.build(
        sheet="", column="A", operator="gt", value="100",
        header_rows="2", action="insert_before", count="3",
    )
    assert 'colLetter = "C"' in delete
    assert 'opName = "eq"' in delete
    assert 'cmpText = "作废"' in delete
    assert "doDelete = True" in delete
    assert "For r = lastRow To firstRow Step -1" in delete
    assert "ws.Rows(r).Delete" in delete
    assert 'opName = "gt"' in insert
    assert "headerRows = 2" in insert
    assert "doDelete = False" in insert
    assert "insertCount = 3" in insert
    assert "Resize(insertCount).Insert Shift:=xlDown" in insert
    assert "Clara_RowMatches" in insert
    base = {"column": "A", "operator": "eq", "value": "x", "header_rows": "1",
            "action": "delete", "count": "1"}
    assert template.validate(base) == []
    assert template.validate({**base, "operator": "blank", "value": ""}) == []
    assert template.validate({**base, "column": "1"})
    assert template.validate({**base, "value": ""})
    assert template.validate({**base, "header_rows": "x"})
    assert template.validate({**base, "action": "explode"})
    assert template.validate({**base, "action": "insert_before", "count": "0"})


def test_sheet_index_rebuilds_links_and_skips_itself():
    template = get_template("SheetIndex")
    code = template.build(index_sheet="目录")
    assert 'indexName = "目录"' in code
    assert "indexWs.Cells.Clear" in code
    assert "Hyperlinks.Add" in code
    assert "Clara_IndexSubAddress" in code
    assert "StrComp(ws.Name, indexName, vbTextCompare) <> 0" in code
    assert "''" in code  # apostrophes in sheet names are escaped
    assert template.validate({"index_sheet": "目录"}) == []
    assert template.validate({"index_sheet": ""})
    assert template.validate({"index_sheet": "目录[1]"})


def test_pay_slips_repeats_header_and_copies_values_only():
    template = get_template("PaySlips")
    code = template.build(sheet="工资表", header_rows="2", target="工资条")
    assert 'sourceName = "工资表"' in code
    assert 'targetName = "工资条"' in code
    assert "headerRows = 2" in code
    assert "dst.Cells.Clear" in code
    assert "t = t + 2" in code
    assert "Resize(1, colCount)" in code
    assert "CountA(src.Cells(r, firstCol)" in code
    assert "Paste:=xlPasteValuesAndNumberFormats" in code
    assert "Paste:=xlPasteFormats" in code
    assert "dst.Columns(c).ColumnWidth = src.Columns" in code
    assert "dst.Rows(t).RowHeight = src.Rows(h).RowHeight" in code
    assert "dst.Rows(t).RowHeight = src.Rows(r).RowHeight" in code
    assert template.validate({"sheet": "工资表", "header_rows": "1", "target": "工资条"}) == []
    assert template.validate({"sheet": "工资表", "header_rows": "x", "target": "工资条"})
    assert template.validate({"sheet": "工资表", "header_rows": "0", "target": "工资条"})
    assert template.validate({"sheet": "工资表", "header_rows": "1", "target": "工资表"})
    assert template.validate({"sheet": "", "header_rows": "1", "target": ""})


def test_move_columns_lists_columns_and_keeps_the_chosen_format(tmp_path):
    template = get_template("MoveColumnsToSheet")
    file_a = tmp_path / "A 表.xlsx"
    file_b = tmp_path / "B 表.xlsx"
    file_a.write_bytes(b"stub")
    file_b.write_bytes(b"stub")

    code = template.build(
        file_a=str(file_a),
        sheet_a="数据",
        columns_a="B:D",
        header_rows_a="2",
        file_b=str(file_b),
        sheet_b="新表",
        columns_b="F,G,H",
        header_rows_b="0",
        keep_format="keep_a",
        write_mode="new_file",
    )
    assert "Clara_MoveColumnsToSheet" in code
    assert "srcCols = Array(2, 3, 4)" in code
    assert "dstCols = Array(6, 7, 8)" in code
    assert "headerA = 2" in code
    assert "headerB = 0" in code
    assert "keepA = True" in code
    assert "writeNew = True" in code
    assert "SaveCopyAs" in code
    assert "移动结果" in code
    assert "Clara_MoveStyle" in code
    assert "Workbooks.Open" in code
    assert "ThisWorkbook" not in code
    assert "ReadOnly:=True" in code
    assert "dstWb.Save" in code
    assert "dstWb.Activate" in code
    # The window is only raised after screen updating is back on, otherwise
    # the preview never repaints.
    assert code.index("Application.ScreenUpdating = True") < code.index("dstWb.Activate")
    assert "AppActivate" in code
    assert "Application.Visible = True" in code
    assert template.needs_workbook is False
    assert template.preview_after_run is True
    assert template.supports_config is True
    # A new file is the default write target.
    write_arg = next(arg for arg in template.args() if arg.key == "write_mode")
    assert write_arg.default == "new_file"
    plain = template.build(file_a=str(file_a), columns_a="B", file_b=str(file_b), columns_b="F")
    assert "writeNew = True" in plain

    keep_b = template.build(
        file_a=str(file_a),
        sheet_a="",
        columns_a="B,D",
        header_rows_a="1",
        file_b=str(file_b),
        sheet_b="",
        columns_b="F,H",
        header_rows_b="1",
        keep_format="keep_b",
        write_mode="direct_b",
    )
    assert "keepA = False" in keep_b
    assert "writeNew = False" in keep_b
    assert "srcCols = Array(2, 4)" in keep_b

    good = {
        "file_a": str(file_a),
        "sheet_a": "数据",
        "columns_a": "B:D",
        "header_rows_a": "1",
        "file_b": str(file_b),
        "sheet_b": "新表",
        "columns_b": "F,G,H",
        "header_rows_b": "1",
        "keep_format": "keep_a",
        "write_mode": "direct_b",
    }
    assert template.validate(good) == []
    assert template.validate({**good, "file_a": ""})
    assert template.validate({**good, "file_b": str(tmp_path / "missing.xlsx")})
    assert template.validate({**good, "columns_b": "F,G"})
    assert template.validate({**good, "columns_a": "B;?"})
    assert template.validate({**good, "header_rows_a": "11"})
    assert template.validate({**good, "file_b": str(file_a)})
    assert template.validate({**good, "write_mode": "somewhere"})


def test_split_cell_text_supports_delimiter_width_and_key_value():
    template = get_template("SplitCellText")
    sep = template.build(
        sheet="数据", column="B", header_rows="2", mode="sep", separator="/",
        widths="3,4", output="columns", target="拆分结果",
    )
    assert 'sheetKey = "数据"' in sep
    assert 'colLetter = "B"' in sep
    assert "headerRows = 2" in sep
    assert 'splitMode = "sep"' in sep
    assert 'sepText = "/"' in sep
    assert 'outMode = "columns"' in sep
    assert "Resize(, maxParts).Insert Shift:=xlToRight" in sep
    assert "Clara_SplitTextParts" in sep
    assert "Clara_SplitTextBySep" in sep
    assert "vbTab" in sep

    fixed = template.build(column="C", mode="fixed", widths="3,4,2", output="rows", target="明细")
    assert 'splitMode = "fixed"' in fixed
    assert 'widthsText = "3,4,2"' in fixed
    assert 'outMode = "rows"' in fixed
    assert "Clara_SplitTextByWidth" in fixed
    assert "Clara_SplitTextWidths" in fixed
    assert 'targetName = "明细"' in fixed
    assert "Clara_SplitTextResult" in fixed

    kv = template.build(column="D", mode="kv", separator=";", output="rows", target="属性")
    assert 'splitMode = "kv"' in kv
    assert 'outMode = "keys"' in kv  # key=value always lands in its own sheet
    assert "Clara_SplitTextPairs" in kv
    assert "keyMap.Exists(keyName)" in kv

    assert template.needs_workbook is True
    ok = {"sheet": "数据", "column": "B", "header_rows": "1", "mode": "sep",
          "separator": ";", "widths": "3,4", "output": "columns", "target": "拆分结果"}
    assert template.validate(ok) == []
    assert template.validate({**ok, "column": "1"})
    assert template.validate({**ok, "header_rows": "11"})
    assert template.validate({**ok, "separator": ""})
    assert template.validate({**ok, "mode": "explode"})
    assert template.validate({**ok, "mode": "fixed", "widths": "3,x"})
    assert template.validate({**ok, "output": "keys"})
    assert template.validate({**ok, "mode": "kv", "output": "rows"})
    assert template.validate({**ok, "mode": "kv", "output": "keys"}) == []
    assert template.validate({**ok, "output": "rows", "header_rows": "0"})
    assert template.validate({**ok, "output": "rows", "header_rows": "1", "target": "坏/名字"})
    assert template.validate({**ok, "output": "rows", "header_rows": "1"}) == []


def test_tiered_calc_runs_the_tier_table_either_way():
    template = get_template("TieredCalc")
    progressive = template.build(
        sheet="数据", value_column="B", header_rows="1", tier_range="F2:H6",
        result_column="C", method="progressive", decimals="2",
    )
    assert 'sheetKey = "数据"' in progressive
    assert "valueCol = 2" in progressive
    assert "resultCol = 3" in progressive
    assert 'tierAddress = "F2:H6"' in progressive
    assert 'methodName = "progressive"' in progressive
    assert "decimals = 2" in progressive
    assert "tiers = ws.Range(tierAddress).Value" in progressive
    assert "Application.WorksheetFunction.Round(total, decimals)" in progressive
    assert "Sort the tier table by the lower bound" in progressive
    assert "upper(tierCount) = 1E+300" in progressive

    flat = template.build(
        value_column="C", result_column="D", method="flat", decimals="0", tier_range="'档位'!$A$2:$C$9"
    )
    assert 'methodName = "flat"' in flat
    assert "valueCol = 3" in flat and "resultCol = 4" in flat
    assert "'档位'!$A$2:$C$9" in flat
    assert "matched = False" in flat

    ok = {"sheet": "", "value_column": "B", "header_rows": "1", "tier_range": "F2:H6",
          "result_column": "C", "method": "progressive", "decimals": "2"}
    assert template.validate(ok) == []
    assert template.validate({**ok, "value_column": "1"})
    assert template.validate({**ok, "result_column": "B"})
    assert template.validate({**ok, "header_rows": "x"})
    assert template.validate({**ok, "tier_range": "F2"})
    assert template.validate({**ok, "tier_range": "F2:J9"}) == []
    assert template.validate({**ok, "method": "magic"})
    assert template.validate({**ok, "decimals": "9"})
    assert template.validate({**ok, "sheet": "坏/名字"})


def test_distance_matrix_builds_distance_and_freight_modes():
    template = get_template("DistanceMatrix")
    distance = template.build(
        sheet="点位", point_range="A2:C6", output="distance", unit="km",
        base_fee="0", unit_fee="0", decimals="1", target="距离矩阵",
    )
    assert 'sheetKey = "点位"' in distance
    assert 'pointAddress = "A2:C6"' in distance
    assert 'outMode = "distance"' in distance
    assert 'unitName = "km"' in distance
    assert "decimals = 1" in distance
    assert 'targetName = "距离矩阵"' in distance
    assert "Clara_DistanceKm(latArr(i), lonArr(i), latArr(j), lonArr(j))" in distance
    # both halves of the matrix are filled so the table is symmetric
    assert "outWs.Cells(j + 1, i + 1).Value = value" in distance
    assert "0.621371" in distance

    fee = template.build(
        point_range="'点位'!$A$2:$C$9", output="fee", unit="mile",
        base_fee="12", unit_fee="2.5", decimals="2", target="运费矩阵",
    )
    assert "baseFee = 12.0" in fee
    assert "unitFee = 2.5" in fee
    assert 'outMode = "fee"' in fee
    assert 'unitName = "mile"' in fee
    assert "value = baseFee + unitFee * dist" in fee
    # the diagonal of the freight matrix is the base fee, not zero
    assert "Application.WorksheetFunction.Round(baseFee, decimals)" in fee
    assert "'点位'!$A$2:$C$9" in fee

    ok = {"sheet": "", "point_range": "A2:C6", "output": "distance", "unit": "km",
          "base_fee": "0", "unit_fee": "0", "decimals": "1", "target": "距离矩阵"}
    assert template.validate(ok) == []
    assert template.validate({**ok, "point_range": "A2"})
    assert template.validate({**ok, "output": "teleport"})
    assert template.validate({**ok, "unit": "furlong"})
    assert template.validate({**ok, "base_fee": "-1"})
    assert template.validate({**ok, "unit_fee": "abc"})
    assert template.validate({**ok, "decimals": "4"})
    assert template.validate({**ok, "target": "坏/名字"})
    assert template.validate({**ok, "sheet": "坏/名字"})


def test_search_rows_skips_sheets_and_copies_the_real_header():
    template = get_template("SEARCHROWS")
    code = template.build(
        keyword="2023001",
        match="contains",
        column="A",
        skip="结果预览, 怎么用",
        header_rows="7",
        copy_rows="1",
        target="查找结果",
    )
    assert 'skipNames = ",结果预览,怎么用,"' in code
    assert "For hr = firstRow - copyRows To firstRow - 1" in code
    assert 'targetName = "查找结果"' in code
    # Every copied cell keeps the source's display format, not just its value.
    assert ".NumberFormat = srcCell.NumberFormat" in code
    assert ".HorizontalAlignment = srcCell.HorizontalAlignment" in code
    assert ".WrapText = srcCell.WrapText" in code
    assert ".Font.Name = srcCell.Font.Name" in code
    assert ".Value = srcVal" in code
    # The scan reads each sheet in one go instead of cell by cell (the big speed-up).
    assert "Set srcAll = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))" in code
    assert "grid = srcAll.Value" in code
    assert "Clara_HasKey(grid(r, c), keyText, matchMode)" in code
    assert "If Clara_HasText(grid(r, c)) Then keepCol(c) = True" in code
    assert "ws.Cells(r, c).Value" not in code
    # Long runs must not recalculate the whole workbook halfway through.
    assert "Application.Calculation = xlCalculationManual" in code
    assert "Application.Calculation = oldCalc" in code
    assert "Clara_LastFilledRow" in code
    # Blank cells stay out: a column left blank by every matching row is dropped.
    assert "hitRows(hitCount) = r" in code
    assert "mapCol(c) = keepCount" in code
    assert "Clara_WriteRow outWs, outRow, ws, r, lastCol, keepCol, mapCol" in code
    assert "Clara_WriteRow outWs, outRow, ws, hr, lastCol, keepCol, mapCol" in code
    assert "If Clara_RowFilled(grid, hr, lastCol, keepCol) Then" in code

    errors = template.validate(
        {
            "keyword": "",
            "match": "contains",
            "column": "",
            "skip": "",
            "header_rows": "1",
            "copy_rows": "1",
            "target": "查找结果",
        }
    )
    assert errors


def test_monte_carlo_samples_both_distributions_and_reports_percentiles():
    template = get_template("MonteCarlo")
    triangular = template.build(
        sheet="估算", item_range="A2:D6", trials="20000", distribution="triangular",
        seed="7", decimals="1", target="模拟结果",
    )
    assert 'sheetKey = "估算"' in triangular
    assert 'itemAddress = "A2:D6"' in triangular
    assert "trials = 20000" in triangular
    assert 'distName = "triangular"' in triangular
    assert "seedValue = 7" in triangular
    assert "decimals = 1" in triangular
    assert 'targetName = "模拟结果"' in triangular
    assert "Randomize seedValue" in triangular
    assert "Application.WorksheetFunction.Percentile(" in triangular
    assert "ClaraMC临时" in triangular
    assert "tmpWs.Delete" in triangular
    assert "P10（偏低）" in triangular and "P90（偏高，留余量）" in triangular
    assert "bins(j) / trials" in triangular
    assert "outWs.ChartObjects.Delete" in triangular
    assert "outWs.ChartObjects.Add(" in triangular
    assert "histChart.ChartType = xlColumnClustered" in triangular
    assert "histChart.SeriesCollection(1).XValues = labels" in triangular
    assert "histChart.HasLegend = False" in triangular
    assert "RGB(255, 210, 122)" in triangular
    assert "Clara_MonteBin(p50, minTotal, binWidth, binCount)" in triangular
    assert "Private Function Clara_MonteBin(" in triangular

    uniform = template.build(distribution="uniform", trials="500", seed="0", decimals="0")
    assert 'distName = "uniform"' in uniform
    assert "total = total + lo + (hi - lo) * u" in uniform
    assert "seedValue = 0" in uniform

    ok = {"sheet": "", "item_range": "A2:D6", "trials": "10000", "distribution": "triangular",
          "seed": "0", "decimals": "2", "target": "模拟结果"}
    assert template.validate(ok) == []
    assert template.validate({**ok, "item_range": "A2"})
    assert template.validate({**ok, "trials": "99"})
    assert template.validate({**ok, "trials": "200001"})
    assert template.validate({**ok, "trials": "abc"})
    assert template.validate({**ok, "distribution": "gaussian"})
    assert template.validate({**ok, "seed": "-3"})
    assert template.validate({**ok, "decimals": "5"})
    assert template.validate({**ok, "target": "坏/名字"})
    assert template.validate({**ok, "sheet": "坏/名字"})
