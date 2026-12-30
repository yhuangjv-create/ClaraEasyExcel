"""GUI flow for VBA mode: home cards → setup → preview → insert / run / undo."""

import json
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from mkr.gui import SidecarWindow
from mkr.vba import all_template_names


class FakeBridge:
    def __init__(self) -> None:
        self.insert_calls: list[tuple[str, str]] = []
        self.run_calls: list[tuple[str, str]] = []
        self.standalone_calls: list[tuple[str, str]] = []
        self.quit_calls = 0
        self.undo_calls: list[tuple[str, str]] = []
        self.trust_calls = 0
        self.trust_result = {"ok": True, "data": "dialog_open"}
        self.save_as_calls = 0
        self.save_as_result = {"ok": True, "data": "dialog_open"}
        self.connected = True
        self.selection = {
            "workbook": "Book1.xlsm",
            "path": r"C:\tmp",
            "sheet": "Sheet1",
            "address": "A1",
            "ref": "Sheet1!A1",
        }
        self.cell_values: dict[str, object] = {}
        self.status = {
            "ok": True,
            "data": {
                "workbook": "Book1.xlsm",
                "path": r"C:\tmp",
                "file_format": 52,
                "saved": True,
                "macro_enabled": True,
            },
        }

    def is_connected(self) -> bool:
        return self.connected

    def read_selection(self, mode: str = "cell") -> dict:
        return dict(self.selection) if self.connected else {}

    def read_cell_value(self, address: str):
        return self.cell_values.get(address)

    def refresh_binding(self) -> bool:
        return self.connected

    def workbook_name(self) -> str:
        return "Book1.xlsm" if self.connected else ""

    def workbook_path(self) -> str:
        return r"C:\tmp" if self.connected else ""

    def workbook_full_name(self) -> str:
        return r"C:\tmp\Book1.xlsm" if self.connected else ""

    def vba_status(self) -> dict:
        return self.status

    def insert_vba_module(self, module_name: str, code: str) -> dict:
        self.insert_calls.append((module_name, code))
        return {"ok": True, "data": {"module": module_name, "action": "created", "backup": None}}

    def run_vba_module_live(self, module_name: str, code: str) -> dict:
        self.run_calls.append((module_name, code))
        return {
            "ok": True,
            "data": {
                "elapsed": 0.1,
                "module": module_name,
                "backup": r"C:\tmp\undo\Book1.xlsm",
                "original": r"C:\tmp\Book1.xlsm",
            },
        }

    def undo_vba_run(self, backup_path: str, original_path: str) -> dict:
        self.undo_calls.append((backup_path, original_path))
        return {"ok": True, "data": {"workbook": "Book1.xlsm", "reopened": True}}

    def run_vba_module_standalone(self, module_name: str, code: str) -> dict:
        self.standalone_calls.append((module_name, code))
        return {"ok": True, "data": {"elapsed": 0.2, "module": module_name}}

    def quit_standalone_excel(self) -> None:
        self.quit_calls += 1

    def open_vba_trust_center(self) -> dict:
        self.trust_calls += 1
        return self.trust_result

    def prompt_save_as_macro(self) -> dict:
        self.save_as_calls += 1
        return self.save_as_result


@pytest.fixture(scope="module")
def app():
    instance = QApplication.instance()
    return instance or QApplication([])


def _new_window(app):
    win = SidecarWindow(FakeBridge())
    win.resize(340, 460)
    win.show()
    for _ in range(4):
        app.processEvents()
    return win


def test_vba_mode_lists_templates_and_opens_setup(app):
    win = _new_window(app)
    win.home._set_mode(True)
    app.processEvents()

    assert win.home._vba_mode
    names = [
        win.home.list_widget.item(i).data(Qt.ItemDataRole.UserRole)
        for i in range(win.home.list_widget.count())
    ]
    assert names == all_template_names()

    win._open_vba("MergeSheets")
    app.processEvents()
    assert win.stack.currentWidget() is win.vba_setup
    assert "合并" in win.vba_setup.title.text()
    win.close()


def test_setup_form_runs_without_a_generate_button(app):
    # 直接运行 is the only way forward: no 生成代码 button, no code page on top.
    win = _new_window(app)
    win._open_vba("MergeSheets")
    app.processEvents()

    assert not hasattr(win.vba_setup, "btn_generate")
    assert win.stack.currentWidget() is win.vba_setup
    assert win.vba_setup.btn_run_now.text() == "直接运行"
    win.close()


def test_preview_generates_code_and_inserts_module(app, monkeypatch):
    win = _new_window(app)
    win._open_vba("MergeSheets")
    win.vba_setup._fields["target"].setText("汇总")
    win._show_vba_preview()
    app.processEvents()

    assert win.stack.currentWidget() is win.vba_preview
    assert "Public Sub Clara_MergeSheets()" in win.vba_preview.code
    assert win.vba_preview.btn_insert.isEnabled()

    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win._insert_vba()
    app.processEvents()

    module_name, code = win.bridge.insert_calls[0]
    assert module_name == "Clara_MergeSheets"
    assert code == win.vba_preview.code
    assert win.vba_preview._result
    win.close()


def test_batch_convert_closes_excel_after_running(app, monkeypatch, tmp_path):
    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win = _new_window(app)
    win._open_vba("BatchConvertFormat")
    win.vba_setup._fields["folder"].setText(str(tmp_path))
    win._show_vba_preview()
    win._run_vba_direct()
    app.processEvents()

    assert win.bridge.standalone_calls
    assert win.bridge.quit_calls == 1  # nothing to preview → Excel is closed
    win.close()


def test_subtotal_keeps_excel_open_for_the_result(app, monkeypatch, tmp_path):
    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win = _new_window(app)
    win._open_vba("SubtotalByGroup")
    win._show_vba_preview()
    win._run_vba_direct()
    app.processEvents()

    assert win.bridge.standalone_calls
    assert win.bridge.quit_calls == 0  # the saved result is left open
    win.close()


def test_bottom_buttons_reflow_instead_of_squeezing(app):
    win = _new_window(app)
    win._open_vba("DeleteBlankRows")
    win._show_vba_preview()
    for _ in range(4):
        app.processEvents()

    preview = win.vba_preview
    buttons = [
        preview.btn_home,
        preview.btn_copy,
        preview.btn_back,
        preview.btn_run,
        preview.btn_insert,
    ]
    # Labels stay on one line; the buttons themselves move to a new row.
    for button in buttons:
        assert button.text()
        assert button.height() <= 40

    rows = {button.mapTo(preview, button.rect().topLeft()).y() for button in buttons}
    assert len(rows) >= 2

    # The wrapped button row must not cover the code view above it.
    bottom_top = preview._bottom_bar.mapTo(
        preview, preview._bottom_bar.rect().topLeft()
    ).y()
    code_bottom = preview.code_view.mapTo(
        preview, preview.code_view.rect().bottomLeft()
    ).y()
    assert bottom_top >= code_bottom
    win.close()


def test_direct_run_offers_undo(app, monkeypatch):
    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win = _new_window(app)
    win._open_vba("RenameSheets")
    win._show_vba_preview()
    win._run_vba_direct()
    app.processEvents()

    assert win.bridge.run_calls
    assert win.bridge.run_calls[0][0] == "Clara_RenameSheets"
    assert win.vba_preview.btn_undo.isVisible()
    assert win._vba_undo == (r"C:\tmp\undo\Book1.xlsm", r"C:\tmp\Book1.xlsm")

    win.vba_preview.btn_undo.click()
    app.processEvents()

    assert win.bridge.undo_calls == [(r"C:\tmp\undo\Book1.xlsm", r"C:\tmp\Book1.xlsm")]
    assert win._vba_undo is None
    assert not win.vba_preview.btn_undo.isVisible()
    win.close()


def test_mask_fields_run_offers_undo(app, monkeypatch):
    """字段打码 writes straight into the cells, so the pre-run backup must be undoable."""
    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win = _new_window(app)
    win._open_vba("MaskFields")
    win.vba_setup._fields["range"].setText("B2:F200")
    win._show_vba_preview()
    win._run_vba_direct()
    app.processEvents()

    assert win.bridge.run_calls
    assert win.bridge.run_calls[0][0] == "Clara_MaskFields"
    assert "Public Sub Clara_MaskFields()" in win.bridge.run_calls[0][1]
    assert win._vba_undo == (r"C:\tmp\undo\Book1.xlsm", r"C:\tmp\Book1.xlsm")
    assert win.vba_preview.btn_undo.isVisible()

    win.vba_preview.btn_undo.click()
    app.processEvents()

    assert win.bridge.undo_calls == [(r"C:\tmp\undo\Book1.xlsm", r"C:\tmp\Book1.xlsm")]
    assert win._vba_undo is None
    win.close()


def test_folder_merge_runs_without_any_open_workbook(app, monkeypatch):
    """合并文件夹 must run straight from the folder: no open workbook at all."""
    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win = _new_window(app)
    win.bridge.connected = False
    win.bridge.status = {"ok": False, "error": "excel_not_connected"}
    win._open_vba("MergeFolderWorkbooks")
    win.vba_setup._fields["folder"].setText(r"C:\tmp\报表")
    win._show_vba_preview()
    app.processEvents()

    preview = win.vba_preview
    assert preview.btn_run.isEnabled()
    assert "无需打开工作簿" in preview.status_label.text()

    win._run_vba_direct()
    app.processEvents()

    assert win.bridge.standalone_calls
    assert win.bridge.standalone_calls[0][0] == "Clara_MergeFolderWorkbooks"
    assert not win.bridge.run_calls  # never routed into the live workbook
    assert win._vba_undo is None
    assert not preview.btn_undo.isVisible()
    win.close()


def test_split_runs_without_any_open_workbook(app, monkeypatch):
    """按一列拆分 must run straight from a source file: no workbook at all."""
    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win = _new_window(app)
    win.bridge.connected = False
    win.bridge.status = {"ok": False, "error": "excel_not_connected"}
    win._open_vba("SplitToWorkbooks")
    win.vba_setup._fields["source"].setText(r"C:\tmp\销售.xlsx")
    win._show_vba_preview()
    app.processEvents()

    preview = win.vba_preview
    assert preview.btn_run.isEnabled()
    assert "无需打开工作簿" in preview.status_label.text()

    win._run_vba_direct()
    app.processEvents()

    assert win.bridge.standalone_calls
    assert win.bridge.standalone_calls[0][0] == "Clara_SplitToWorkbooks"
    assert not win.bridge.run_calls
    win.close()


def test_sheet_manager_file_box_prefills_and_accepts_drops(app):
    """工作表整理 has a file box: prefilled from Excel, and droppable."""
    win = _new_window(app)
    win.bridge.workbook_full_name = lambda: r"C:\data\待整理.xlsx"
    win._open_vba("SheetManager")
    app.processEvents()

    field = win.vba_setup._fields["source"]
    assert field.acceptDrops()
    assert field.text() == r"C:\data\待整理.xlsx"

    # A dropped path wins over the frontmost workbook from then on.
    field.setText(r"C:\data\拖入的.xlsx")
    field.fileDropped.emit()
    win.bridge.workbook_full_name = lambda: r"C:\data\另一个.xlsx"
    win.vba_setup._refresh_source_file_defaults()
    assert field.text() == r"C:\data\拖入的.xlsx"
    win.close()


def test_source_file_field_prefills_the_frontmost_workbook(app):
    """When Excel is open, the 源 Excel 文件 box auto-fills its frontmost file."""
    win = _new_window(app)
    win.bridge.workbook_full_name = lambda: r"C:\data\销售.xlsx"
    win._open_vba("SplitToWorkbooks")
    app.processEvents()

    field = win.vba_setup._fields["source"]
    assert field.text() == r"C:\data\销售.xlsx"

    # Switching the frontmost workbook updates a box the user has not touched.
    win.bridge.workbook_full_name = lambda: r"C:\data\采购.xlsx"
    win.vba_setup._refresh_source_file_defaults()
    assert field.text() == r"C:\data\采购.xlsx"

    # A hand-typed path is never overwritten by the live workbook.
    field.setText(r"C:\other\手工.xlsx")
    field.textEdited.emit(r"C:\other\手工.xlsx")
    win.bridge.workbook_full_name = lambda: r"C:\data\销售.xlsx"
    win.vba_setup._refresh_source_file_defaults()
    assert field.text() == r"C:\other\手工.xlsx"
    win.close()


def test_source_file_field_stays_blank_without_excel(app):
    win = _new_window(app)
    win.bridge.connected = False
    win._open_vba("ExportPdf")
    app.processEvents()

    assert win.vba_setup._fields["source"].text() == ""
    win.close()


def test_vbom_disabled_disables_insert(app):
    win = _new_window(app)
    win.bridge.status = {"ok": False, "error": "vbom_disabled"}
    win._open_vba("RenameSheets")
    win._show_vba_preview()
    app.processEvents()

    text = win.vba_preview.status_label.text()
    assert not win.vba_preview.btn_insert.isEnabled()
    assert "信任" in text or "Trust access" in text
    win.close()


def test_vbom_off_offers_guided_trust_flow(app):
    win = _new_window(app)
    win.bridge.status = {"ok": False, "error": "vbom_disabled"}
    win._open_vba("RenameSheets")
    win._show_vba_preview()
    app.processEvents()

    assert win.vba_preview.btn_trust.isVisible()
    assert win.vba_preview.btn_recheck.isVisible()
    assert "信任中心" in win.vba_preview.trust_hint.text()

    win.vba_preview.btn_trust.click()
    app.processEvents()
    assert win.bridge.trust_calls == 1
    assert win.vba_preview._result

    # The user ticks the box and presses Recheck: insertion comes back.
    win.bridge.status = {
        "ok": True,
        "data": {
            "workbook": "Book1.xlsm",
            "path": r"C:\tmp",
            "file_format": 52,
            "saved": True,
            "macro_enabled": True,
        },
    }
    win.vba_preview.btn_recheck.click()
    app.processEvents()
    assert win.vba_preview.btn_insert.isEnabled()
    assert not win.vba_preview.btn_trust.isVisible()
    win.close()


def test_vbom_pending_restart_keeps_run_available(app):
    # The value is on; only the running Excel still caches the old one.  Run
    # now restarts Excel itself, so the button must stay usable.
    win = _new_window(app)
    win.bridge.status = {"ok": False, "error": "vbom_pending_restart"}
    win._open_vba("RenameSheets")
    win._show_vba_preview()
    app.processEvents()

    assert not win.vba_preview.btn_insert.isEnabled()
    assert win.vba_preview.btn_run.isEnabled()
    assert not win.vba_preview.btn_trust.isVisible()
    assert "重启" in win.vba_preview.status_label.text()
    win.close()


def test_xlsx_workbook_requires_macro_format(app):
    win = _new_window(app)
    win.bridge.status = {
        "ok": True,
        "data": {
            "workbook": "Book1.xlsx",
            "path": r"C:\tmp",
            "file_format": 51,
            "saved": True,
            "macro_enabled": False,
        },
    }
    win._open_vba("DeleteBlankRows")
    win._show_vba_preview()

    assert not win.vba_preview.btn_insert.isEnabled()
    assert "当前文件" in win.vba_preview.status_label.text()
    # Run now works in the .xlsx itself — no copy is made.
    assert win.vba_preview.btn_run.isEnabled()

    # The guidance offers a one-click hop to Excel's Save As dialog.
    assert win.vba_preview.btn_save_as.isVisible()
    assert win.vba_preview.btn_recheck.isVisible()
    assert not win.vba_preview.btn_trust.isVisible()
    assert ".xlsm" in win.vba_preview.save_as_hint.text()
    win.vba_preview.btn_save_as.click()
    app.processEvents()
    assert win.bridge.save_as_calls == 1
    assert "另存为" in win.vba_preview._result

    # After saving as .xlsm and pressing Recheck, insertion is available.
    win.bridge.status = {
        "ok": True,
        "data": {
            "workbook": "Book1.xlsm",
            "path": r"C:\tmp",
            "file_format": 52,
            "saved": True,
            "macro_enabled": True,
        },
    }
    win.vba_preview.btn_recheck.click()
    app.processEvents()
    assert win.vba_preview.btn_insert.isEnabled()
    assert not win.vba_preview.btn_save_as.isVisible()
    assert not win.vba_preview.btn_recheck.isVisible()
    win.close()


def test_two_option_choice_is_a_radio_row(app):
    import mkr.vba_gui as vba_gui

    win = _new_window(app)
    win._open_vba("ReplaceInRange")
    app.processEvents()
    setup = win.vba_setup
    setup.start("TieredCalc")
    app.processEvents()

    method = setup._fields["method"]
    # Two options are laid out side by side; no dropdown click needed.
    assert not isinstance(method, vba_gui.QComboBox)
    assert [button.text() for _value, button in method._buttons] == [
        "分段累进（每段各按本段费率）",
        "整笔按所在档费率",
    ]
    assert method.value() == "progressive"

    # One option per line, with a large coloured dot instead of a tiny one.
    assert isinstance(method.layout(), vba_gui.QVBoxLayout)
    assert "18px" in method.styleSheet()

    method.set_value("flat")
    assert setup.values()["method"] == "flat"
    win.close()


def test_merge_type_is_three_radios_not_a_dropdown(app):
    import mkr.vba_gui as vba_gui

    win = _new_window(app)
    win._open_vba("MergeDown")
    app.processEvents()
    setup = win.vba_setup
    widget = setup._fields["merge_type"]

    # Every wording sits next to its own dot; nothing hides in a dropdown.
    assert not isinstance(widget, vba_gui.QComboBox)
    assert isinstance(widget, vba_gui._ChoiceRadios)
    assert [button.text() for _value, button in widget._buttons] == [
        "合并相同单元格",
        "合并空白单元格",
        "以上两项都要",
    ]
    assert widget.value() == "same"
    widget.set_value("both")
    assert setup.values()["merge_type"] == "both"
    win.close()


def test_tier_range_box_takes_the_dragged_tier_table(app, monkeypatch):
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("ReplaceInRange")
    app.processEvents()
    setup = win.vba_setup
    setup.start("TieredCalc")
    app.processEvents()
    bridge = win.bridge

    tier_box = setup._fields["tier_range"]
    setup._on_focus_changed(None, tier_box)
    bridge.selection = {**bridge.selection, "address": "G2:I5", "ref": "Sheet1!G2:I5"}
    setup._poll_excel_pick()

    # The address itself, not the value of the first cell in the selection.
    assert tier_box.text() == "G2:I5"

    # 结果列 takes the column of the selection, or of a single clicked cell.
    result_box = setup._fields["result_column"]
    setup._on_focus_changed(None, result_box)
    bridge.selection = {**bridge.selection, "address": "C15:C18", "ref": "Sheet1!C15:C18"}
    setup._poll_excel_pick()
    assert result_box.text() == "C"

    setup._on_focus_changed(None, result_box)
    bridge.selection = {**bridge.selection, "address": "J7", "ref": "Sheet1!J7"}
    setup._poll_excel_pick()
    assert result_box.text() == "J"
    win.close()


def test_vba_setup_fills_focused_box_from_excel_selection(app, monkeypatch):
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("ReplaceInRange")
    app.processEvents()
    setup = win.vba_setup
    bridge = win.bridge

    # Range box → the selected range address.
    range_box = setup._fields["range"]
    setup._on_focus_changed(None, range_box)
    bridge.selection = {**bridge.selection, "address": "B2:D9", "ref": "Sheet1!B2:D9"}
    setup._poll_excel_pick()
    assert range_box.text() == "B2:D9"

    # Find box → the clicked cell's value.
    find_box = setup._fields["find"]
    setup._on_focus_changed(None, find_box)
    bridge.selection = {**bridge.selection, "address": "J5", "ref": "Sheet1!J5"}
    bridge.cell_values["Sheet1!J5"] = "国开行"
    setup._poll_excel_pick()
    assert find_box.text() == "国开行"

    # Column box → the column letter of the clicked cell.
    setup.start("SplitByColumn")
    app.processEvents()
    column_box = setup._fields["column"]
    setup._on_focus_changed(None, column_box)
    bridge.selection = {**bridge.selection, "address": "AB12", "ref": "Sheet1!AB12"}
    setup._poll_excel_pick()
    assert column_box.text() == "AB"

    # Multi-column key box → a whole column or a multi-column range becomes
    # comma-separated letters that the template's validator accepts.
    setup.start("DedupeRows")
    app.processEvents()
    keys_box = setup._fields["key_columns"]
    setup._on_focus_changed(None, keys_box)
    bridge.selection = {**bridge.selection, "address": "J:J", "ref": "Sheet1!J:J"}
    setup._poll_excel_pick()
    assert keys_box.text() == "J"

    setup._on_focus_changed(None, keys_box)
    bridge.selection = {**bridge.selection, "address": "B:D", "ref": "Sheet1!B:D"}
    setup._poll_excel_pick()
    assert keys_box.text() == "B,C,D"

    setup._on_focus_changed(None, keys_box)
    bridge.selection = {**bridge.selection, "address": "J5:K40", "ref": "Sheet1!J5:K40"}
    setup._poll_excel_pick()
    assert keys_box.text() == "J,K"
    win.close()


def test_range_box_auto_detects_excel_selection_without_focus(app, monkeypatch):
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("FillBlanks")
    app.processEvents()
    setup = win.vba_setup
    bridge = win.bridge
    range_box = setup._fields["range"]

    # Selecting a region in Excel fills the box even though it was never clicked.
    bridge.selection = {**bridge.selection, "address": "B2:D9", "ref": "Sheet1!B2:D9"}
    setup._poll_excel_pick()
    assert range_box.text() == "B2:D9"

    # Picking another region refreshes the auto-filled box.
    bridge.selection = {**bridge.selection, "address": "A1:C6", "ref": "Sheet1!A1:C6"}
    setup._poll_excel_pick()
    assert range_box.text() == "A1:C6"

    # Once the user types something, later selections leave it alone.
    range_box.setText("J:J")
    bridge.selection = {**bridge.selection, "address": "E5:F8", "ref": "Sheet1!E5:F8"}
    setup._poll_excel_pick()
    assert range_box.text() == "J:J"

    # Column boxes get the same treatment.
    setup.start("SplitByColumn")
    app.processEvents()
    column_box = setup._fields["column"]
    bridge.selection = {**bridge.selection, "address": "AB12", "ref": "Sheet1!AB12"}
    setup._poll_excel_pick()
    assert column_box.text() == "AB"
    win.close()


def test_area_pick_wins_over_focused_non_area_box(app, monkeypatch):
    """Dragging a region fills 处理区域 even if 工作表名称 still had focus."""
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("CleanText")
    app.processEvents()
    setup = win.vba_setup
    bridge = win.bridge
    sheet_box = setup._fields["sheet"]
    # The sheet box is where focus usually lands when the page opens.
    setup._on_focus_changed(None, sheet_box)
    assert setup._pick_key == "sheet"

    bridge.selection = {**bridge.selection, "address": "B3:E120", "ref": "Sheet1!B3:E120"}
    setup._poll_excel_pick()
    assert setup._fields["range"].text() == "B3:E120"
    assert sheet_box.text() == ""

    # A single-cell click still fills the focused value box.
    bridge.selection = {**bridge.selection, "address": "C7", "ref": "Sheet1!C7"}
    setup._poll_excel_pick()
    assert sheet_box.text() == "Sheet1"
    win.close()


def test_ranged_pick_cycles_area_boxes_in_order(app, monkeypatch):
    """对账：框选按 A 键列 → B 键列 → A 值列 → B 值列 的顺序填入。"""
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("ReconcileSheets")
    app.processEvents()
    setup = win.vba_setup
    bridge = win.bridge

    bridge.selection = {**bridge.selection, "address": "B1:B9", "ref": "SheetA!B1:B9"}
    setup._poll_excel_pick()
    assert setup._fields["key_a"].text() == "B"
    bridge.selection = {**bridge.selection, "address": "D1:D9", "ref": "SheetB!D1:D9"}
    setup._poll_excel_pick()
    assert setup._fields["key_b"].text() == "D"
    win.close()


def test_clean_text_options_are_one_checkable_dropdown(app):
    import mkr.vba_gui as vba_gui

    win = _new_window(app)
    win._open_vba("CleanText")
    app.processEvents()
    setup = win.vba_setup
    box = setup._fields["clean"]
    assert isinstance(box, vba_gui._MultiCheckComboBox)
    assert box.checked_values() == ["trim", "breaks", "control"]
    box.set_checked("trim,hidden,apostrophe")
    assert setup.values()["clean"] == "trim,hidden,apostrophe"
    win.close()


def test_clean_text_checkbox_toggles_anywhere_on_row(app):
    """Clicking the tick box itself (not just its left edge) must toggle."""
    from PySide6.QtCore import QPoint

    win = _new_window(app)
    win._open_vba("CleanText")
    app.processEvents()
    box = win.vba_setup._fields["clean"]
    box.showPopup()
    app.processEvents()
    view = box.view()
    index = view.model().index(4, 0)  # "soft" row, unchecked by default
    rect = view.visualRect(index)
    for x in (3, 16, 22, rect.width() - 6):
        state = view.model().item(4).checkState() == Qt.Checked
        QTest.mouseClick(view.viewport(), Qt.LeftButton, pos=QPoint(x, rect.center().y()))
        app.processEvents()
        after = view.model().item(4).checkState() == Qt.Checked
        assert after != state, f"x={x} did not toggle"
        assert view.isVisible()
    # A fast second click arrives as a double-click event and must toggle too.
    state = view.model().item(4).checkState() == Qt.Checked
    QTest.mouseDClick(view.viewport(), Qt.LeftButton, pos=QPoint(16, rect.center().y()))
    app.processEvents()
    assert (view.model().item(4).checkState() == Qt.Checked) != state
    assert view.isVisible()
    win.close()


def test_dedupe_edits_nth_occurrence_inside_keep_choice(app):
    win = _new_window(app)
    win._open_vba("DedupeRows")
    app.processEvents()
    setup = win.vba_setup
    keep_box = setup._fields["keep"]

    # N lives inside the keep choice; there is no separate occurrence field.
    assert keep_box.isEditable() is True
    assert "occurrence" not in setup._fields
    nth_index = keep_box.findData("nth")
    assert "2" in keep_box.itemText(nth_index)
    assert setup.values()["keep"] == "first"

    keep_box.setCurrentIndex(nth_index)
    assert keep_box.lineEdit().selectedText() == "2"
    assert setup.values()["keep"] == "nth"
    assert setup.values()["occurrence"] == "2"
    QTest.keyClick(keep_box.lineEdit(), Qt.Key_Up)
    assert setup.values()["occurrence"] == "3"
    keep_box.setCurrentText("保留第 3 次出现的结果")
    assert setup.values()["keep"] == "nth"
    assert setup.values()["occurrence"] == "3"

    # Rebuilding in English keeps the edited number.
    setup._rebuild_form("en")
    english_box = setup._fields["keep"]
    assert english_box.currentText() == "Keep occurrence 3"
    english_box.setCurrentText("Keep occurrence 5")
    assert setup.values()["occurrence"] == "5"
    win.close()


def test_source_sheet_box_shows_active_sheet_and_workbook(app, monkeypatch):
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("DedupeRows")
    app.processEvents()
    setup = win.vba_setup
    box = setup._fields["sheet"]

    # Left blank, the box displays the active worksheet of the active workbook.
    assert box.text() == ""
    assert "当前工作表：Sheet1" in box.placeholderText()
    assert "Book1.xlsm" in box.placeholderText()

    # Manual sheet switches in Excel are picked up by the polling timer,
    # even when no field is armed for picking.
    win.bridge.selection = {**win.bridge.selection, "sheet": "Sheet3", "ref": "Sheet3!A1"}
    setup._poll_excel_pick()
    assert "当前工作表：Sheet3" in box.placeholderText()

    # Picking a cell on another sheet fills the box and refreshes the hint.
    setup._on_focus_changed(None, box)
    win.bridge.selection = {
        **win.bridge.selection,
        "sheet": "Sheet2",
        "ref": "Sheet2!A1",
    }
    setup._poll_excel_pick()
    assert box.text() == "Sheet2"
    assert "Sheet2" in box.placeholderText()

    # English wording after a language rebuild.
    box.setText("")
    setup._rebuild_form("en")
    english_box = setup._fields["sheet"]
    assert english_box.text() == ""
    assert "Active sheet: Sheet2" in english_box.placeholderText()

    # Reconcile's A/B boxes belong to the dropped files, so the live workbook
    # never fills them in.
    setup.start("ReconcileSheets")
    app.processEvents()
    sheet_a = setup._fields["sheet_a"]
    setup._on_focus_changed(None, sheet_a)
    win.bridge.selection = {**win.bridge.selection, "sheet": "甲表", "ref": "甲表!A1"}
    setup._poll_excel_pick()
    assert sheet_a.text() == ""
    assert sheet_a.placeholderText() == ""

    # No connection → no misleading hint.
    win.bridge.connected = False
    setup._rebuild_form("zh")
    assert setup._fields["sheet_a"].placeholderText() == ""
    win.close()


def test_reconcile_form_shows_a_and_b_side_by_side(app):
    """A 表 5 项在左列，B 表 5 项在右列，其余字段在下面整行显示。"""
    from PySide6.QtWidgets import QLabel

    win = _new_window(app)
    win._open_vba("ReconcileSheets")
    app.processEvents()
    setup = win.vba_setup
    setup._rebuild_form("zh")

    row = setup.form_layout.itemAt(0).layout()
    assert row is not None and row.count() == 2
    left, right = row.itemAt(0).layout(), row.itemAt(1).layout()

    def labels(layout):
        found = []
        for i in range(layout.count()):
            widget = layout.itemAt(i).widget()
            if isinstance(widget, QLabel):
                found.append(widget.text())
        return found

    assert labels(left) == [
        "A 表文件 *",
        "A 表工作表名",
        "A 表关键字列 *",
        "A 表对比列",
        "A 表表头行数",
    ]
    assert labels(right) == [
        "B 表文件 *",
        "B 表工作表名",
        "B 表关键字列 *",
        "B 表对比列",
        "B 表表头行数",
    ]
    assert {"file_a", "sheet_a", "key_a", "value_a", "header_rows_a"} <= set(setup._fields)
    assert {"file_b", "sheet_b", "key_b", "value_b", "header_rows_b"} <= set(setup._fields)
    # Half-width columns carry the hint as a tooltip instead of another line.
    assert setup._fields["key_a"].toolTip().startswith("填列字母")
    # Fields shared by both tables stay full width under the two columns.
    assert setup.form_layout.itemAt(1).widget().text() == "输出范围"
    win.close()


def test_vba_form_without_columns_stays_single_column(app):
    win = _new_window(app)
    win._open_vba("CleanText")
    app.processEvents()
    assert win.vba_setup.form_layout.itemAt(0).layout() is None
    win.close()


def test_search_rows_column_box_stays_empty_when_a_column_is_selected(app, monkeypatch):
    """「只在哪一列找」默认所有列，选中一列不应该自动填进去。"""
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("SearchRows")
    app.processEvents()
    setup = win.vba_setup

    box = setup._fields["column"]
    setup._on_focus_changed(None, box)
    win.bridge.selection = {
        **win.bridge.selection,
        "address": "A5:A9",
        "ref": "案例数据!A5:A9",
    }
    setup._poll_excel_pick()

    assert box.text() == ""
    win.close()


def test_point_range_box_takes_the_dragged_point_table(app, monkeypatch):
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("DistanceMatrix")
    app.processEvents()
    setup = win.vba_setup

    box = setup._fields["point_range"]
    setup._on_focus_changed(None, box)
    win.bridge.selection = {
        **win.bridge.selection,
        "address": "A2:C11",
        "ref": "Sheet1!A2:C11",
    }
    setup._poll_excel_pick()

    assert box.text() == "A2:C11"
    win.close()


def test_item_range_box_takes_the_dragged_item_table(app, monkeypatch):
    """蒙特卡洛的「事项表区域」也要能直接框选，且不用先点那个框。"""
    import mkr.vba_gui as vba_gui

    monkeypatch.setattr(vba_gui, "_excel_is_foreground", lambda: True)
    win = _new_window(app)
    win._open_vba("MonteCarlo")
    app.processEvents()
    setup = win.vba_setup
    setup.start("MonteCarlo")
    app.processEvents()

    box = setup._fields["item_range"]
    assert box.text()  # a template default, e.g. A2:D6

    # A selection while another box holds focus still lands in 事项表区域.
    setup._on_focus_changed(None, setup._fields["trials"])
    win.bridge.selection = {
        **win.bridge.selection,
        "address": "A7:D10",
        "ref": "案例数据!A7:D10",
    }
    setup._poll_excel_pick()
    assert box.text() == "A7:D10"

    # Once the box itself is focused, a fresh selection replaces the old one.
    setup._on_focus_changed(None, box)
    win.bridge.selection = {
        **win.bridge.selection,
        "address": "B2:E9",
        "ref": "案例数据!B2:E9",
    }
    setup._poll_excel_pick()
    assert box.text() == "B2:E9"
    win.close()


def test_four_column_form_wraps_into_two_rows_of_two(app):
    """「坐标距离/运费矩阵」声明了 4 列，只并排两列，其余落到下一行。"""
    from PySide6.QtWidgets import QHBoxLayout

    win = _new_window(app)
    win._open_vba("DistanceMatrix")
    app.processEvents()
    setup = win.vba_setup
    setup._rebuild_form("zh")

    rows = [
        setup.form_layout.itemAt(i).layout()
        for i in range(setup.form_layout.count())
        if isinstance(setup.form_layout.itemAt(i).layout(), QHBoxLayout)
    ]
    assert [row.count() for row in rows] == [2, 2]
    assert setup._fields["sheet"] is not None
    assert setup._fields["base_fee"] is not None
    win.close()


def test_reconcile_form_shows_a_and_b_side_by_side_english(app):
    win = _new_window(app)
    win._open_vba("ReconcileSheets")
    app.processEvents()
    setup = win.vba_setup
    setup._rebuild_form("en")

    row = setup.form_layout.itemAt(0).layout()
    left, right = row.itemAt(0).layout(), row.itemAt(1).layout()
    from PySide6.QtWidgets import QLabel

    def labels(layout):
        return [
            layout.itemAt(i).widget().text()
            for i in range(layout.count())
            if isinstance(layout.itemAt(i).widget(), QLabel)
        ]

    assert labels(left) == [
        "A file *",
        "A worksheet",
        "A key column *",
        "A value column",
        "A header rows",
    ]
    assert labels(right)[0] == "B file *" and labels(right)[-1] == "B header rows"
    win.close()


def test_search_rows_form_splits_into_two_columns(app):
    """「跨表查找」的表单左右两列：左边找什么，右边怎么抄。"""
    from PySide6.QtWidgets import QHBoxLayout, QLabel

    win = _new_window(app)
    win._open_vba("SearchRows")
    app.processEvents()
    setup = win.vba_setup
    setup._rebuild_form("zh")

    rows = [
        setup.form_layout.itemAt(i).layout()
        for i in range(setup.form_layout.count())
        if isinstance(setup.form_layout.itemAt(i).layout(), QHBoxLayout)
    ]
    assert [row.count() for row in rows] == [2]

    def labels(layout):
        return [
            layout.itemAt(i).widget().text()
            for i in range(layout.count())
            if isinstance(layout.itemAt(i).widget(), QLabel)
        ]

    left, right = rows[0].itemAt(0).layout(), rows[0].itemAt(1).layout()
    assert labels(left) == ["查找内容 *", "匹配方式", "只在哪一列找"]
    assert labels(right) == ["跳过的工作表", "表头行数", "表头抄几行", "结果工作表名"]
    win.close()


def test_setup_form_offers_run_and_undo_like_the_last_step(app):
    """填写界面也放一份「直接运行」「撤销运行」。"""
    win = _new_window(app)
    win._open_vba("SearchRows")
    app.processEvents()
    setup = win.vba_setup

    assert setup.btn_run_now.text() == "直接运行"
    assert setup.btn_undo_now.text() == "撤销运行"
    assert not setup.btn_undo_now.isVisible()

    setup.set_undo_available(True)
    assert setup.btn_undo_now.isVisible()
    setup.set_undo_available(False)
    assert not setup.btn_undo_now.isVisible()

    # 查找内容为空时留在填写界面并给出原因，而不是直接跑。
    setup._fields["keyword"].setText("")
    setup.btn_run_now.click()
    app.processEvents()
    assert win.stack.currentWidget() is setup
    assert setup.error.text()
    win.close()


def test_direct_run_on_the_form_stays_on_the_form(app, monkeypatch):
    """点填写界面的「直接运行」后仍停在填写界面，结果用一行提示带回来。"""
    monkeypatch.setattr(
        "mkr.gui.QMessageBox.question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Yes,
    )
    win = _new_window(app)
    win._open_vba("SearchRows")
    win.vba_setup._fields["keyword"].setText("2023001")
    win.vba_setup.btn_run_now.click()
    app.processEvents()

    assert win.bridge.run_calls
    assert win.stack.currentWidget() is win.vba_setup
    assert not win.vba_setup.note.isHidden()
    assert win.vba_setup.note.text()
    win.close()


def test_reconcile_file_boxes_accept_dropped_excel_files(app, tmp_path):
    from PySide6.QtCore import QMimeData, QPointF, QUrl
    from PySide6.QtGui import QDropEvent

    import mkr.vba_gui as vba_gui

    def drop(box, path, text=None):
        mime = QMimeData()
        if path is not None:
            mime.setUrls([QUrl.fromLocalFile(str(path))])
        else:
            mime.setText(text or "")
        box.dropEvent(QDropEvent(
            QPointF(2, 2), Qt.DropAction.CopyAction, mime,
            Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
        ))

    win = _new_window(app)
    win._open_vba("ReconcileSheets")
    app.processEvents()
    setup = win.vba_setup
    box_a = setup._fields["file_a"]
    box_b = setup._fields["file_b"]

    assert isinstance(box_a, vba_gui._ExcelFileLineEdit)
    assert isinstance(box_b, vba_gui._ExcelFileLineEdit)
    assert "拖" in box_a.placeholderText()

    file_a = tmp_path / "A表.xlsx"
    file_b = tmp_path / "B表.xlsm"
    file_a.write_bytes(b"x")
    file_b.write_bytes(b"x")
    drop(box_a, file_a)
    drop(box_b, file_b)
    assert Path(box_a.text()) == file_a
    assert Path(box_b.text()) == file_b
    assert Path(setup.values()["file_a"]) == file_a

    # Anything that is not an Excel file leaves the box untouched.
    note = tmp_path / "说明.txt"
    note.write_text("x", encoding="utf-8")
    drop(box_a, note)
    assert Path(box_a.text()) == file_a
    win.close()



def test_move_columns_settings_round_trip(app, tmp_path, monkeypatch):
    """Settings can be exported to a file and imported back into the form."""
    win = _new_window(app)
    win._open_vba("MoveColumnsToSheet")
    app.processEvents()
    setup = win.vba_setup
    assert not setup.config_row.isHidden()
    assert setup.btn_config_import.text() == "导入配置文件"

    setup._fields["file_a"].setText(r"C:\数据\A表.xlsx")
    setup._fields["columns_a"].setText("B:D")
    setup._fields["file_b"].setText(r"C:\数据\B表.xlsx")
    setup._fields["columns_b"].setText("F,G,H")
    setup._fields["keep_format"].set_value("keep_b")
    setup._fields["write_mode"].set_value("new_file")

    target = tmp_path / "移动设置.json"
    monkeypatch.setattr(
        QFileDialog, "getSaveFileName", staticmethod(lambda *a, **k: (str(target), ""))
    )
    monkeypatch.setattr(
        QMessageBox, "information", staticmethod(lambda *a, **k: None)
    )
    setup._export_config()
    data = json.loads(target.read_text(encoding="utf-8"))
    assert data["template"] == "MoveColumnsToSheet"
    assert data["values"]["columns_a"] == "B:D"
    assert data["values"]["columns_b"] == "F,G,H"
    assert data["values"]["keep_format"] == "keep_b"
    assert data["values"]["write_mode"] == "new_file"

    setup._fields["file_a"].setText("")
    setup._fields["columns_a"].setText("")
    setup._fields["keep_format"].set_value("keep_a")
    setup._fields["write_mode"].set_value("direct_b")
    monkeypatch.setattr(
        QFileDialog, "getOpenFileName", staticmethod(lambda *a, **k: (str(target), ""))
    )
    setup._import_config()
    assert setup._fields["file_a"].text() == r"C:\数据\A表.xlsx"
    assert setup._fields["columns_a"].text() == "B:D"
    assert setup._fields["columns_b"].text() == "F,G,H"
    assert setup._fields["keep_format"].value() == "keep_b"
    assert setup._fields["write_mode"].value() == "new_file"

    bad = tmp_path / "坏文件.json"
    bad.write_text("not json", encoding="utf-8")
    warned = []
    monkeypatch.setattr(
        QMessageBox, "warning", staticmethod(lambda *a, **k: warned.append(a))
    )
    monkeypatch.setattr(
        QFileDialog, "getOpenFileName", staticmethod(lambda *a, **k: (str(bad), ""))
    )
    setup._import_config()
    assert warned
    assert setup._fields["columns_a"].text() == "B:D"

    # Templates without settings support do not show the buttons.
    win._open_vba("MergeSheets")
    app.processEvents()
    assert win.vba_setup.config_row.isHidden()
    win.close()
