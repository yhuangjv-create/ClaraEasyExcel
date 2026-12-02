"""Regression: picking a range must survive worksheet switches and long drags.

Reported against 国开行转账明细.xlsx, wizard step 2 (框选区域):
  * the target range was B:D on **Sheet2**, but simply clicking the Sheet2 tab
    was captured as the pick (its A1), so another worksheet could never be
    chosen;
  * dragging across the column headers B→D was cut short at a single column,
    because the mid-drag selection (B:B) stayed stable for two polls and the
    window was popped back to the front, aborting the drag.

Fix under test (gui.WizardScreen._poll_pick):
  * never confirm while the left button is held down;
  * a worksheet change is navigation → re-baseline, never confirm;
  * confirm only a stable, same-sheet, button-released selection, and use the
    sheet-qualified reference (Sheet2!B:D).
"""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication

import mkr.gui as gui
from mkr.gui import SidecarWindow


class PickBridge:
    """Fake Excel: `snap` mirrors what Selection/ActiveCell would report."""

    PATH = r"C:\Users\Administrator\Desktop"

    def __init__(self) -> None:
        self.workbook = "国开行转账明细.xlsx"
        self.snap = {
            "workbook": self.workbook,
            "path": self.PATH,
            "sheet": "Sheet1",
            "address": "B2",
            "ref": "Sheet1!B2",
        }

    def set(self, sheet: str, address: str, workbook: str | None = None) -> None:
        if workbook is not None:
            self.workbook = workbook
        self.snap = {
            "workbook": self.workbook,
            "path": self.PATH,
            "sheet": sheet,
            "address": address,
            "ref": f"{sheet}!{address}",
        }

    def is_connected(self) -> bool:
        return True

    def refresh_binding(self) -> bool:
        return True

    def workbook_name(self) -> str:
        return self.workbook

    def workbook_path(self) -> str:
        return self.PATH

    def read_selection(self, mode: str = "cell"):
        return dict(self.snap)

    def read_selection_address(self, mode: str = "cell"):
        return self.snap["ref"]


@pytest.fixture(scope="module")
def app():
    instance = QApplication.instance()
    return instance or QApplication([])


@pytest.fixture
def mouse(monkeypatch):
    """Drive the real Win32 button state from the test."""
    state = {"down": False}
    monkeypatch.setattr(gui, "_left_button_down", lambda: state["down"])
    return state


def _make_window(app, bridge):
    win = SidecarWindow(bridge)
    win.stack.setCurrentWidget(win.wizard)
    win.show()
    for _ in range(3):
        app.processEvents()
    win.wizard.start("VLOOKUP")
    win.wizard.current = 2          # step 3 = 查找表区域 (range); step 1 is output cell
    win.wizard._render_step()
    win.wizard._pick_from_excel("range")
    for _ in range(3):
        app.processEvents()
    return win


def test_output_cell_prefilled_from_current_excel_selection(app):
    """Step 1 shows the cell Excel already has selected; Next works at once."""
    bridge = PickBridge()
    bridge.set("Sheet3", "D4")
    win = SidecarWindow(bridge)
    wizard = win.wizard
    wizard.start("VLOOKUP")

    assert wizard.input_line.text() == "Sheet3!D4"
    assert wizard.values["__output__"] == "Sheet3!D4"

    wizard._on_next()
    assert wizard.current == 1

    # re-picking overrides the prefill
    wizard.current = 0
    wizard._render_step()
    bridge.set("Sheet1", "B2")
    wizard._apply_pick(dict(bridge.snap))
    assert wizard.input_line.text() == "Sheet1!B2"


def test_direct_excel_selection_is_adopted_without_pick_button(app, monkeypatch):
    """Selecting in Excel without pressing Pick is mirrored into the step."""
    bridge = PickBridge()
    bridge.set("Sheet1", "B2")
    win = SidecarWindow(bridge)
    wizard = win.wizard
    wizard.start("VLOOKUP")
    monkeypatch.setattr(wizard, "isVisible", lambda: True)
    wizard._poll_external_pick()  # sync with the prefilled selection

    wizard.current = 1  # ② 查找值
    bridge.set("Sheet1", "C7")
    wizard._poll_external_pick()

    assert wizard.input_line.text() == "Sheet1!C7"
    assert wizard.values["lookup"] == "Sheet1!C7"


def test_switching_worksheet_is_not_a_pick(app, mouse):
    bridge = PickBridge()
    win = _make_window(app, bridge)
    wizard = win.wizard
    assert wizard._pick_awaiting is True

    # user clicks the Sheet2 tab: down → sheet changes to Sheet2 (A1) → up
    mouse["down"] = True
    bridge.set("Sheet2", "A1")
    for _ in range(2):
        wizard._poll_pick()
    mouse["down"] = False
    bridge.set("Sheet2", "A1")
    for _ in range(4):
        wizard._poll_pick()
    assert wizard._pick_awaiting is True, (
        "a sheet switch (plus its down→up) must not confirm the pick; "
        "Excel auto-selects A1 on the new sheet"
    )
    assert wizard.input_line.text() != "Sheet2!A1"

    wizard.cancel_pick()


def test_drag_is_captured_only_after_release(app, mouse):
    bridge = PickBridge()
    win = _make_window(app, bridge)
    wizard = win.wizard

    # user switches to Sheet2 first
    bridge.set("Sheet2", "A1")
    wizard._poll_pick()
    wizard._poll_pick()

    # starts dragging the column headers: B:B → B:C → B:D, button still down
    mouse["down"] = True
    for addr in ("B:B", "B:B", "B:C", "B:D", "B:D"):
        bridge.set("Sheet2", addr)
        wizard._poll_pick()
        assert wizard._pick_awaiting is True, "must not confirm mid-drag"
    assert win.isMinimized() is True

    # releases the button → one more stable poll → confirmed
    mouse["down"] = False
    bridge.set("Sheet2", "B:D")
    wizard._poll_pick()
    wizard._poll_pick()
    for _ in range(3):
        app.processEvents()

    assert wizard._pick_awaiting is False
    assert wizard.input_line.text() == "Sheet2!B:D"
    assert win.isMinimized() is False


def test_manual_read_uses_sheet_qualified_ref(app, mouse):
    bridge = PickBridge()
    win = _make_window(app, bridge)
    wizard = win.wizard
    wizard._pick_timer.stop()          # simulate the 30 s timeout fallback
    wizard._restore_window()
    wizard._pick_awaiting = True

    bridge.set("Sheet2", "B:D")
    wizard._pick_from_excel("range")   # second click = manual read
    assert wizard.input_line.text() == "Sheet2!B:D"
    assert wizard._pick_awaiting is False


def test_switch_sheet_then_drag_BD_confirms_only_BD(app, mouse):
    """The exact user scenario for 国开行转账明细.xlsx step 2.

    Enter pick mode from Sheet1 → click Sheet2 tab (down→up, Excel auto-A1) →
    drag B→D columns → release → confirm only Sheet2!B:D, not Sheet2!A1.
    """
    bridge = PickBridge()
    win = _make_window(app, bridge)
    wizard = win.wizard

    # Step 1: click Sheet2 tab — this is a genuine down→up with a sheet change
    mouse["down"] = True
    bridge.set("Sheet2", "A1")
    wizard._poll_pick()  # still down, sheet already flipped
    mouse["down"] = False
    for _ in range(3):
        wizard._poll_pick()
    assert wizard._pick_awaiting is True, "sheet switch must not confirm"

    # Step 2: drag column headers B → D
    mouse["down"] = True
    for addr in ("B:B", "B:C", "B:C", "B:D", "B:D"):
        bridge.set("Sheet2", addr)
        wizard._poll_pick()
        assert wizard._pick_awaiting is True, "mid-drag must not confirm"

    # Step 3: release → stable → confirm
    mouse["down"] = False
    for _ in range(3):
        wizard._poll_pick()
    for _ in range(3):
        app.processEvents()

    assert wizard._pick_awaiting is False
    assert wizard.input_line.text() == "Sheet2!B:D"
    assert win.isMinimized() is False


def test_pick_from_other_workbook_is_qualified(app, mouse):
    """A range picked in another file must carry the [Book.xlsx] prefix.

    User scenario: step 1 picks Sheet1!B2 from 国开行转账明细.xlsx, step 2
    drags Sheet2!B:D in 国开行转账明细 - 副本.xlsx.  The built formula has to
    say '[国开行转账明细 - 副本.xlsx]Sheet2'!$B:$D — without it Excel looks
    for Sheet2 in the host workbook and the reference breaks.
    """
    bridge = PickBridge()
    win = _make_window(app, bridge)
    wizard = win.wizard

    # drag B:D on Sheet2 of the *copy* workbook
    bridge.set("Sheet2", "B:D", workbook="国开行转账明细 - 副本.xlsx")
    wizard._poll_pick()
    mouse["down"] = True
    wizard._poll_pick()
    mouse["down"] = False
    for _ in range(3):
        wizard._poll_pick()
    for _ in range(3):
        app.processEvents()

    assert wizard._pick_awaiting is False
    assert wizard.input_line.text() == "Sheet2!B:D"

    # written into the original file → the copy must be workbook-qualified
    args = wizard.args_for_target("国开行转账明细.xlsx", bridge.PATH)
    body = wizard.formula.build(**args)
    assert (
        "'[国开行转账明细 - 副本.xlsx]Sheet2'!$B:$D" in body
    ), f"cross-workbook ref lost its [Book] prefix: {body}"

    # written into the same copy file → plain sheet ref, no prefix
    same = wizard.args_for_target("国开行转账明细 - 副本.xlsx", bridge.PATH)
    assert same["table"] == "Sheet2!B:D"
