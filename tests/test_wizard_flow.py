"""Regression: the wizard must advance exactly one step per click.

Bug (v1.2.2 and earlier): _render_step() called a bare btn_next.disconnect(),
which raises TypeError in PySide6 and disconnects nothing, so every rendered
step added one more _on_next connection.  A single click then jumped several
steps (e.g. 1 → 4 after coming back to the home screen).
"""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication

from mkr.gui import SidecarWindow


class FakeBridge:
    def is_connected(self) -> bool:
        return False

    def refresh_binding(self) -> bool:
        return False

    def workbook_name(self) -> str:
        return ""


@pytest.fixture(scope="module")
def app():
    instance = QApplication.instance()
    return instance or QApplication([])


def test_one_click_advances_one_step(app):
    win = SidecarWindow(FakeBridge())
    win.wizard.start("VLOOKUP")
    assert win.wizard.current == 0
    for expected in (1, 2, 3, 4):
        win.wizard.btn_next.click()
        assert win.wizard.current == expected, "one click must advance one step"
        assert win.wizard.btn_next.text().strip() != ""


def test_first_step_is_output_cell(app):
    """Every formula starts by choosing where the result goes (Excel's flow)."""
    win = SidecarWindow(FakeBridge())
    win.wizard.start("VLOOKUP")
    assert len(win.wizard.steps) == 5
    first = win.wizard.steps[0]
    assert first.key == "__output__"
    assert first.kind == "cell"

    # the wizard-only key must never leak into the generated formula
    vals = dict(win.wizard.values, __output__="Sheet1!R2")
    assert win.wizard.formula.build(**vals) == "VLOOKUP(A2, $D:$F, 3, FALSE)"


def test_reopen_resets_to_first_step(app):
    win = SidecarWindow(FakeBridge())
    win.wizard.start("VLOOKUP")
    for _ in range(3):
        win.wizard.btn_next.click()

    win._go_home()
    win._open_wizard("VLOOKUP")

    assert win.wizard.current == 0
    win.wizard.btn_next.click()
    assert win.wizard.current == 1


def test_back_button_left_of_next_is_labelled(app):
    """The button left of “Next” must read “Back” — it used to be blank.

    btn_prev was created and wired to _on_prev, but _refresh_static_texts()
    never set its text, so the wizard showed an empty ghost button.
    """
    from mkr.config import Config
    from mkr.i18n import tr

    win = SidecarWindow(FakeBridge())
    win.wizard.start("VLOOKUP")
    expected = tr("wizard_prev", lang=Config.get().lang)
    assert win.wizard.btn_prev.text() == expected
    assert expected.strip() != ""

    # it also has to survive a language switch (in-memory only, no config write)
    cfg = Config.get()
    original = cfg.lang
    try:
        cfg.lang = "en" if original == "zh" else "zh"
        win.wizard.refresh_texts()
        assert win.wizard.btn_prev.text() == tr("wizard_prev", lang=cfg.lang)
    finally:
        cfg.lang = original
        win.wizard.refresh_texts()


def test_generic_catalog_formula_uses_the_normal_output_and_preview_flow(app):
    win = SidecarWindow(FakeBridge())
    win.wizard.start("ABS")
    assert len(win.wizard.steps) == 2
    assert win.wizard.steps[1].key == "arguments"
    assert win.wizard.steps[1].kind == "text"

    win.wizard.input_line.setText("Sheet1!A1")
    win.wizard.btn_next.click()
    assert win.wizard.current == 1
    win.wizard.input_line.setText("-12.5")
    win.wizard.btn_next.click()

    assert win.stack.currentWidget() is win.preview
    assert win.preview.generated == "ABS(-12.5)"
    assert win.wizard.values["__output__"] == "Sheet1!A1"
    win.close()
