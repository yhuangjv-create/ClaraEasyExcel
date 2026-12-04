"""UI regression: an actionable hint must render a real 一键套用 button.

The user's complaint was that the "公式体检建议" panel only ever showed an
info-only note with no button. This drives PreviewScreen.render_diagnostics()
off-screen with a fake bridge and asserts a QPushButton carrying the Apply-fix
label exists, and that the status line does not claim "无一键套用方案".
"""
from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

pytest.importorskip("PySide6")

from PySide6.QtWidgets import QApplication, QPushButton  # noqa: E402

from mkr.formulas.base import Suggestion  # noqa: E402
from mkr.formulas.vlookup import VLookup  # noqa: E402
from mkr.gui import PreviewScreen, _order_suggestion_cards  # noqa: E402
from mkr.i18n import tr  # noqa: E402


class _Bridge:
    """Value lives in column B; C column (the table's first col) has no match."""

    def is_connected(self) -> bool:
        return True

    def read_cell_value(self, address: str):
        return "20260929548200"

    def read_range_values(self, address: str):
        return ["李璇", "刘国超"]

    def find_lookup_candidates(self, lookup_val, **kwargs):
        return [
            {"workbook": "国开行转账明细 - 副本.xlsx", "path": "",
             "sheet": "Sheet2", "col_letter": "B", "col_index": 2},
        ]

    def get_cell_error(self, address: str):
        return None

    def read_selection(self, mode: str):
        return {"ref": "Sheet2!R5"}


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


def _make_preview(app) -> PreviewScreen:
    preview = PreviewScreen()
    preview.bridge = _Bridge()  # window() == itself (no parent)
    preview.formula = VLookup()
    preview.generated = (
        "VLOOKUP(Sheet2!B2, "
        "'[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I, 3, FALSE)"
    )
    preview._wizard_args = {
        "lookup": "Sheet2!B2",
        "table": "'[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I",
        "col_index": "3",
        "match_mode": "FALSE",
    }
    preview.set_write_target("Sheet2!R5")
    return preview


def test_actionable_hint_renders_apply_button(app):
    preview = _make_preview(app)
    preview.render_diagnostics(preview._wizard_args)

    buttons = [b.text() for b in preview.findChildren(QPushButton)]
    assert tr("diag_fix_action", lang="zh") in buttons, buttons


def test_status_does_not_claim_no_fix_when_a_fix_exists(app):
    preview = _make_preview(app)
    preview.render_diagnostics(preview._wizard_args)

    text = preview.status_label.text()
    assert "无一键套用方案" not in text
    assert tr("diag_precheck_prompt", lang="zh") == text


def test_back_button_exists_and_emits(app):
    preview = _make_preview(app)
    preview.refresh_texts()

    assert preview._btn_back_ref.text() == tr("wizard_prev", lang="zh")

    fired: list[bool] = []
    preview.back_requested.connect(lambda: fired.append(True))
    preview._btn_back_ref.click()
    assert fired == [True]


def test_iferror_fallback_is_always_the_last_option():
    """The generic IFERROR wrapper must sort last for ANY formula's hints."""
    real_fix = Suggestion(
        zh_title="找到正确列", en_title="Right column",
        zh_detail="", en_detail="",
        zh_fix="VLOOKUP(A1,$B:$H,2,FALSE)", en_fix="VLOOKUP(A1,$B:$H,2,FALSE)",
    )
    info = Suggestion(zh_title="提示", en_title="Note", zh_detail="", en_detail="")
    iferror = Suggestion(
        zh_title="套 IFERROR 容错（找不到时显示空白）", en_title="IFERROR",
        zh_detail="", en_detail="",
        zh_fix='IFERROR(=VLOOKUP(A1,$C:$I,3,FALSE), "")',
        en_fix='IFERROR(=VLOOKUP(A1,$C:$I,3,FALSE), "")',
    )
    ordered = _order_suggestion_cards(
        [("pre", iferror), ("post", info), ("pre", real_fix)]
    )
    assert ordered[-1][1] is iferror
    assert ordered[0][1] is real_fix  # actionable fix still first


def test_rendered_iferror_card_is_last(app):
    preview = _make_preview(app)
    preview.render_diagnostics(preview._wizard_args)

    layout = preview._diag_layout
    cards = [
        layout.itemAt(i).widget()
        for i in range(layout.count())
        if layout.itemAt(i).widget() is not None
    ]
    last_card = cards[-1]
    labels = [lab.text() for lab in last_card.findChildren(type(preview.preview_box))]
    assert any("IFERROR(" in text for text in labels), labels


def test_relative_range_renders_absolute_fix_and_keeps_iferror_last(app):
    preview = _make_preview(app)
    preview.generated = "VLOOKUP(Sheet2!B2, C2:I20, 3, FALSE)"
    preview._wizard_args["table"] = "C2:I20"
    preview.render_diagnostics(preview._wizard_args)

    cards = [
        preview._diag_layout.itemAt(i).widget()
        for i in range(preview._diag_layout.count())
        if preview._diag_layout.itemAt(i).widget() is not None
    ]
    texts = [
        [label.text() for label in card.findChildren(type(preview.preview_box))]
        for card in cards
    ]
    assert any("$C$2:$I$20" in text for labels in texts for text in labels)
    assert any("IFERROR(" in text for text in texts[-1])

