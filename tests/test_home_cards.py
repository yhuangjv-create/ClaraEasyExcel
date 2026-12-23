"""Regression: hovering a formula card highlights the whole card, not one line.

Bug: the card stylesheet used a bare `QWidget` selector, which also matched
every QLabel inside the card.  Each line therefore painted its own rounded
background and had its own :hover, so sweeping the mouse down a 3-line
description lit up one line at a time instead of the card as a block.
"""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QLabel, QWidget

from mkr.gui import CARD_KIND_ROLE, SidecarWindow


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


def test_card_text_is_never_squeezed(app):
    """Hover fix aside: the card must never be shorter than its own layout.

    v1.3.6 sized list rows from the card's preferred height, but the item style
    still had 6 px padding, so the card received a shorter rect than allocated;
    Qt then squeezed the labels and clipped the top of the bold headline.
    """
    win = SidecarWindow(FakeBridge())
    win.resize(320, 420)
    win.show()
    win.stack.setCurrentWidget(win.home)
    for _ in range(6):
        app.processEvents()

    cards = win.home.list_widget.findChildren(QWidget, "formulaCard")
    assert cards
    for card in cards:
        assert card.height() >= card.minimumSizeHint().height()
        for label in card.findChildren(QLabel):
            assert label.height() >= label.fontMetrics().height()
    win.close()


def test_card_hover_is_scoped_to_the_whole_card(app):
    win = SidecarWindow(FakeBridge())
    win.home.refresh_texts()

    cards = win.home.list_widget.findChildren(QWidget, "formulaCard")
    assert cards, "home screen should render formula cards"

    for card in cards:
        sheet = card.styleSheet()
        # hover must be scoped to the card and never hit a bare QWidget rule
        assert "QWidget#formulaCard" in sheet
        assert "QWidget:hover" not in sheet
        assert "QWidget {\n" not in sheet and "QWidget {" not in sheet

        labels = card.findChildren(QLabel)
        # only two lines now: the headline (formula + one-line summary) and the
        # example formula — the description paragraph was removed on request
        assert len(labels) == 2
        for label in labels:
            # text lines must not paint their own background …
            assert "transparent" in label.styleSheet()
            # … and must let the mouse reach the card for :hover
            assert label.testAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)


def test_generic_catalog_is_searchable_without_flooding_the_default_home(app):
    win = SidecarWindow(FakeBridge())
    # The home screen opens on VBA automation; the formula catalog is the other tab.
    win.home._set_mode(False)
    default_names = [
        win.home.list_widget.item(i).data(Qt.ItemDataRole.UserRole)
        for i in range(win.home.list_widget.count())
    ]
    assert len(default_names) == 43
    assert "ABS" not in default_names

    win.home.search.setText("ABS")
    win.home._on_search()
    abs_names = [
        win.home.list_widget.item(i).data(Qt.ItemDataRole.UserRole)
        for i in range(win.home.list_widget.count())
    ]
    assert abs_names[0] == "ABS"
    assert "IMABS" in abs_names  # exact match first, then genuine substring matches

    win.home.search.setText("TEXT")
    win.home._on_search()
    names = [
        win.home.list_widget.item(i).data(Qt.ItemDataRole.UserRole)
        for i in range(win.home.list_widget.count())
    ]
    assert names[0] == "TEXT"  # exact name first
    assert "TEXTJOIN" in names and "TEXTSPLIT" in names
    win.close()


def _rows(win: SidecarWindow) -> list[tuple[str, str]]:
    return [
        (
            win.home.list_widget.item(i).data(Qt.ItemDataRole.UserRole),
            win.home.list_widget.item(i).data(CARD_KIND_ROLE),
        )
        for i in range(win.home.list_widget.count())
    ]


def _mode_row(win: SidecarWindow):
    layout = win.home.layout()
    for i in range(layout.count()):
        sub = layout.itemAt(i).layout()
        if sub is not None and sub.indexOf(win.home.btn_mode_vba) >= 0:
            return sub
    raise AssertionError("mode row not found")


def test_vba_mode_is_the_default_and_sits_first(app):
    """The home screen opens on VBA automation, and its button leads the row."""
    win = SidecarWindow(FakeBridge())
    assert win.home._vba_mode is True
    assert "VBA" in win.home.btn_mode_vba.text()
    row = _mode_row(win)
    assert row.indexOf(win.home.btn_mode_vba) < row.indexOf(win.home.btn_mode_formula)
    win.close()


def test_search_finds_vba_macros_from_formula_mode(app):
    """Searching "拆分" in formula mode must surface the split macro."""
    win = SidecarWindow(FakeBridge())
    win.home._set_mode(False)
    assert win.home._vba_mode is False

    win.home.search.setText("拆分")
    win.home._on_search()
    rows = _rows(win)
    assert ("SPLITBYCOLUMN", "vba") in rows

    opened: list[str] = []
    win.home.open_vba.connect(opened.append)
    for i in range(win.home.list_widget.count()):
        item = win.home.list_widget.item(i)
        if item.data(CARD_KIND_ROLE) == "vba":
            win.home._on_card_clicked(item)
            break
    assert [name.upper() for name in opened] == ["SPLITBYCOLUMN"]
    assert win.stack.currentWidget() is win.vba_setup
    win.close()


def test_search_finds_formulas_from_vba_mode(app):
    """Searching "VLOOKUP" in VBA mode must surface the formula wizard."""
    win = SidecarWindow(FakeBridge())
    assert win.home._vba_mode is True
    assert {kind for _, kind in _rows(win)} == {"vba"}

    win.home.search.setText("VLOOKUP")
    win.home._on_search()
    rows = _rows(win)
    assert ("VLOOKUP", "formula") in rows

    opened: list[str] = []
    win.home.open_wizard.connect(opened.append)
    for i in range(win.home.list_widget.count()):
        item = win.home.list_widget.item(i)
        if item.data(CARD_KIND_ROLE) == "formula":
            win.home._on_card_clicked(item)
            break
    assert opened == ["VLOOKUP"]
    assert win.stack.currentWidget() is win.wizard
    win.close()
