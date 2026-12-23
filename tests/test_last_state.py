"""Last used state: reopen where the user stopped + a “Recent” home section."""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QLabel

from mkr.config import Config, _clean_feature_list
from mkr.gui import CARD_KIND_ROLE, CARD_RECENT_ROLE, SidecarWindow
from mkr.i18n import tr
from mkr.vba import all_template_names


class FakeBridge:
    def is_connected(self) -> bool:
        return False

    def refresh_binding(self) -> bool:
        return False

    def workbook_name(self) -> str:
        return ""


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


def _rows(win: SidecarWindow) -> list[tuple[str, str]]:
    return [
        (
            win.home.list_widget.item(i).data(Qt.ItemDataRole.UserRole),
            win.home.list_widget.item(i).data(CARD_KIND_ROLE),
        )
        for i in range(win.home.list_widget.count())
    ]


def test_remember_feature_moves_it_to_the_front_and_keeps_the_last_inputs(app):
    cfg = Config.get()
    cfg.remember_feature("formula", "SUMIF", {"criteria": ">10"}, step=2)
    cfg.remember_feature("vba", "DEDUPE")
    cfg.remember_feature("formula", "SUMIF", {"criteria": ">20"}, step=1)

    assert [(e["kind"], e["name"]) for e in cfg.recent_features] == [
        ("formula", "SUMIF"),
        ("vba", "DEDUPE"),
    ]
    assert cfg.last_feature["args"] == {"criteria": ">20"}
    assert cfg.last_feature["step"] == 1
    assert cfg.open_page == "feature"


def test_home_lists_recent_features_newest_first(app):
    cfg = Config.get()
    cfg.recent_features = [
        {"kind": "vba", "name": "SPLITBYCOLUMN"},
        {"kind": "formula", "name": "VLOOKUP"},
    ]
    win = SidecarWindow(FakeBridge())
    win.home._set_mode(False)  # formula catalogue lives behind its own tab now
    win.home.refresh_texts()

    rows = _rows(win)
    assert rows[0] == ("SPLITBYCOLUMN", "vba")
    assert rows[1] == ("VLOOKUP", "formula")
    # then the “all formulas” heading and the regular catalogue below it
    heading = win.home.list_widget.item(2).text()
    assert heading == tr("home_all", lang=Config.get().lang)
    rest = [name for name, _ in rows[3:]]
    # the full catalogue stays complete: the shortcut does not take entries away
    assert len(rest) == 43
    assert "VLOOKUP" in rest
    assert "SUM" in rest
    assert win.home.recom_head.text() == tr("home_recent", lang=Config.get().lang)
    win.close()


def test_recent_cards_show_only_the_title(app):
    cfg = Config.get()
    cfg.recent_features = [
        {"kind": "formula", "name": "VLOOKUP"},
        {"kind": "vba", "name": "SPLITBYCOLUMN"},
    ]
    win = SidecarWindow(FakeBridge())
    win.home.refresh_texts()

    lst = win.home.list_widget
    formula_labels = [w.text() for w in lst.itemWidget(lst.item(0)).findChildren(QLabel)]
    assert len(formula_labels) == 1  # headline only, no example line
    assert "VLOOKUP" in formula_labels[0]

    vba_labels = [w.text() for w in lst.itemWidget(lst.item(1)).findChildren(QLabel)]
    assert len(vba_labels) == 1  # no “level · description” line
    assert vba_labels[0].startswith("VBA · ")

    # the regular catalogue below still carries the small description line
    full_card = lst.itemWidget(lst.item(3))
    assert len(full_card.findChildren(QLabel)) == 2
    win.close()


def test_remember_feature_treats_name_spellings_as_one_feature(app):
    cfg = Config.get()
    cfg.remember_feature("vba", "MergeFolderWorkbooks")
    cfg.remember_feature("vba", "MERGEFOLDERWORKBOOKS")

    assert len(cfg.recent_features) == 1
    assert cfg.last_feature["name"] == "MERGEFOLDERWORKBOOKS"


def test_stored_recents_are_normalised_and_deduplicated_on_load(app):
    entries = _clean_feature_list(
        [
            {"kind": "vba", "name": "MergeFolderWorkbooks"},
            {"kind": "vba", "name": "MERGEFOLDERWORKBOOKS"},
            {"kind": "formula", "name": "vlookup"},
        ]
    )
    assert entries == [
        {"kind": "vba", "name": "MERGEFOLDERWORKBOOKS"},
        {"kind": "formula", "name": "VLOOKUP"},
    ]


def test_recent_section_lists_each_feature_once(app):
    cfg = Config.get()
    cfg.recent_features = [
        {"kind": "vba", "name": "MergeFolderWorkbooks"},
        {"kind": "vba", "name": "MERGEFOLDERWORKBOOKS"},
        {"kind": "formula", "name": "CONCAT"},
        {"kind": "formula", "name": "CONCATENATE"},
    ]
    win = SidecarWindow(FakeBridge())
    win.home._set_mode(False)  # formula catalogue lives behind its own tab now
    win.home.refresh_texts()

    names = [name for name, _ in _rows(win)]
    lst = win.home.list_widget
    recent_names = [
        lst.item(i).data(Qt.ItemDataRole.UserRole)
        for i in range(lst.count())
        if lst.item(i).data(CARD_RECENT_ROLE)
    ]
    assert len(recent_names) == 2  # one macro + one formula, no spellings twice
    assert recent_names.count("MergeFolderWorkbooks") + recent_names.count(
        "MERGEFOLDERWORKBOOKS"
    ) == 1
    assert recent_names.count("CONCAT") + recent_names.count("CONCATENATE") == 1

    # the shortcut does not shrink the catalogue below it
    assert names.count("CONCAT") == 2
    # two surviving recent cards, then the “all formulas” heading
    assert lst.item(2).text() == tr("home_all", lang=Config.get().lang)
    assert lst.item(3).data(CARD_KIND_ROLE) in ("formula", "vba")
    win.close()


def test_recent_menu_follows_the_file_recent_logic(app):
    cfg = Config.get()
    cfg.recent_features = [{"kind": "formula", "name": "VLOOKUP"}]
    win = SidecarWindow(FakeBridge())
    win.home.refresh_texts()

    menu = win.home._recent_menu()
    texts = [a.text() for a in menu.actions()]
    assert texts == [
        tr("recent_hide", lang=cfg.lang),
        tr("recent_settings", lang=cfg.lang),
        tr("recent_clear", lang=cfg.lang),
    ]
    hide, _settings, clear = menu.actions()
    assert hide.isCheckable() and not hide.isChecked()
    assert clear.isEnabled()

    cfg.recent_features = []
    assert not win.home._recent_menu().actions()[2].isEnabled()  # nothing to clear
    win.close()


def test_hide_recent_removes_its_block_and_remembers_the_choice(app):
    cfg = Config.get()
    cfg.recent_features = [{"kind": "formula", "name": "VLOOKUP"}]
    win = SidecarWindow(FakeBridge())
    win.home._set_mode(False)  # formula catalogue lives behind its own tab now
    win.home.refresh_texts()
    assert win.home.list_widget.item(0).data(CARD_RECENT_ROLE)

    win.home._set_recent_hidden(True)
    assert cfg.recent_hidden is True
    assert not win.home.list_widget.item(0).data(CARD_RECENT_ROLE)
    assert win.home.recom_head.text() == tr("home_all", lang=cfg.lang)
    # the list itself is kept, only the block is hidden
    assert [e["name"] for e in cfg.recent_features] == ["VLOOKUP"]

    win.home._set_recent_hidden(False)
    assert win.home.list_widget.item(0).data(CARD_RECENT_ROLE)
    win.close()


def test_recent_limit_decides_how_many_entries_show(app):
    cfg = Config.get()
    cfg.recent_features = [
        {"kind": "formula", "name": "SUM"},
        {"kind": "formula", "name": "VLOOKUP"},
        {"kind": "vba", "name": "SPLITBYCOLUMN"},
        {"kind": "formula", "name": "COUNT"},
    ]
    cfg.recent_limit = 2
    win = SidecarWindow(FakeBridge())
    win.home._set_mode(False)  # formula catalogue lives behind its own tab now
    win.home.refresh_texts()

    lst = win.home.list_widget
    assert lst.item(0).data(CARD_RECENT_ROLE) and lst.item(1).data(CARD_RECENT_ROLE)
    assert not lst.item(2).data(CARD_RECENT_ROLE)  # heading, then the catalogue
    assert lst.item(2).text() == tr("home_all", lang=cfg.lang)
    win.close()


def test_remove_recent_drops_only_that_entry(app):
    cfg = Config.get()
    cfg.recent_features = [
        {"kind": "vba", "name": "MERGEFOLDERWORKBOOKS"},
        {"kind": "formula", "name": "VLOOKUP"},
    ]
    win = SidecarWindow(FakeBridge())
    win.home.refresh_texts()

    win.home._remove_recent("vba", "MergeFolderWorkbooks")
    assert cfg.recent_features == [{"kind": "formula", "name": "VLOOKUP"}]
    first = [name for name, _ in _rows(win) if name][0]
    assert first == "VLOOKUP"
    win.close()


def test_full_catalogue_keeps_the_features_shown_as_recent(app):
    cfg = Config.get()
    cfg.recent_features = [
        {"kind": "vba", "name": "SPLITBYCOLUMN"},
        {"kind": "formula", "name": "VLOOKUP"},
    ]
    win = SidecarWindow(FakeBridge())
    win.home._set_mode(False)  # formula catalogue lives behind its own tab now

    # formula mode: the VLOOKUP shortcut plus the untouched 42-formula catalogue
    formula_names = [name for name, kind in _rows(win) if kind == "formula"]
    assert formula_names.count("VLOOKUP") == 2
    assert len(formula_names) == 44

    win.home._set_mode(True)
    vba_names = [name for name, kind in _rows(win) if kind == "vba"]
    assert vba_names.count("SPLITBYCOLUMN") == 2
    # every template is still there, plus the one in the recent block
    assert len(vba_names) == len(all_template_names()) + 1
    win.close()


def test_home_without_recents_keeps_the_plain_catalogue(app):
    win = SidecarWindow(FakeBridge())
    win.home._set_mode(False)  # formula catalogue lives behind its own tab now
    win.home.refresh_texts()

    rows = _rows(win)
    assert win.home.list_widget.item(0).text() == ""  # no heading row
    assert win.home.recom_head.text() == tr("home_all", lang=Config.get().lang)
    assert len(rows) == 43
    win.close()


def test_restore_reopens_the_formula_with_its_inputs_and_step(app):
    cfg = Config.get()
    cfg.last_feature = {
        "kind": "formula",
        "name": "VLOOKUP",
        "args": {"__output__": "Sheet1!D2", "lookup": "Sheet1!A2"},
        "step": 1,
    }
    cfg.open_page = "feature"

    win = SidecarWindow(FakeBridge())
    assert win.stack.currentWidget() is win.home  # the constructor stays on home
    win.restore_last_state()

    assert win.stack.currentWidget() is win.wizard
    assert win.wizard.formula is not None
    assert win.wizard.formula.name == "VLOOKUP"
    assert win.wizard.values["__output__"] == "Sheet1!D2"
    assert win.wizard.values["lookup"] == "Sheet1!A2"
    assert win.wizard.current == 1
    assert win.wizard.input_line.text() == "Sheet1!A2"
    win.close()


def test_restore_reopens_the_vba_setup_with_its_inputs(app):
    cfg = Config.get()
    cfg.last_feature = {
        "kind": "vba",
        "name": "DEDUPEROWS",
        "args": {"key_columns": "A,C"},
        "step": 0,
    }
    cfg.open_page = "feature"

    win = SidecarWindow(FakeBridge())
    win.restore_last_state()

    assert win.stack.currentWidget() is win.vba_setup
    assert win.vba_setup.template is not None
    assert win.vba_setup.template.name.upper() == "DEDUPEROWS"
    assert win.vba_setup.values()["key_columns"] == "A,C"
    win.close()


def test_restore_keeps_home_when_the_app_closed_on_home(app):
    cfg = Config.get()
    cfg.last_feature = {"kind": "formula", "name": "VLOOKUP", "args": {}, "step": 0}
    cfg.open_page = "home"

    win = SidecarWindow(FakeBridge())
    win.restore_last_state()
    assert win.stack.currentWidget() is win.home
    win.close()


def test_capture_state_stores_the_visible_inputs_and_the_current_screen(app):
    win = SidecarWindow(FakeBridge())
    win._open_wizard("VLOOKUP")
    win.wizard.input_line.setText("Sheet1!B2")  # step 1 box, “Next” not pressed
    win._capture_state()

    cfg = Config.get()
    assert cfg.open_page == "feature"
    assert cfg.last_feature["name"] == "VLOOKUP"
    assert cfg.last_feature["args"]["__output__"] == "Sheet1!B2"

    win._go_home()
    win._capture_state()
    assert cfg.open_page == "home"
    win.close()
