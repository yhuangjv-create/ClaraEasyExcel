"""The “示例” button on the wizard / VBA setup screens must follow the registry."""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication

from mkr.examples import has_example
from mkr.gui import SidecarWindow
from mkr.i18n import tr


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


def test_formula_button_shows_only_when_an_example_exists(app):
    win = SidecarWindow(FakeBridge())
    for name in ("SUM", "VLOOKUP", "TEXT", "TRIM"):
        win.wizard.start(name)
        assert win.wizard.btn_example.isHidden() == (not has_example(name)), name


def test_vba_button_shows_only_when_an_example_exists(app):
    win = SidecarWindow(FakeBridge())
    for name in ("MERGESHEETS", "PAYSLIPS"):
        win.vba_setup.start(name)
        assert win.vba_setup.btn_example.isHidden() == (not has_example(name)), name


def test_menu_labels_are_translated(app):
    win = SidecarWindow(FakeBridge())
    win.wizard.start("SUM")
    assert win.wizard.btn_example.text() == tr("example_button", lang="zh")
    assert win.wizard._act_example_preview.text() == tr("example_preview", lang="zh")
    assert win.wizard._act_example_download.text() == tr("example_download", lang="zh")


def test_preview_action_hands_the_workbook_to_the_shell(app, monkeypatch):
    opened: list[str] = []
    monkeypatch.setattr("mkr.gui.preview_example", opened.append)
    win = SidecarWindow(FakeBridge())
    win.wizard.start("VLOOKUP")
    win.wizard._act_example_preview.trigger()
    assert opened == ["VLOOKUP"]
    assert win.wizard.warn_label.text() == ""


def test_preview_failure_is_reported_inline(app, monkeypatch):
    def boom(_key: str) -> None:
        raise FileNotFoundError

    monkeypatch.setattr("mkr.gui.preview_example", boom)
    win = SidecarWindow(FakeBridge())
    win.wizard.start("SUM")
    win.wizard._act_example_preview.trigger()
    assert win.wizard.warn_label.text() == tr("example_missing", lang="zh")


def test_download_action_copies_the_file(app, monkeypatch, tmp_path):
    target = tmp_path / "导出.xlsx"

    class _Dialog:
        @staticmethod
        def getSaveFileName(*_args, **_kwargs):
            return str(target), "Excel (*.xlsx)"

    monkeypatch.setattr("mkr.gui.QFileDialog", _Dialog)
    win = SidecarWindow(FakeBridge())
    win.wizard.start("SUMIF")
    win.wizard._act_example_download.trigger()
    assert target.is_file()
    assert str(target) in win.wizard.warn_label.text()
