"""Regression: the sidecar must never launch Excel by itself (v1.3.12).

Cold start used to spawn a blank Excel.  `connect()` retried for 8 s and then
called `Dispatch` as soon as no Excel window existed yet — so when the app
started a moment before the user's own Excel appeared, it created an empty
workbook of its own.  `connect()` now only reports the state; the window keeps
re-attaching in the background.
"""

import os
from types import SimpleNamespace

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

from mkr import excel_bridge


@pytest.fixture
def bridge(monkeypatch):
    if excel_bridge.win32com is None:
        pytest.skip("pywin32 not installed")
    instance = excel_bridge.ExcelComBridge()
    monkeypatch.setattr(instance, "co_init", lambda: None)
    monkeypatch.setattr(excel_bridge.time, "sleep", lambda _seconds: None)
    monkeypatch.setattr(instance, "_try_attach", lambda: False)

    spawned: list[str] = []
    monkeypatch.setattr(
        excel_bridge.win32com.client,
        "Dispatch",
        lambda prog_id: spawned.append(prog_id),
        raising=False,
    )
    instance.spawned = spawned
    return instance


def test_connect_never_starts_excel(bridge, monkeypatch):
    monkeypatch.setattr(bridge, "_excel_hwnds", lambda: [])

    result = bridge.connect()

    assert result == {"ok": False, "error": "excel_not_running"}
    assert bridge.spawned == []


def test_connect_reports_busy_when_a_window_exists(bridge, monkeypatch):
    monkeypatch.setattr(bridge, "_excel_hwnds", lambda: [123])

    result = bridge.connect()

    assert result == {"ok": False, "error": "excel_busy"}
    assert bridge.spawned == []


class FakeFormulaCell:
    def __init__(self, number_format="@", *, reject_write=False, accept_formula=True):
        self._number_format = number_format
        self.reject_write = reject_write
        self.accept_formula = accept_formula
        self.HasFormula = False
        self.Value2 = None
        self.events = []

    @property
    def NumberFormat(self):
        return self._number_format

    @NumberFormat.setter
    def NumberFormat(self, value):
        self.events.append(("format", value))
        self._number_format = value

    @property
    def NumberFormatLocal(self):
        return self._number_format

    @NumberFormatLocal.setter
    def NumberFormatLocal(self, value):
        self.events.append(("format_local", value))
        self._number_format = value

    @property
    def Formula(self):
        return getattr(self, "_formula", "")

    @Formula.setter
    def Formula(self, value):
        self.events.append(("formula", value))
        if self.reject_write:
            raise RuntimeError("write rejected")
        self._formula = value
        self.HasFormula = self.NumberFormat != "@" and self.accept_formula
        self.Value2 = 3 if self.HasFormula else value

    def Calculate(self):
        self.events.append(("calculate", None))


def test_text_target_becomes_general_before_formula_and_is_recalculated():
    cell = FakeFormulaCell("@")

    fixed = excel_bridge._write_formula_to_cell(cell, "=1+2")

    assert fixed is True
    assert cell.NumberFormat == "General"
    assert cell.HasFormula is True
    assert cell.Value2 == 3
    assert cell.events.index(("format", "General")) < cell.events.index(
        ("formula", "=1+2")
    )
    assert cell.events[-1] == ("calculate", None)


def test_localized_general_format_is_used_for_chinese_excel():
    cell = FakeFormulaCell("@")
    international = [None] * 26
    international[25] = "G/通用格式"
    cell.Application = SimpleNamespace(International=tuple(international))

    fixed = excel_bridge._write_formula_to_cell(cell, "=1+2")

    assert fixed is True
    assert cell.NumberFormat == "G/通用格式"
    assert cell.HasFormula is True
    assert cell.events[0] == ("format_local", "G/通用格式")


def test_non_text_target_format_is_preserved():
    cell = FakeFormulaCell("0.00")

    fixed = excel_bridge._write_formula_to_cell(cell, "=1+2")

    assert fixed is False
    assert cell.NumberFormat == "0.00"
    assert cell.HasFormula is True


def test_formula2_is_preferred_when_dynamic_arrays_are_supported():
    class Formula2Cell(FakeFormulaCell):
        @property
        def Formula2(self):
            return getattr(self, "_formula", "")

        @Formula2.setter
        def Formula2(self, value):
            self.events.append(("formula2", value))
            self._formula = value
            self.HasFormula = self.NumberFormat != "@" and self.accept_formula
            self.Value2 = 3 if self.HasFormula else value

    cell = Formula2Cell("General")
    assert excel_bridge._write_formula_to_cell(cell, "=SEQUENCE(3)") is False
    assert cell.Formula2 == "=SEQUENCE(3)"
    assert cell.HasFormula is True
    assert ("formula2", "=SEQUENCE(3)") in cell.events
    assert not any(event == ("formula", "=SEQUENCE(3)") for event in cell.events)


def test_failed_formula_write_restores_original_text_format():
    cell = FakeFormulaCell("@", reject_write=True)

    with pytest.raises(RuntimeError, match="write rejected"):
        excel_bridge._write_formula_to_cell(cell, "=1+2")

    assert cell.NumberFormat == "@"
    assert cell.events[-1] == ("format", "@")


def test_set_formula_rejects_fake_success_and_reports_real_format_fix(monkeypatch):
    refusing = FakeFormulaCell("General", accept_formula=False)
    with pytest.raises(RuntimeError, match="did not accept"):
        excel_bridge._write_formula_to_cell(refusing, "=1+2")

    cell = FakeFormulaCell("@")
    sheet = type("Sheet", (), {"Range": lambda self, address: cell})()
    book = type("Book", (), {"ActiveSheet": sheet})()
    instance = excel_bridge.ExcelComBridge()
    instance._excel = type("Excel", (), {"ActiveWorkbook": book})()
    monkeypatch.setattr(instance, "_with_protection", lambda work: work())

    result = instance.set_formula("A1", "1+2")

    assert result == {"ok": True, "data": "A1", "format_fixed": True}
    assert cell.HasFormula is True
