"""The bundled example workbooks must stay complete, green-free and copyable."""
from __future__ import annotations

import math
import unicodedata
from pathlib import Path

import pytest
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from mkr.examples import (
    EXAMPLE_DIR,
    EXAMPLES,
    all_example_keys,
    example_path,
    has_example,
    preview_example,
    save_example,
)
from mkr.formulas.base import all_formula_names
from mkr.vba import all_template_names

EXPECTED_COUNT = 74

FORMULA_KEYS = [key for key in all_example_keys() if key in set(all_formula_names())]
VBA_KEYS = [key for key in all_example_keys() if key in set(all_template_names())]
VBA_SHEETS = ["案例数据", "结果预览", "怎么用"]
# Macros that read more than one source sheet ship extra sheets before the preview.
EXTRA_SHEETS = {"SEARCHROWS": ["选课记录"]}


def _greenish(argb: str | None) -> bool:
    if not argb:
        return False
    raw = argb[-6:]
    if len(raw) < 6 or raw == "000000":
        return False
    red, green, blue = (int(raw[i : i + 2], 16) for i in (0, 2, 4))
    return green > red + 16 and green > blue + 16


def test_registry_size() -> None:
    assert len(EXAMPLES) == EXPECTED_COUNT
    assert len(all_example_keys()) == EXPECTED_COUNT


def test_every_example_key_maps_to_a_known_feature() -> None:
    known = set(all_formula_names()) | set(all_template_names())
    assert set(EXAMPLES) <= known


def test_every_example_ships_a_workbook() -> None:
    missing = [key for key in EXAMPLES if example_path(key) is None]
    assert missing == []


def test_files_directory_matches_registry() -> None:
    # Excel leaves ~$name.xlsx lock files behind while a user has a sample open.
    on_disk = {
        p.stem for p in EXAMPLE_DIR.glob("*.xlsx") if not p.name.startswith("~$")
    }
    assert on_disk == set(EXAMPLES)


@pytest.mark.parametrize("key", all_example_keys())
def test_workbook_layout_and_palette(key: str) -> None:
    workbook = load_workbook(example_path(key))
    ws = workbook.active
    assert isinstance(ws["A1"].value, str) and ws["A1"].value.strip()
    assert "场景" in str(ws["A2"].value)
    # The whole point of the colour coding: no green anywhere.
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                assert not _greenish(getattr(cell.fill.start_color, "rgb", None)), (sheet.title, cell.coordinate)


@pytest.mark.parametrize("key", FORMULA_KEYS)
def test_workbook_contains_formulas(key: str) -> None:
    ws = load_workbook(example_path(key)).active
    formulas = [
        cell.value
        for row in ws.iter_rows()
        for cell in row
        if isinstance(cell.value, str) and cell.value.startswith("=")
    ]
    assert formulas


@pytest.mark.parametrize("key", VBA_KEYS)
def test_vba_workbook_has_three_sheets(key: str) -> None:
    workbook = load_workbook(example_path(key))
    expected = ["案例数据"] + EXTRA_SHEETS.get(key, []) + ["结果预览", "怎么用"]
    assert workbook.sheetnames == expected
    guide = workbook["怎么用"]
    assert "参数" in str(guide["A6"].value)


def _units(text: str) -> float:
    return sum(2.0 if unicodedata.east_asian_width(char) in ("W", "F") else 1.0 for char in text)


def _usable_width(sheet, cell, merged: dict[tuple[int, int], float]) -> float:
    span = merged.get((cell.row, cell.column))
    if span is not None:
        return span
    return (sheet.column_dimensions[get_column_letter(cell.column)].width or 8.43) - 1.5


def _lines(text: str, width: float) -> int:
    return sum(max(1, math.ceil(_units(part) / max(width, 4.0))) for part in text.split("\n"))


@pytest.mark.parametrize("key", all_example_keys())
def test_every_text_cell_is_fully_visible(key: str) -> None:
    """Wrapped text plus a fitted row height — nothing may be cut off."""
    workbook = load_workbook(example_path(key))
    for sheet in workbook.worksheets:
        merged: dict[tuple[int, int], float] = {}
        for rng in sheet.merged_cells.ranges:
            merged[(rng.min_row, rng.min_col)] = (
                sum(
                    sheet.column_dimensions[get_column_letter(col)].width or 8.43
                    for col in range(rng.min_col, rng.max_col + 1)
                )
                - 2.0
            )
        for row in sheet.iter_rows():
            needed = 0.0
            for cell in row:
                if not isinstance(cell.value, str) or not cell.value.strip():
                    continue
                assert cell.alignment.wrap_text, (sheet.title, cell.coordinate)
                if cell.value.startswith("="):
                    continue
                size = cell.font.sz or 10
                needed = max(needed, _lines(cell.value, _usable_width(sheet, cell, merged)) * size * 1.55 + 5)
            height = sheet.row_dimensions[row[0].row].height or 15.0
            assert needed <= height + 0.6, (sheet.title, row[0].row, needed, height)


def _rgb(color) -> str | None:
    raw = getattr(color, "rgb", None)
    return raw[-6:] if raw else None


@pytest.mark.parametrize("key", all_example_keys())
def test_every_formula_cell_is_highlighted_as_output(key: str) -> None:
    """Every formula/answer cell, on any sheet, must jump out visually."""
    workbook = load_workbook(example_path(key))
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    assert _rgb(cell.fill.fgColor) == "DDEBF7", (key, ws.title, cell.coordinate)
                    assert cell.font and cell.font.bold, (key, ws.title, cell.coordinate)
                    assert cell.border and cell.border.left and cell.border.left.style == "medium"


@pytest.mark.parametrize("key", VBA_KEYS)
def test_vba_output_sheet_tab_is_colored(key: str) -> None:
    """When the output lands in a new sheet, that sheet tab is highlighted blue."""
    wb = load_workbook(example_path(key))
    assert _rgb(wb["结果预览"].sheet_properties.tabColor) == "2E75B6"
    assert _rgb(wb["案例数据"].sheet_properties.tabColor) == "C55A11"
    assert _rgb(wb["怎么用"].sheet_properties.tabColor) == "7030A0"
    preview = wb["结果预览"]
    assert any(isinstance(c.value, str) and c.value.startswith("▸") for row in preview.iter_rows() for c in row)


def test_unknown_key_has_no_example() -> None:
    assert not has_example("NO_SUCH_FORMULA")
    assert example_path("NO_SUCH_FORMULA") is None
    with pytest.raises(FileNotFoundError):
        save_example("NO_SUCH_FORMULA", Path("unused.xlsx"))


def test_save_example_normalises_suffix(tmp_path: Path) -> None:
    target = save_example("SUM", tmp_path / "我的示例")
    assert target.name == "我的示例.xlsx"
    assert target.is_file()
    assert target.stat().st_size == example_path("SUM").stat().st_size


def test_save_example_overwrites(tmp_path: Path) -> None:
    target = tmp_path / "copy.xlsx"
    target.write_bytes(b"stale")
    save_example("IF", target)
    assert target.read_bytes()[:2] == b"PK"


def test_preview_example_opens_it_read_only(monkeypatch: pytest.MonkeyPatch) -> None:
    seen: list[Path] = []
    shelled: list[str] = []
    monkeypatch.setattr(
        "mkr.examples._open_example_read_only", lambda p: seen.append(p) or True
    )
    monkeypatch.setattr("mkr.examples.os.startfile", shelled.append, raising=False)
    path = preview_example("VLOOKUP")
    assert seen == [path]
    assert shelled == []


def test_preview_example_falls_back_to_the_shell(monkeypatch: pytest.MonkeyPatch) -> None:
    shelled: list[str] = []
    monkeypatch.setattr("mkr.examples._open_example_read_only", lambda p: False)
    monkeypatch.setattr("mkr.examples.os.startfile", shelled.append, raising=False)
    path = preview_example("VLOOKUP")
    assert shelled == [str(path)]


class _FakeBooks:
    def __init__(self, open_books=()):
        self.open_books = list(open_books)
        self.opened: list[tuple[str, bool]] = []

    def __iter__(self):
        return iter(self.open_books)

    def Open(self, path, update_links=0, read_only=False):  # noqa: N803
        self.opened.append((path, read_only))
        return object()


class _FakeExcel:
    def __init__(self, books):
        self.Workbooks = books
        self.Visible = False


def _fake_win32(monkeypatch: pytest.MonkeyPatch, app) -> None:
    import sys
    import types

    package = types.ModuleType("win32com")
    client = types.ModuleType("win32com.client")
    client.GetActiveObject = lambda name: app
    client.DispatchEx = lambda name: app
    package.client = client
    monkeypatch.setitem(sys.modules, "win32com", package)
    monkeypatch.setitem(sys.modules, "win32com.client", client)


def test_read_only_helper_asks_excel_for_read_only(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from mkr.examples import _open_example_read_only

    books = _FakeBooks()
    _fake_win32(monkeypatch, _FakeExcel(books))
    path = example_path("VLOOKUP")
    assert _open_example_read_only(path) is True
    assert books.opened == [(str(path), True)]


def test_read_only_helper_replaces_a_writable_copy(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from mkr.examples import _open_example_read_only

    class _OpenBook:
        FullName = str(example_path("VLOOKUP"))
        ReadOnly = False
        closed: list[bool] = []

        def Close(self, SaveChanges=True):  # noqa: N803 - COM argument name
            self.closed.append(SaveChanges)

    live = _OpenBook()
    books = _FakeBooks([live])
    _fake_win32(monkeypatch, _FakeExcel(books))
    assert _open_example_read_only(example_path("VLOOKUP")) is True
    assert live.closed == [False]
    assert books.opened == [(str(example_path("VLOOKUP")), True)]
