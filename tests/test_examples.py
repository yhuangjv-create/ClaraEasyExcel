"""The bundled example workbooks must stay complete, green-free and copyable."""
from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import load_workbook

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

EXPECTED_COUNT = 69

FORMULA_KEYS = [key for key in all_example_keys() if key in set(all_formula_names())]
VBA_KEYS = [key for key in all_example_keys() if key in set(all_template_names())]
VBA_SHEETS = ["案例数据", "结果预览", "怎么用"]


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
    on_disk = {p.stem for p in EXAMPLE_DIR.glob("*.xlsx")}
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
    assert workbook.sheetnames == VBA_SHEETS
    guide = workbook["怎么用"]
    assert "参数" in str(guide["A6"].value)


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


def test_preview_example_uses_shell(monkeypatch: pytest.MonkeyPatch) -> None:
    opened: list[str] = []
    monkeypatch.setattr("mkr.examples.os.startfile", opened.append, raising=False)
    path = preview_example("VLOOKUP")
    assert opened == [str(path)]
