"""Tests for ``theme`` and ``default_font``, and for the widths ``autofit`` writes.

Both are workbook-level options of both entry points. The font has to reach every
cell format, because Excel takes a formatted cell's font from its own format and
never from the default one.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from collections import UserDict
from typing import TYPE_CHECKING, Any

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import TIMESTAMPED_PART, active_ws, load_workbook

if TYPE_CHECKING:
    from pathlib import Path

    from openpyxl.worksheet.worksheet import Worksheet

ARIAL = {"name": "Arial", "size": 10}


def _frame() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Name": ["East", "West"],
            "Amount": [1234567890, 5],
            "Day": [dt.date(2026, 1, 1), dt.date(2026, 1, 2)],
            "Time": [dt.datetime(2026, 1, 1, 2, 3, 4), dt.datetime(2026, 1, 1)],
        }
    )


def _write(path: Path, *, many: bool = False, **options: Any) -> Worksheet:
    if many:
        xlsxturbo.dfs_to_xlsx([(_frame(), "Data")], path, **options)
    else:
        xlsxturbo.df_to_xlsx(_frame(), path, sheet_name="Data", **options)
    return active_ws(load_workbook(path))


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as zf:
        return {name: zf.read(name) for name in zf.namelist() if name != TIMESTAMPED_PART}


def _pixels(path: Path, digit: int = 7) -> dict[int, int]:
    """Column number -> width in pixels, for a font whose digits are ``digit`` wide."""
    xml = _parts(path)["xl/worksheets/sheet1.xml"].decode()
    widths: dict[int, int] = {}
    for first, last, width in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', xml):
        for column in range(int(first), int(last) + 1):
            widths[column] = round(float(width) * digit)
    return widths


def _font(sheet: Worksheet, cell: str) -> tuple[str | None, float | None]:
    font = sheet[cell].font
    return font.name, font.sz


ALL_FORMATS: dict[str, Any] = {
    "header_format": {"bold": True},
    "column_formats": {"Amount": {"num_format": "#,##0"}},
    "merged_ranges": [("F1:G1", "plain"), ("F2:G2", "own format", {"bold": True})],
    "hyperlinks": [("F3", "https://example.com"), ("F4", "https://example.com", "text")],
    "checkboxes": {"F6": True, "F7": {"checked": True, "format": {"bg_color": "#EEEEEE"}}},
    "cells": {
        "F8": "plain",
        "F9": {"value": 1, "format": {"italic": True}},
        "F10": dt.date(2026, 1, 1),
        "A3": {"format": {"italic": True}},
    },
}
CELLS = ("A1", "A2", "A3", "B2", "C2", "D2", "F1", "F2", "F3", "F4", "F6", "F7", "F8", "F9", "F10")


class TestDefaultFont:
    """The font reaches every cell that sets none."""

    @pytest.mark.parametrize("many", [False, True])
    def test_every_cell_has_the_font(self, tmp_path: Path, many: bool) -> None:
        """Header, data, dates, merged cells, links, checkboxes and `cells`."""
        sheet = _write(tmp_path / "o.xlsx", many=many, default_font=ARIAL, **ALL_FORMATS)
        assert {cell: _font(sheet, cell) for cell in CELLS} == dict.fromkeys(CELLS, ("Arial", 10))
        assert sheet["A1"].font.b
        assert sheet["C2"].number_format == "yyyy-mm-dd"
        assert sheet["F3"].font.u == "single"

    def test_constant_memory(self, tmp_path: Path) -> None:
        """The font is set before the first row, so streamed rows carry it."""
        sheet = _write(tmp_path / "o.xlsx", default_font=ARIAL, constant_memory=True, header_format={"bold": True})
        assert {_font(sheet, cell) for cell in ("A1", "A2", "B2", "C2", "D2")} == {("Arial", 10)}

    def test_the_font_of_a_format_wins(self, tmp_path: Path) -> None:
        """Each key on its own, and also when it names the writer's own default."""
        sheet = _write(
            tmp_path / "o.xlsx",
            default_font=ARIAL,
            header_format={"font_name": "Calibri"},
            column_formats={"Name": {"font_size": 11}, "Day": {"font_name": "Calibri", "font_size": 11}},
        )
        assert _font(sheet, "A1") == ("Calibri", 10)
        assert _font(sheet, "A2") == ("Arial", 11)
        assert _font(sheet, "C2") == ("Calibri", 11)

    def test_one_key_keeps_the_other_default(self, tmp_path: Path) -> None:
        """A missing key is Calibri or 11."""
        assert _font(_write(tmp_path / "a.xlsx", default_font={"size": 9}), "A2") == ("Calibri", 9)
        assert _font(_write(tmp_path / "b.xlsx", default_font={"name": "Arial", "size": None}), "A2") == ("Arial", 11)

    @pytest.mark.parametrize("many", [False, True])
    def test_the_total_row_of_a_table(self, tmp_path: Path, many: bool) -> None:
        """A label, sums, a count and a formula column; a sum keeps its column's format."""
        columns = {
            "Name": {"total_label": "Total"},
            "Amount": {"total_function": "sum"},
            "Day": {"total_function": "max"},
            "Time": {"total_function": "count"},
            "Twice": {"total_function": "sum"},
        }
        for look, font in (({"default_font": ARIAL}, ("Arial", 10)), ({"theme": "office_2023"}, ("Aptos Narrow", 11))):
            sheet = _write(
                tmp_path / "o.xlsx",
                many=many,
                table_style="Medium2",
                table_options={"total_row": True, "columns": columns},
                formula_columns={"Twice": {"formula": "=B{row}*2", "in_table": True}},
                column_formats={"Amount": {"num_format": "#,##0", "bold": True}},
                **look,
            )
            cells = ("A4", "B4", "C4", "D4", "E4", "E3")
            assert {cell: _font(sheet, cell) for cell in cells} == dict.fromkeys(cells, font)
            assert sheet["B4"].font.b
            assert sheet["B4"].number_format == "#,##0"
            assert sheet["C4"].number_format == "yyyy-mm-dd"

    def test_the_writers_default_on_a_first_run(self, tmp_path: Path) -> None:
        """An explicit size 11 is written although it is the writer's own default."""
        path = tmp_path / "o.xlsx"
        _write(path, default_font={"size": 20}, rich_text={"F1": [("small", {"font_size": 11}), " end"]})
        sizes = re.findall(rb'<sz val="([^"]*)"', _parts(path)["xl/sharedStrings.xml"])
        assert sizes == [b"11", b"20"]

    def test_rich_text_runs(self, tmp_path: Path) -> None:
        """Runs with a format of their own and runs without one."""
        path = tmp_path / "o.xlsx"
        _write(path, default_font=ARIAL, rich_text={"F1": ["plain ", ("bold", {"bold": True}), " end"]})
        sheet = active_ws(load_workbook(path, rich_text=True))
        cell = sheet["F1"]
        # A plain run inherits the cell font. The writer may omit the first run's rPr.
        runs = []
        for run in cell.value:
            if isinstance(run, str):
                runs.append((run, cell.font.name, cell.font.sz, bool(cell.font.b)))
            else:
                runs.append((run.text, run.font.rFont, run.font.sz, bool(run.font.b)))
        assert runs == [("plain ", "Arial", 10, False), ("bold", "Arial", 10, True), (" end", "Arial", 10, False)]

    def test_a_link_on_an_image_in_a_cell(self, tmp_path: Path) -> None:
        """The cell of the image is a link, and its style names the font."""
        path = tmp_path / "o.xlsx"
        image = {"data": _png(), "place_in_cell": True, "url": "https://example.com"}
        _write(path, default_font=ARIAL, images={"F1": image})
        assert b'val="Calibri"' not in _parts(path)["xl/styles.xml"]

    def test_a_conditional_format_carries_no_font(self, tmp_path: Path) -> None:
        """Excel does not take a font name or size there."""
        path = tmp_path / "o.xlsx"
        rule = {"type": "cell", "criteria": ">", "value": 5, "format": {"bold": True}}
        _write(path, default_font=ARIAL, conditional_formats={"Amount": rule})
        dxfs = _parts(path)["xl/styles.xml"].split(b"<dxfs")[1]
        assert b"Arial" not in dxfs
        assert b"<b/>" in dxfs

    def test_a_mapping_is_accepted(self, tmp_path: Path) -> None:
        """Any mapping works, as for the other dict options."""
        sheet = _write(tmp_path / "o.xlsx", default_font=UserDict(ARIAL))
        assert _font(sheet, "A1") == ("Arial", 10)

    def test_objects_are_placed_with_the_size_of_the_cells(self, tmp_path: Path) -> None:
        """A text box of 300 x 200 pixels ends where Excel's cells of that font put it.

        Arial 11 has columns of 72 and rows of 19 pixels: 4 x 72 + 12 and 10 x 19 + 10.
        """
        path = tmp_path / "o.xlsx"
        box: Any = {"text": "box", "width": 300, "height": 200}
        xlsxturbo.df_to_xlsx(_frame(), path, default_font={"name": "Arial"}, textboxes={"A1": box})
        end = _parts(path)["xl/drawings/drawing1.xml"].decode().split("<xdr:to>")[1]
        numbers = re.findall(r">(\d+)</xdr:", end)[:4]
        assert numbers == ["4", str(12 * 9525), "10", str(10 * 9525)]

    @pytest.mark.parametrize(
        ("name", "size", "column"),
        [("Calibri", 11, 64), ("Calibri", 14, 88), ("Calibri", 20, 128), ("Arial", 20, 136)],
    )
    def test_a_text_box_keeps_its_width(self, tmp_path: Path, name: str, size: int, column: int) -> None:
        """The default column widths Excel shows, measured with Excel 16.0 on 2026-12-29."""
        path = tmp_path / "o.xlsx"
        box: Any = {"text": "box", "width": 300, "height": 150}
        xlsxturbo.df_to_xlsx(_frame(), path, default_font={"name": name, "size": size}, textboxes={"A1": box})
        end = _parts(path)["xl/drawings/drawing1.xml"].decode().split("<xdr:to>")[1]
        column_and_offset = [int(n) for n in re.findall(r">([0-9]+)</xdr:", end)[:2]]
        assert column_and_offset == [300 // column, 300 % column * 9525]

    @pytest.mark.parametrize(
        ("value", "error", "message"),
        [
            ({}, xlsxturbo.ConfigurationError, "needs 'name', 'size' or both"),
            ({"name": None}, xlsxturbo.ConfigurationError, "needs 'name', 'size' or both"),
            ({"font": "Arial"}, xlsxturbo.ConfigurationError, "unknown"),
            ({"name": 5}, TypeError, "'name' must be a string"),
            ({"name": " "}, xlsxturbo.ConfigurationError, "1 to 31 characters"),
            ({"name": "x" * 32}, xlsxturbo.ConfigurationError, "1 to 31 characters"),
            ({"size": "10"}, TypeError, "'size' must be a number"),
            ({"size": True}, TypeError, "'size' must be a number"),
            ({"size": 0.5}, xlsxturbo.ConfigurationError, "from 1 to 409"),
            ({"size": 409.5}, xlsxturbo.ConfigurationError, "from 1 to 409"),
            ({"size": float("nan")}, xlsxturbo.ConfigurationError, "from 1 to 409"),
            ("Arial", TypeError, "default_font"),
        ],
    )
    def test_refusals(self, tmp_path: Path, value: Any, error: type[Exception], message: str) -> None:
        """Wrong values are refused with the name of the option, and write no file."""
        path = tmp_path / "o.xlsx"
        with pytest.raises(error, match=message) as caught:
            _write(path, default_font=value)
        assert "default_font" in str(caught.value)
        assert not path.exists()

    @pytest.mark.parametrize("font", [{"name": "x" * 31}, {"size": 1}, {"size": 409}, {"size": 10.5}])
    def test_the_limits_are_accepted(self, tmp_path: Path, font: Any) -> None:
        """Both ends of each range work, for a font without measurements too."""
        assert _font(_write(tmp_path / "o.xlsx", default_font=font), "A2") == (
            font.get("name", "Calibri"),
            font.get("size", 11),
        )


class TestTheme:
    """``theme`` sets the theme part and the font that belongs to it."""

    @pytest.mark.parametrize("many", [False, True])
    def test_office_2023(self, tmp_path: Path, many: bool) -> None:
        """Every font of the workbook is the theme's body font."""
        path = tmp_path / "o.xlsx"
        sheet = _write(path, many=many, theme="office_2023", **ALL_FORMATS)
        assert {_font(sheet, cell) for cell in CELLS} == {("Aptos Narrow", 11)}
        # The writer names the font of a link without tying it to the theme.
        links = {"F3", "F4"}
        assert {sheet[cell].font.scheme for cell in CELLS if cell not in links} == {"minor"}
        parts = _parts(path)
        assert b"Aptos Narrow" in parts["xl/theme/theme1.xml"]
        assert b'val="Calibri"' not in parts["xl/styles.xml"]

    def test_with_a_default_font(self, tmp_path: Path) -> None:
        """The theme's colours stay; a name leaves the theme font, a size does not."""
        path = tmp_path / "a.xlsx"
        sheet = _write(path, theme="office_2023", default_font=ARIAL)
        assert _font(sheet, "A1") == _font(sheet, "C2") == ("Arial", 10)
        assert sheet["C2"].font.scheme is None
        assert b"Aptos Narrow" in _parts(path)["xl/theme/theme1.xml"]
        sized = _write(tmp_path / "b.xlsx", theme="office_2023", default_font={"size": 10})
        assert _font(sized, "C2") == ("Aptos Narrow", 10)
        assert sized["C2"].font.scheme == "minor"

    def test_none_changes_nothing(self, tmp_path: Path) -> None:
        """`None` for both is the same file as leaving them out."""
        _write(tmp_path / "a.xlsx", autofit=True, **ALL_FORMATS)
        _write(tmp_path / "b.xlsx", autofit=True, theme=None, default_font=None, **ALL_FORMATS)
        assert _parts(tmp_path / "a.xlsx") == _parts(tmp_path / "b.xlsx")

    @pytest.mark.parametrize(("value", "error"), [("office", ValueError), ("", ValueError), (2023, TypeError)])
    def test_refusals(self, tmp_path: Path, value: Any, error: type[Exception]) -> None:
        """Only the one name is a theme."""
        with pytest.raises(error, match="theme"):
            _write(tmp_path / "o.xlsx", theme=value)

    def test_both_are_workbook_wide(self, tmp_path: Path) -> None:
        """One sheet cannot have a theme or a default font of its own."""
        for options in ({"theme": "office_2023"}, {"default_font": ARIAL}):
            with pytest.raises(xlsxturbo.ConfigurationError, match=next(iter(options))):
                xlsxturbo.dfs_to_xlsx([(_frame(), "Data", options)], tmp_path / "o.xlsx")  # type: ignore[list-item]


class TestAutofit:
    """The plain autofit measures dates as Excel shows them, and in the default font."""

    def test_dates_fit(self, tmp_path: Path) -> None:
        """The width was that of the serial number, and Excel showed `#####`."""
        path = tmp_path / "o.xlsx"
        frame = pd.DataFrame({"D": [dt.date(2026, 1, 1)], "T": [dt.datetime(2026, 1, 1)], "N": [46023]})
        xlsxturbo.df_to_xlsx(frame, path, autofit=True)
        # 68, 128 and 5 x 7 pixels of content, and Excel's margin of 7.
        assert _pixels(path) == {1: 75, 2: 135, 3: 42}

    @pytest.mark.parametrize(
        ("font", "digit", "margin"),
        [
            ({"name": "Arial"}, 8, 7),
            ({"name": "Courier New", "size": 10}, 8, 7),
            ({"size": 9}, 6, 7),
            ({"name": "Arial", "size": 14}, 11, 9),
            ({"size": 14}, 10, 9),
            ({"size": 20}, 14, 11),
        ],
    )
    def test_numbers_fit_in_the_default_font(self, tmp_path: Path, font: Any, digit: int, margin: int) -> None:
        """Ten digits have ten digits' room, and the margin Excel gives that font."""
        path = tmp_path / "o.xlsx"
        frame = pd.DataFrame({"N": [1234567890]})
        xlsxturbo.df_to_xlsx(frame, path, autofit=True, default_font=font)
        assert _pixels(path, digit) == {1: 10 * digit + margin}

    def test_booleans_fit_in_the_default_font(self, tmp_path: Path) -> None:
        """Excel shows `####` for a cut `FALSE`, and needs 53 pixels in Arial 11."""
        path = tmp_path / "o.xlsx"
        frame = pd.DataFrame({"0": [False], "1": [True]})
        xlsxturbo.df_to_xlsx(frame, path, autofit=True)
        assert _pixels(path) == {1: 36 + 7, 2: 31 + 7}
        xlsxturbo.df_to_xlsx(frame, path, autofit=True, default_font={"name": "Arial"})
        assert _pixels(path, 8) == {1: 59, 2: 52}
        xlsxturbo.df_to_xlsx(frame, path, autofit=True, default_font={"name": "Courier New", "size": 10})
        assert _pixels(path, 8) == {1: 5 * 8 + 7, 2: 4 * 8 + 7}

    def test_a_monospaced_font_counts_characters(self, tmp_path: Path) -> None:
        """Narrow letters take as much room as a digit."""
        path = tmp_path / "o.xlsx"
        frame = pd.DataFrame({"illicit little": [1]})
        xlsxturbo.df_to_xlsx(frame, path, autofit=True, default_font={"name": "Consolas", "size": 10})
        assert _pixels(path) == {1: 14 * 7 + 7}

    @pytest.mark.parametrize("option", [{"table_style": "Medium2"}, {"autofilter": True}])
    def test_filter_buttons_and_formula_columns(self, tmp_path: Path, option: Any) -> None:
        """A button takes 16 pixels; a formula column counts with header and results."""
        path = tmp_path / "o.xlsx"
        frame = pd.DataFrame({"0000": [1]})
        formulas = {
            "00": {"formula": "=1", "results": ["$$$$$$"]},
            "000000": "=1",
        }
        xlsxturbo.df_to_xlsx(frame, path, autofit=True, formula_columns=formulas, **option)
        button = 0 if "table_style" in option else 16
        assert _pixels(path) == {1: 4 * 7 + 16 + 7, 2: 6 * 7 + 7, 3: 6 * 7 + button + 7}

    def test_a_formula_column_without_content_keeps_the_default_width(self, tmp_path: Path) -> None:
        """No header is written, and a result of 0 is what a formula without one holds."""
        path = tmp_path / "o.xlsx"
        formulas = {"000000": "=1", "0000000": {"formula": "=0", "results": [0]}}
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"0": [1]}), path, header=False, autofit=True, formula_columns=formulas
        )
        assert _pixels(path) == {1: 7 + 7}

    def test_a_table_with_a_formula_column_and_a_total(self, tmp_path: Path) -> None:
        """The results of an `in_table` column and the label of the total row count."""
        path = tmp_path / "o.xlsx"
        frame = pd.DataFrame({"0": [1]})
        xlsxturbo.df_to_xlsx(
            frame,
            path,
            autofit=True,
            table_style="Medium2",
            table_options={"total_row": True, "columns": {"0": {"total_label": "00000000"}}},
            formula_columns={"00": {"formula": "=1", "results": ["$$$$$$$"], "in_table": True}},
        )
        assert _pixels(path) == {1: 8 * 7 + 7, 2: 7 * 7 + 7}

    def test_the_widest_frame_of_a_sheet_counts(self, tmp_path: Path) -> None:
        """In either order, and an explicit width still wins."""
        path = tmp_path / "o.xlsx"
        wide, narrow = pd.DataFrame({"000000": [1]}), pd.DataFrame({"0": [1], "00": [1]})
        for first, second in ((wide, narrow), (narrow, wide)):
            entries = [(first, "S"), (second, "S", {"startrow": 5})]
            xlsxturbo.dfs_to_xlsx(entries, path, autofit=True)
            assert _pixels(path) == {1: 6 * 7 + 7, 2: 2 * 7 + 7}
        xlsxturbo.dfs_to_xlsx([(wide, "S")], path, autofit=True, column_widths={0: 20})
        assert _pixels(path) == {1: 20 * 7 + 5}

    def test_the_capped_fit_leaves_room_for_the_button(self, tmp_path: Path) -> None:
        """The button has 16 pixels in any font: 16 / 13 characters of Arial 18."""
        path = tmp_path / "o.xlsx"
        frame = pd.DataFrame({"0" * 20: [1]})
        for size, digit in ((11, 8), (18, 13)):
            font: Any = {"name": "Arial", "size": size}
            xlsxturbo.df_to_xlsx(
                frame, path, autofit=True, autofilter=True, column_widths={"_all": 60}, default_font=font
            )
            padding = 5 if digit == 8 else 9
            assert _pixels(path, digit) == {1: 21 * digit + 16 + padding}


def _png() -> bytes:
    import base64

    from tests.helpers import TINY_PNG_B64

    return base64.b64decode(TINY_PNG_B64)
