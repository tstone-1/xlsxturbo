"""Tests for images placed in a cell, the sheet background and two workbook settings.

An image with ``place_in_cell`` is the value of its cell: the file stores an
error cell that points at a rich value, which Excel shows as the picture.
"""

from __future__ import annotations

import base64
import re
import zipfile
from pathlib import Path
from typing import Any

import pandas as pd
import pytest
import xlsxturbo
from openpyxl import load_workbook

from tests.helpers import TINY_PNG_B64

PNG = base64.b64decode(TINY_PNG_B64)
# The same picture as another file: a PNG reader ignores bytes after the end chunk.
OTHER_PNG = PNG + b"\x00"
SHEET = "xl/worksheets/sheet1.xml"
WORKBOOK = "xl/workbook.xml"
RICH_VALUES = "xl/richData/rdrichvalue.xml"


def _frame() -> pd.DataFrame:
    """Two columns and three rows."""
    return pd.DataFrame({"Name": ["a", "b", "c"], "Score": [1, 2, 3]})


def _part(path: Path, member: str) -> str:
    """One package part as text."""
    with zipfile.ZipFile(path) as package:
        return package.read(member).decode()


def _members(path: Path) -> list[str]:
    """The names of the package parts."""
    with zipfile.ZipFile(path) as package:
        return package.namelist()


def _write(path: Path, **options: Any) -> Path:
    """Write the frame with ``options``."""
    xlsxturbo.df_to_xlsx(_frame(), path, **options)
    return path


def _in_cell(**options: Any) -> dict[str, Any]:
    """The options of an image placed in its cell."""
    return {"data": PNG, "place_in_cell": True, **options}


class TestPlaceInCell:
    """The image is the cell's value and not a drawing."""

    def test_the_cell_holds_the_image(self, tmp_path: Path) -> None:
        """An error cell with a value-metadata index, and no drawing part."""
        path = _write(tmp_path / "in.xlsx", images={"D2": _in_cell()})
        assert re.search(r'<c r="D2" t="e" vm="1"><v>#VALUE!</v></c>', _part(path, SHEET))
        names = _members(path)
        assert RICH_VALUES in names
        assert not any(name.startswith("xl/drawings/") for name in names)

    def test_a_path_works_like_bytes(self, tmp_path: Path) -> None:
        """The file named by 'path' ends up in the package."""
        source = tmp_path / "logo.png"
        source.write_bytes(PNG)
        path = _write(tmp_path / "in.xlsx", images={"D2": {"path": str(source), "place_in_cell": True}})
        with zipfile.ZipFile(path) as package:
            assert package.read("xl/media/image1.png") == PNG

    def test_false_floats(self, tmp_path: Path) -> None:
        """False is the same as leaving the key out."""
        path = _write(tmp_path / "f.xlsx", images={"D2": _in_cell(place_in_cell=False)})
        assert "xl/drawings/drawing1.xml" in _members(path)
        assert RICH_VALUES not in _members(path)

    def test_it_replaces_the_value_of_a_data_cell(self, tmp_path: Path) -> None:
        """A cell of the frame shows the image instead of its value."""
        path = _write(tmp_path / "in.xlsx", images={"B2": _in_cell()})
        assert '<c r="B2" t="e" vm="1">' in _part(path, SHEET)

    def test_format_reaches_the_cell(self, tmp_path: Path) -> None:
        """The cell takes the format; without one it keeps the default."""
        path = _write(tmp_path / "in.xlsx", images={"D2": _in_cell(format={"align_horizontal": "center"})})
        assert re.search(r'<c r="D2" s="\d+" t="e" vm="1">', _part(path, SHEET))
        assert 'horizontal="center"' in _part(path, "xl/styles.xml")

    def test_alt_text_and_link(self, tmp_path: Path) -> None:
        """Alt text goes into the rich value, the link into the sheet."""
        path = _write(tmp_path / "in.xlsx", images={"D2": _in_cell(alt_text="Logo", url="https://example.com/")})
        assert "<v>Logo</v>" in _part(path, RICH_VALUES)
        assert '<hyperlink ref="D2"' in _part(path, SHEET)

    @pytest.mark.parametrize(
        "url",
        [
            "file:///C:/data/other.xlsx#Sheet1!A1",
            "https://example.com/page#part",
            "https://example.com/",
            "internal:Sheet1!A1",
        ],
    )
    def test_a_link_is_stored_like_a_cell_link(self, url: str, tmp_path: Path) -> None:
        """The part after '#' is the location and stays out of the target.

        rust_xlsxwriter 0.107.0 keeps it in both for `Image::set_url` (#251), and
        Excel then reads a file named ``other.xlsx#Sheet1!A1`` (2026-12-26).
        """

        def link(path: Path) -> tuple[list[str], list[str]]:
            rels = "xl/worksheets/_rels/sheet1.xml.rels"
            targets = re.findall(r'hyperlink" Target="([^"]*)"', _part(path, rels) if rels in _members(path) else "")
            return targets, re.findall(r'<hyperlink ref="D2"[^>]* location="([^"]*)"', _part(path, SHEET))

        image = _write(tmp_path / "image.xlsx", images={"D2": _in_cell(url=url, tip="Go")})
        cell = _write(tmp_path / "cell.xlsx", hyperlinks=[("D2", url)])
        assert link(image) == link(cell)
        assert link(image) != ([], [])
        assert 'tooltip="Go"' in _part(image, SHEET)
        assert re.search(r'<c r="D2" s="[1-9]\d*" t="e" vm="1">', _part(image, SHEET))
        # The text of the replaced link cell must not stay in the file.
        assert "example.com" not in _part(image, "xl/sharedStrings.xml")

    def test_a_format_stays_beside_a_link(self, tmp_path: Path) -> None:
        """The given format wins over the hyperlink style, as in a cell link."""
        images = {"D2": _in_cell(url="https://example.com/", format={"align_horizontal": "center"})}
        path = _write(tmp_path / "in.xlsx", images=images)
        assert re.search(r'<c r="D2" s="[1-9]\d*" t="e" vm="1">', _part(path, SHEET))
        assert 'horizontal="center"' in _part(path, "xl/styles.xml")
        assert "<u/>" not in _part(path, "xl/styles.xml")

    @pytest.mark.parametrize(("decorative", "flag"), [(True, "6"), (False, "5")])
    def test_decorative_reaches_the_rich_value(self, decorative: bool, flag: str, tmp_path: Path) -> None:
        """Excel stores 6 for a decorative picture and 5 for any other."""
        path = _write(tmp_path / "in.xlsx", images={"D2": _in_cell(decorative=decorative)})
        assert f"<v>0</v><v>{flag}</v></rv>" in _part(path, RICH_VALUES)

    def test_what_readers_see(self, tmp_path: Path) -> None:
        """The docs name both results: the error text and a missing value."""
        path = _write(tmp_path / "in.xlsx", images={"B2": _in_cell()})
        assert load_workbook(path)["Sheet1"]["B2"].value == "#VALUE!"
        assert pd.isna(pd.read_excel(path)["Score"].iloc[0])

    @pytest.mark.parametrize(
        ("key", "value"),
        [
            ("fit_to_cell", "stretch"),
            ("x_offset", 1),
            ("y_offset", 1),
            ("scale_width", 0.5),
            ("scale_height", 0.5),
            ("width", 10),
            ("height", 10),
            ("keep_aspect_ratio", True),
            ("object_movement", "move_and_size"),
        ],
    )
    def test_keys_of_a_floating_image_are_refused(self, key: str, value: Any, tmp_path: Path) -> None:
        """Size, offset and movement mean nothing for a cell value."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"images\['D2'\].*'place_in_cell'.*'{key}'"):
            _write(tmp_path / "bad.xlsx", images={"D2": _in_cell(**{key: value})})

    def test_format_needs_place_in_cell(self, tmp_path: Path) -> None:
        """A floating image has no cell to format."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="'format' needs 'place_in_cell'"):
            _write(tmp_path / "bad.xlsx", images={"D2": {"data": PNG, "format": {"bold": True}}})

    def test_a_bool_is_required(self, tmp_path: Path) -> None:
        """A truthy string is refused and names the cell."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=r"images\['D2'\].*'place_in_cell' must be a bool"):
            _write(tmp_path / "bad.xlsx", images={"D2": _in_cell(place_in_cell="yes")})

    def test_a_missing_file_is_named(self, tmp_path: Path) -> None:
        """The message holds the path."""
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"images\['D2'\].*missing\.png"):
            _write(tmp_path / "bad.xlsx", images={"D2": {"path": "missing.png", "place_in_cell": True}})

    def test_a_file_that_is_no_image_is_named(self, tmp_path: Path) -> None:
        """The message holds the path, or says that the bytes are wrong."""
        source = tmp_path / "notes.txt"
        source.write_text("no image")
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"images\['D2'\].*notes\.txt"):
            _write(tmp_path / "bad.xlsx", images={"D2": {"path": str(source), "place_in_cell": True}})
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"images\['D2'\].*from 'data'"):
            _write(tmp_path / "bad.xlsx", images={"D2": _in_cell(data=b"no image")})


class TestCellWriteRules:
    """The checks for options that write cells know the image."""

    def test_a_table_header_is_refused(self, tmp_path: Path) -> None:
        """A table needs text in its header; a floating image over it is fine."""
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"images\['A1'\].*header"):
            _write(tmp_path / "bad.xlsx", table_style="Medium2", images={"A1": _in_cell()})
        _write(tmp_path / "ok.xlsx", table_style="Medium2", images={"A1": {"data": PNG}})

    def test_a_table_total_row_is_refused(self, tmp_path: Path) -> None:
        """Excel reports a table whose total cell is overwritten."""
        options: dict[str, Any] = {"table_style": "Medium2", "table_options": {"total_row": True}}
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"images\['B5'\]"):
            _write(tmp_path / "bad.xlsx", images={"B5": _in_cell()}, **options)
        _write(tmp_path / "ok.xlsx", images={"B5": {"data": PNG}}, **options)

    def test_an_array_range_is_refused(self, tmp_path: Path) -> None:
        """An array output cell cannot be replaced."""
        arrays = {"D2:D4": "=B2:B4*2"}
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"array_formulas.*overlaps images\['D3'\]"):
            _write(tmp_path / "bad.xlsx", images={"D3": _in_cell()}, array_formulas=arrays)
        _write(tmp_path / "ok.xlsx", images={"D3": {"data": PNG}}, array_formulas=arrays)

    def test_a_format_without_value_is_refused(self, tmp_path: Path) -> None:
        """The image has its own place for a format."""
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"images\['D2'\] writes"):
            _write(tmp_path / "bad.xlsx", images={"D2": _in_cell()}, cells={"D2": {"format": {"bold": True}}})


class TestOneRecordPerImage:
    """The file stores an image once, with one alt text and one decorative flag."""

    def test_the_same_image_twice(self, tmp_path: Path) -> None:
        """Equal settings share the record."""
        same = {"D2": _in_cell(alt_text="Logo"), "D3": _in_cell(alt_text="Logo")}
        path = _write(tmp_path / "in.xlsx", images=same)
        assert _part(path, RICH_VALUES).count("<rv ") == 1
        assert _part(path, SHEET).count('vm="1"') == 2

    @pytest.mark.parametrize("second", [{"alt_text": "Other"}, {}, {"alt_text": "Logo", "decorative": True}])
    def test_different_settings_are_refused(self, second: dict[str, Any], tmp_path: Path) -> None:
        """The writer would drop the second text without a message."""
        images = {"D2": _in_cell(alt_text="Logo"), "D3": _in_cell(**second)}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"images\['D3'\]: images\['D2'\].*same image"):
            _write(tmp_path / "bad.xlsx", images=images)

    def test_also_across_sheets(self, tmp_path: Path) -> None:
        """The record belongs to the workbook, so the check does too."""
        first: Any = {"images": {"D2": _in_cell(alt_text="Logo")}}
        second: Any = {"images": {"D2": _in_cell(alt_text="Other")}}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"sheet 'B'.*\(sheet 'A'\)"):
            xlsxturbo.dfs_to_xlsx([(_frame(), "A", first), (_frame(), "B", second)], tmp_path / "bad.xlsx")

    def test_two_images_keep_their_texts(self, tmp_path: Path) -> None:
        """Different files have a record each."""
        images = {"D2": _in_cell(alt_text="Logo"), "D3": _in_cell(data=OTHER_PNG, alt_text="Other")}
        xml = _part(_write(tmp_path / "in.xlsx", images=images), RICH_VALUES)
        assert "<v>Logo</v>" in xml
        assert "<v>Other</v>" in xml


class TestSomeImagesWithoutAltText:
    """Excel refuses a workbook in which only some rich values have the declared text.

    rust_xlsxwriter 0.107.0 writes such a file (#249), so an image without alt text gets
    a space beside one that has a text. Checked in Excel on 2026-12-26.
    """

    @staticmethod
    def _values_per_image(path: Path) -> list[int]:
        """How many values each stored image has."""
        return [record.count("<v>") for record in re.findall(r"<rv .*?</rv>", _part(path, RICH_VALUES))]

    @pytest.mark.parametrize("without", [{}, {"alt_text": ""}, {"alt_text": None}])
    @pytest.mark.parametrize("text_on_first", [True, False])
    def test_every_image_has_the_declared_values(
        self, text_on_first: bool, without: dict[str, Any], tmp_path: Path
    ) -> None:
        """Neither the order of the images nor the way to give no text matters."""
        first, second = ({"alt_text": "Logo"}, without) if text_on_first else (without, {"alt_text": "Logo"})
        images = {"D2": _in_cell(**first), "D3": _in_cell(data=OTHER_PNG, **second)}
        path = _write(tmp_path / "in.xlsx", images=images)
        assert self._values_per_image(path) == [3, 3]
        assert 'n="Text"' in _part(path, "xl/richData/rdrichvaluestructure.xml")

    def test_also_across_sheets(self, tmp_path: Path) -> None:
        """The text is declared for the workbook."""
        first: Any = {"images": {"D2": _in_cell()}}
        second: Any = {"images": {"D2": _in_cell(data=OTHER_PNG, alt_text="Logo")}}
        path = tmp_path / "in.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A", first), (_frame(), "B", second)], path)
        assert self._values_per_image(path) == [3, 3]

    @pytest.mark.parametrize("floating", [{}, {"alt_text": "Floats"}])
    def test_no_placeholder_without_need(self, floating: dict[str, Any], tmp_path: Path) -> None:
        """Without any text in a cell image none is written; a floating image does not count."""
        images = {"D2": _in_cell(), "D3": _in_cell(data=OTHER_PNG), "F2": {"data": PNG, **floating}}
        path = _write(tmp_path / "in.xlsx", images=images)
        assert self._values_per_image(path) == [2, 2]


class TestBackgroundImage:
    """The `background_image` key of `sheet_view`."""

    @pytest.mark.parametrize("constant_memory", [False, True])
    def test_path_and_bytes(self, constant_memory: bool, tmp_path: Path) -> None:
        """Both sources put the file into the package and refer to it."""
        source = tmp_path / "paper.png"
        source.write_bytes(PNG)
        for image in (PNG, bytearray(PNG), str(source)):
            path = _write(
                tmp_path / "bg.xlsx", sheet_view={"background_image": image}, constant_memory=constant_memory
            )
            assert '<picture r:id="rId1"/>' in _part(path, SHEET)
            assert "relationships/image" in _part(path, "xl/worksheets/_rels/sheet1.xml.rels")
            with zipfile.ZipFile(path) as package:
                assert package.read("xl/media/image1.png") == PNG

    def test_wrong_values_are_refused(self, tmp_path: Path) -> None:
        """Wrong type, missing file and a file that is no image."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="'background_image' must be an image path"):
            _write(tmp_path / "bad.xlsx", sheet_view={"background_image": 5})
        for bad in ("missing.png", b"no image"):
            with pytest.raises(xlsxturbo.XlsxTurboError, match="sheet_view: 'background_image'"):
                _write(tmp_path / "bad.xlsx", sheet_view={"background_image": bad})


@pytest.mark.parametrize("constant_memory", [False, True])
@pytest.mark.parametrize("multi", [False, True])
class TestWorkbookSettings:
    """`calculation_mode` and `tab_ratio`, on both entry points."""

    def _workbook(self, path: Path, multi: bool, **options: Any) -> str:
        if multi:
            xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], path, **options)
        else:
            xlsxturbo.df_to_xlsx(_frame(), path, **options)
        return _part(path, WORKBOOK)

    @pytest.mark.parametrize(
        ("mode", "written"),
        [
            ("automatic", '<calcPr calcId="124519" fullCalcOnLoad="1"/>'),
            (None, '<calcPr calcId="124519" fullCalcOnLoad="1"/>'),
            ("manual", '<calcPr calcId="124519" calcMode="manual" calcOnSave="0"/>'),
            ("automatic_except_data_tables", '<calcPr calcId="124519" calcMode="autoNoTable" fullCalcOnLoad="1"/>'),
        ],
    )
    def test_calculation_mode(
        self, mode: str | None, written: str, multi: bool, constant_memory: bool, tmp_path: Path
    ) -> None:
        """Each name writes its calcPr element."""
        xml = self._workbook(tmp_path / "c.xlsx", multi, calculation_mode=mode, constant_memory=constant_memory)
        assert written in xml

    @pytest.mark.parametrize(("ratio", "written"), [(0, 'tabRatio="0"'), (100, 'tabRatio="1000"'), (60, None)])
    def test_tab_ratio(
        self, ratio: int, written: str | None, multi: bool, constant_memory: bool, tmp_path: Path
    ) -> None:
        """Both limits are written; Excel's default writes nothing."""
        xml = self._workbook(tmp_path / "t.xlsx", multi, tab_ratio=ratio, constant_memory=constant_memory)
        assert written in xml if written else "tabRatio" not in xml

    @pytest.mark.parametrize(
        ("options", "error", "message"),
        [
            ({"calculation_mode": "Manual"}, xlsxturbo.ConfigurationError, "got 'Manual'"),
            ({"calculation_mode": 1}, xlsxturbo.ConfigurationTypeError, "must be a string, got int"),
            ({"tab_ratio": 101}, xlsxturbo.ConfigurationError, "between 0 and 100, got 101"),
            ({"tab_ratio": -1}, xlsxturbo.ConfigurationError, "between 0 and 100, got -1"),
            ({"tab_ratio": True}, xlsxturbo.ConfigurationTypeError, "must be an integer, got bool"),
        ],
    )
    def test_refused(
        self,
        options: dict[str, Any],
        error: type[Exception],
        message: str,
        multi: bool,
        constant_memory: bool,
        tmp_path: Path,
    ) -> None:
        """A bad value names the option."""
        with pytest.raises(error, match=f"{next(iter(options))}.*{message}"):
            self._workbook(tmp_path / "bad.xlsx", multi, constant_memory=constant_memory, **options)
