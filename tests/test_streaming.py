"""The ``streaming`` option: rows go to the target while the frame is read.

The reference is ``constant_memory``: both keep no rows and write text inline, so
the two archives have to hold the same parts. What is particular to streaming is
the order (everything stored ahead of the rows has to be set before the first
one) and that a failed export cannot take back what it has sent.

rust_xlsxwriter reports a setting that came too late with a line on stderr and
drops it. Every test here therefore also asserts that the process printed nothing.
"""

from __future__ import annotations

import base64
import errno
import io
import sys
import threading
import time
import zipfile
from collections.abc import Callable, Iterator
from datetime import date, datetime
from pathlib import Path
from random import Random
from typing import Any, ClassVar

import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import TIMESTAMPED_PART, TINY_PNG_B64, active_ws, load_workbook

SHEET = "xl/worksheets/sheet1.xml"
Frame = pd.DataFrame | pl.DataFrame
FRAMES: dict[str, Callable[..., Any]] = {"pandas": pd.DataFrame, "polars": pl.DataFrame}


pytestmark = pytest.mark.filterwarnings("error::RuntimeWarning")


@pytest.fixture(autouse=True)
def _nothing_on_stderr(capfd: pytest.CaptureFixture[str]) -> Iterator[None]:
    """Fail a test during which the process wrote to stderr."""
    yield
    assert capfd.readouterr().err == ""


@pytest.fixture(params=sorted(FRAMES))
def make_frame(request: pytest.FixtureRequest) -> Callable[..., Any]:
    """The constructor of a pandas and of a polars frame."""
    return FRAMES[request.param]


def _data(rows: int = 6) -> dict[str, list[object]]:
    """Columns of every kind a cell can hold, blanks included."""
    return {
        "Name": [f"name & <{i}>" if (i + 1) % 4 else None for i in range(rows)],
        "Amount": [i * 1.25 for i in range(rows)],
        "Count": [i - 2 for i in range(rows)],
        "Flag": [i % 2 == 0 for i in range(rows)],
        "Day": [date(2026, 1, 1 + i % 28) for i in range(rows)],
        "At": [datetime(2026, 1, 1 + i % 28, 3, 4, 5) for i in range(rows)],
    }


def _one_sheet(frame: Frame, target: Any, **options: Any) -> None:
    xlsxturbo.df_to_xlsx(frame, target, **options)


def _two_sheets(frame: Frame, target: Any, **options: Any) -> None:
    """Export the frame after a sheet with a few rows."""
    xlsxturbo.dfs_to_xlsx([(frame.head(3), "First"), (frame, "Second")], target, **options)


EXPORTS = [_one_sheet, _two_sheets]


def _parts(archive: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(archive)) as book:
        assert book.testzip() is None
        return {name: book.read(name) for name in book.namelist() if name != TIMESTAMPED_PART}


def _export(call: Callable[..., Any], data: Any, **options: Any) -> tuple[Any, dict[str, bytes]]:
    buffer = io.BytesIO()
    result = call(data, buffer, **options)
    return result, _parts(buffer.getvalue())


def assert_same_as_constant_memory(call: Callable[..., Any], data: Any, **options: Any) -> dict[str, bytes]:
    """Compare the archives of the two modes part by part, and give back the streamed one."""
    expected_result, expected = _export(call, data, constant_memory=True, **options)
    result, streamed = _export(call, data, streaming=True, **options)
    assert result == expected_result
    assert streamed.keys() == expected.keys()
    for name in expected:
        assert streamed[name] == expected[name], name
    return streamed


PNG = base64.b64decode(TINY_PNG_B64)

# Every option that applies without a second pass over the rows, with a text the
# written file has to hold. Without that text a case would pass if both modes
# dropped the option.
CASES: dict[str, tuple[dict[str, Any], str, bytes]] = {
    "plain": ({}, SHEET, b"<sheetData><row"),
    "dimension": ({"startrow": 3}, SHEET, b'<dimension ref="A4:F10"/>'),
    "no header": ({"header": False}, SHEET, b'<dimension ref="A1:F6"/>'),
    "sheet name": ({"sheet_name": "Über & <uns>"}, "xl/workbook.xml", "Über &amp; &lt;uns&gt;".encode()),
    "freeze header": ({"freeze_panes": True}, SHEET, b'ySplit="1"'),
    "freeze cell": ({"freeze_panes": (2, 1)}, SHEET, b'xSplit="1" ySplit="2"'),
    "tab color": ({"tab_color": "#FF0000"}, SHEET, b'<tabColor rgb="FFFF0000"/>'),
    "column widths": ({"column_widths": {0: 30, "_all": 12, 9: 5}}, SHEET, b'max="6" width="12.7'),
    "column groups": ({"column_groups": ["B:C", {"columns": "E:F", "collapsed": True}]}, SHEET, b'outlineLevel="1"'),
    "row groups": ({"row_groups": ["2:3", {"rows": "5:9", "collapsed": True}]}, SHEET, b'collapsed="1"'),
    "autofilter": ({"autofilter": True}, SHEET, b'<autoFilter ref="A1:F7"/>'),
    "filter": ({"autofilter": True, "filters": {"Count": {"criteria": ">", "value": 0}}}, SHEET, b'filterMode="1"'),
    "filter below": (
        {"autofilter": True, "startrow": 2, "filters": {"Flag": [True]}},
        SHEET,
        b'hidden="1"',
    ),
    "header format": ({"header_format": {"bold": True, "bg_color": "#112233"}}, "xl/styles.xml", b"FF112233"),
    "header formats": ({"header_formats": {"Co*": {"italic": True}}}, "xl/styles.xml", b"<i/>"),
    "column formats": ({"column_formats": {"Amount": {"num_format": "0.000"}}}, "xl/styles.xml", b'"0.000"'),
    "page setup": (
        {
            "page_setup": {
                "orientation": "landscape",
                "fit_to_pages": (1, 0),
                "margins": {"left": 0.5},
                "print_area": "A1:C5",
                "repeat_rows": 0,
                "header": "&CReport",
                "print_gridlines": True,
            }
        },
        SHEET,
        b'<pageSetUpPr fitToPage="1"/>',
    ),
    "page breaks": ({"page_setup": {"row_breaks": [3], "column_breaks": [2]}}, SHEET, b"<colBreaks"),
    "header image": ({"page_setup": {"header": "&L&G", "header_images": {"left": PNG}}}, SHEET, b"legacyDrawingHF"),
    "sheet view": (
        {
            "sheet_view": {
                "zoom": 150,
                "show_gridlines": False,
                "show_zeros": False,
                "right_to_left": True,
                "selection": "B2:C3",
                "top_left_cell": "B2",
                "default_row_height": 20,
                "hidden_rows": ["4", "12:13"],
                "hidden_columns": ["C"],
                "summary_rows_below": False,
                "summary_columns_right": False,
            },
            "row_groups": [{"rows": "3:3", "collapsed": True}],
        },
        SHEET,
        b'zoomScale="150"',
    ),
    "unused rows": ({"sheet_view": {"hide_unused_rows": True}}, SHEET, b'zeroHeight="1"'),
    "page break view": ({"sheet_view": {"view": "page_break_preview"}}, SHEET, b"pageBreakPreview"),
    "background": ({"sheet_view": {"background_image": PNG}}, SHEET, b"<picture r:id"),
    "protection": ({"protection": {"password": "abc", "unprotected_ranges": ["B2:B3"]}}, SHEET, b"<protectedRange"),
    "ignore errors": ({"ignore_errors": {"A2:A20": "number_stored_as_text"}}, SHEET, b"<ignoredError"),
    "theme": ({"theme": "office_2023"}, "xl/styles.xml", b"Aptos Narrow"),
    "default font": ({"default_font": {"name": "Arial", "size": 14}}, "xl/styles.xml", b"Arial"),
    "properties": ({"properties": {"title": "T", "custom": {"Rev": 3}}}, "docProps/custom.xml", b"Rev"),
    "defined names": ({"defined_names": {"Total": "Sheet1!$B$2"}}, "xl/workbook.xml", b'name="Total"'),
    "read only": ({"read_only_recommended": True}, "xl/workbook.xml", b"readOnlyRecommended"),
    "calculation": ({"calculation_mode": "manual"}, "xl/workbook.xml", b'calcMode="manual"'),
    "tab ratio": ({"tab_ratio": 80}, "xl/workbook.xml", b'tabRatio="800"'),
    "compression": ({"compression_level": 1}, SHEET, b"<sheetData>"),
    "pivot table": ({"pivot_tables": {"Pivot!A3": {"rows": ["Name"]}}}, "xl/workbook.xml", b'name="Pivot"'),
    "pivot table beside": (
        {"pivot_tables": {"I3": {"rows": ["Name"], "values": ["Amount"]}}},
        "xl/pivotTables/pivotTable1.xml",
        b"<location",
    ),
}
CHART = {"type": "bar", "values_range": "Sheet1!$B$2:$B$3"}
CASES |= {
    "chartsheet": (
        {"chartsheets": {"C": {"chart": CHART}}},
        SHEET,
        b'tabSelected="1"',
    ),
    "chartsheet in front": (
        {"chartsheets": {"C": {"chart": CHART, "position": "first"}}},
        "xl/chartsheets/sheet1.xml",
        b'tabSelected="1"',
    ),
    "active chartsheet": (
        {"chartsheets": {"C": {"chart": CHART, "active": True}}},
        "xl/workbook.xml",
        b'activeTab="1"',
    ),
    "hidden data": (
        {"chartsheets": {"C": {"chart": CHART, "active": True}}, "sheet_view": {"hidden": True}},
        "xl/workbook.xml",
        b'state="hidden"',
    ),
}


class TestSameFileAsConstantMemory:
    """The parts of a streamed archive are those of a constant-memory one."""

    @pytest.mark.parametrize("case", CASES)
    def test_option(self, make_frame: Callable[..., Any], case: str) -> None:
        """Each option that needs no second pass gives the same parts."""
        options, part, wanted = CASES[case]
        streamed = assert_same_as_constant_memory(xlsxturbo.df_to_xlsx, make_frame(_data()), **options)
        assert wanted in streamed[part]

    @pytest.mark.parametrize("rows", [0, 1, 20_000])
    @pytest.mark.parametrize("header", [True, False])
    def test_size(self, make_frame: Callable[..., Any], rows: int, header: bool) -> None:
        """No row, one row, and more rows than one batch or one block holds."""
        assert_same_as_constant_memory(
            xlsxturbo.df_to_xlsx, make_frame(_data(rows)), header=header, autofilter=header and rows > 0
        )

    def test_compression_level(self) -> None:
        """The level is fixed when the archive is started, not at the save."""
        sizes = []
        for level in (1, 9):
            buffer = io.BytesIO()
            xlsxturbo.df_to_xlsx(pd.DataFrame(_data(5_000)), buffer, streaming=True, compression_level=level)
            sizes.append(len(buffer.getvalue()))
        assert sizes[1] < 0.95 * sizes[0]

    def test_long_texts(self, make_frame: Callable[..., Any]) -> None:
        """A batch also ends by the size of its texts."""
        frame = make_frame({"T": [chr(65 + i % 26) * 30_000 for i in range(100)]})
        assert_same_as_constant_memory(xlsxturbo.df_to_xlsx, frame)

    def test_filtered_rows_across_batches(self, make_frame: Callable[..., Any]) -> None:
        """A row is hidden wherever its batch ends."""
        streamed = assert_same_as_constant_memory(
            xlsxturbo.df_to_xlsx,
            make_frame(_data(20_000)),
            autofilter=True,
            filters={"Count": {"criteria": ">=", "value": 9_998}},
        )
        assert streamed[SHEET].count(b'hidden="1"') == 10_000

    def test_frame_without_columns(self) -> None:
        """A frame with rows and no columns writes no cell and no used range."""
        assert_same_as_constant_memory(xlsxturbo.df_to_xlsx, pd.DataFrame(index=range(3)))

    def test_used_range_counts_blank_cells(self, make_frame: Callable[..., Any]) -> None:
        """The used range is known from the shape only, so a blank first row or column is part of it."""
        frame = make_frame({"A": [None, None], "B": [None, 2]})
        _, reference = _export(xlsxturbo.df_to_xlsx, frame, constant_memory=True, header=False)
        _, streamed = _export(xlsxturbo.df_to_xlsx, frame, streaming=True, header=False)
        assert b'<dimension ref="B2"/>' in reference[SHEET]
        assert b'<dimension ref="A1:B2"/>' in streamed[SHEET]

    def test_path(self, make_frame: Callable[..., Any], tmp_path: Path) -> None:
        """A path gets the same file, and nothing else stays in its folder."""
        target = tmp_path / "out.xlsx"
        target.write_bytes(b"old")
        assert xlsxturbo.df_to_xlsx(make_frame(_data()), target, streaming=True) == (7, 6)
        _, expected = _export(xlsxturbo.df_to_xlsx, make_frame(_data()), constant_memory=True)
        assert _parts(target.read_bytes()) == expected
        assert [p.name for p in tmp_path.iterdir()] == ["out.xlsx"]


class TestSeveralFrames:
    """``dfs_to_xlsx``: the head of a sheet depends on frames that come later."""

    def test_sheet_options_cover_the_widest_frame(self, make_frame: Callable[..., Any]) -> None:
        """Widths reach the columns only a later frame has, and the filter may be a later one's."""
        streamed = assert_same_as_constant_memory(
            xlsxturbo.dfs_to_xlsx,
            [
                (make_frame({"A": [1, 2]}), "S", {"startrow": 1, "column_widths": {"_all": 20}, "freeze_panes": True}),
                (
                    make_frame(_data()),
                    "S",
                    {"startrow": 5, "autofilter": True, "filters": {"Count": {"criteria": "<", "value": 0}}},
                ),
                (make_frame({"Z": ["x"]}), "S", {"startrow": 20, "header": False}),
            ],
        )
        sheet = streamed[SHEET]
        assert b'<dimension ref="A2:F21"/>' in sheet
        assert b'<col min="1" max="6" width="20.7' in sheet
        assert b'filterMode="1"' in sheet
        assert b'<autoFilter ref="A6:F12">' in sheet

    def test_entries_that_alternate_between_sheets(self, make_frame: Callable[..., Any]) -> None:
        """Two sheets written in turns are written one after the other; results keep the list's order."""
        entries = [
            (make_frame({"A": [1]}), "One"),
            (make_frame({"B": [2, 3], "C": [4, 5]}), "Two"),
            (make_frame({"A": [6, 7, 8]}), "one", {"startrow": 3}),
            (make_frame({"B": [9]}), "Two", {"startrow": 5, "header": False}),
        ]
        streamed = assert_same_as_constant_memory(xlsxturbo.dfs_to_xlsx, entries)
        assert b'<dimension ref="A1:A7"/>' in streamed[SHEET]
        assert xlsxturbo.dfs_to_xlsx(entries, io.BytesIO(), streaming=True) == [(2, 1), (3, 2), (4, 1), (1, 1)]

    def test_empty_frame_among_others(self, make_frame: Callable[..., Any]) -> None:
        """A frame that writes no cell does not widen the used range."""
        assert_same_as_constant_memory(
            xlsxturbo.dfs_to_xlsx,
            [
                (make_frame({"A": [1]}), "S", {"startrow": 4}),
                (make_frame({"A": [], "B": []}), "S", {"startrow": 0, "header": False}),
            ],
        )

    @pytest.mark.parametrize(
        ("views", "active"),
        [
            ([{}, {}, {}], 0),
            ([{}, {"active": True}, {}], 1),
            ([{"hidden": True}, {}, {"active": True, "first_tab": True}], 2),
            ([{"selected": True}, {"active": True}, {"selected": True}], 1),
        ],
    )
    def test_active_sheet(self, views: list[dict[str, bool]], active: int) -> None:
        """The tab selection is stored ahead of the rows, so a later active sheet is known before."""
        sheets = [(pd.DataFrame({"A": [1]}), f"S{i}", {"sheet_view": view}) for i, view in enumerate(views)]
        streamed = assert_same_as_constant_memory(xlsxturbo.dfs_to_xlsx, sheets)
        assert b'tabSelected="1"' in streamed[f"xl/worksheets/sheet{active + 1}.xml"]

    def test_every_sheet_keeps_its_relationships(self) -> None:
        """Pictures of a sheet that was finished before the save, with pivot tables on two sheets."""
        images = {"footer": "&L&G", "footer_images": {"left": PNG}}
        view = {"sheet_view": {"background_image": PNG}, "page_setup": images}
        pivots = [{"A!H2": {"rows": ["Name"]}}, {"Pivot!A3": {"rows": ["Name"]}, "C!H9": {"rows": ["Count"]}}]
        sheets = [
            (pd.DataFrame(_data()), "A", view),
            (pd.DataFrame(_data()), "B", view | {"pivot_tables": pivots[0]}),
            (pd.DataFrame(_data()), "C", {"pivot_tables": pivots[1]}),
        ]
        streamed = assert_same_as_constant_memory(xlsxturbo.dfs_to_xlsx, sheets)
        assert streamed["xl/worksheets/_rels/sheet1.xml.rels"].count(b"<Relationship ") == 3

    def test_pivot_tables_follow_the_entries(self) -> None:
        """Pivot tables are numbered in the order of the list, not of the sheets."""
        frame = pd.DataFrame(_data())
        assert_same_as_constant_memory(
            xlsxturbo.dfs_to_xlsx,
            [
                (frame, "A", {"pivot_tables": {"P1!A3": {"rows": ["Name"]}}}),
                (frame, "B", {"pivot_tables": {"P2!A3": {"rows": ["Count"]}}}),
                (frame, "A", {"startrow": 20, "pivot_tables": {"P3!A3": {"rows": ["Flag"]}}}),
            ],
        )

    def test_frames_from_bottom_to_top_are_refused(self) -> None:
        """The message names the option in use."""
        frame = pd.DataFrame({"A": [1]})
        buffer = io.BytesIO()
        with pytest.raises(xlsxturbo.ConfigurationError, match="'S': streaming=True writes rows in order"):
            xlsxturbo.dfs_to_xlsx([(frame, "S", {"startrow": 5}), (frame, "S")], buffer, streaming=True)
        assert buffer.getvalue() == b""


NEEDS_FINISHED_ROWS: dict[str, dict[str, Any]] = {
    "autofit": {"autofit": True},
    "table_style": {"table_style": "Medium2"},
    "row_heights": {"row_heights": {0: 20}},
    "conditional_formats": {"conditional_formats": {"A": {"type": "data_bar"}}},
    "formula_columns": {"formula_columns": {"F": "=A{row}"}},
    "array_formulas": {"array_formulas": {"D2:D3": "=A2:A3"}},
    "merged_ranges": {"merged_ranges": [("D1:E1", "M")]},
    "hyperlinks": {"hyperlinks": [("D1", "https://example.com")]},
    "comments": {"comments": {"A1": "note"}},
    "validations": {"validations": {"A": {"type": "whole_number", "min": 1, "max": 5}}},
    "rich_text": {"rich_text": {"D1": ["a", ("b", {"bold": True})]}},
    "images": {"images": {"D1": {"data": PNG}}},
    "checkboxes": {"checkboxes": {"D1": True}},
    "textboxes": {"textboxes": {"D1": "text"}},
    "charts": {"charts": {"D1": CHART}},
    "sparklines": {"sparklines": {"D1": {"range": "Sheet1!A2:A3"}}},
    "cells": {"cells": {"D1": 1}},
}


class TestRefusedOptions:
    """What ``constant_memory`` skips with a warning is an error here."""

    @pytest.mark.parametrize("name", NEEDS_FINISHED_ROWS)
    def test_option_that_needs_the_finished_rows(self, name: str, tmp_path: Path) -> None:
        """The error names the option, and neither kind of target is touched."""
        frame = pd.DataFrame({"A": [1, 2]})
        sheet_options: Any = NEEDS_FINISHED_ROWS[name]
        with pytest.warns(RuntimeWarning, match=f"disables these features: {name}$"):
            xlsxturbo.df_to_xlsx(frame, io.BytesIO(), constant_memory=True, **NEEDS_FINISHED_ROWS[name])

        buffer = io.BytesIO()
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"^streaming=True cannot apply .*: {name}\. "):
            xlsxturbo.df_to_xlsx(frame, buffer, streaming=True, **NEEDS_FINISHED_ROWS[name])
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"^sheet 'B': streaming=True .*: {name}\. "):
            xlsxturbo.dfs_to_xlsx([(frame, "A"), (frame, "B", sheet_options)], buffer, streaming=True)
        assert buffer.getvalue() == b""

        target = tmp_path / "kept.xlsx"
        target.write_bytes(b"old")
        with pytest.raises(xlsxturbo.ConfigurationError):
            xlsxturbo.df_to_xlsx(frame, target, streaming=True, **NEEDS_FINISHED_ROWS[name])
        assert target.read_bytes() == b"old"

    def test_every_refused_option_is_named(self) -> None:
        """Several at once are listed together."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="options: table_style, autofit, cells"):
            xlsxturbo.df_to_xlsx(
                pd.DataFrame({"A": [1]}),
                io.BytesIO(),
                streaming=True,
                autofit=True,
                cells={"D1": 1},
                table_style="Medium2",
            )

    def test_options_switched_off_for_a_sheet(self) -> None:
        """An empty value or ``None`` switches a keyword off, and is not refused."""
        frame = pd.DataFrame({"A": [1]})
        off: Any = {"autofit": False, "table_style": None, "row_heights": {}, "cells": {}}
        entries: Any = [(frame, "S", off), (frame, "S", {"startrow": 5, "table_style": None})]
        result = xlsxturbo.dfs_to_xlsx(
            entries,
            io.BytesIO(),
            streaming=True,
            autofit=True,
            table_style="Medium2",
            row_heights={0: 20},
            cells={"D1": 1},
        )
        assert result == [(2, 1), (2, 1)]

    @pytest.mark.parametrize("export", EXPORTS)
    def test_both_modes(self, export: Callable[..., None]) -> None:
        """The two modes exclude each other."""
        frame = pd.DataFrame({"A": [1]})
        with pytest.raises(xlsxturbo.ConfigurationError, match="Set one of them"):
            export(frame, io.BytesIO(), streaming=True, constant_memory=True)


class CountingWriter:
    """Collects the bytes, and can raise in one of its calls."""

    def __init__(self, fail_at: int | None = None, error: BaseException | None = None) -> None:
        """Raise ``error`` in call number ``fail_at``, counted from 1."""
        self.blocks: list[bytes] = []
        self.calls = 0
        self.fail_at = fail_at
        self.error = error

    def write(self, data: bytes) -> int:
        """Keep the bytes, or raise."""
        self.calls += 1
        if self.calls == self.fail_at:
            assert self.error is not None
            raise self.error
        self.blocks.append(data)
        return len(data)


_NOISE = [i * 7919 % 100_003 / 7 for i in range(120_000)]  # does not compress well, so it fills blocks
BIG = pl.DataFrame({"a": range(120_000), "b": _NOISE})
LATE_ERROR = pl.DataFrame({"a": ["x"] * 119_999 + ["y" * 32_768], "b": _NOISE})  # the last text is too long


class TestOutputObject:
    """What an object with a ``write()`` sees."""

    def test_blocks_arrive_while_rows_are_written(self) -> None:
        """The object gets blocks of 256 KB, the first of them long before the end."""
        writer = CountingWriter()
        xlsxturbo.df_to_xlsx(BIG, writer, streaming=True)
        assert len(writer.blocks) >= 5
        assert all(262_144 <= len(block) < 400_000 for block in writer.blocks[:-1])
        assert writer.blocks[0].startswith(b"PK")
        assert SHEET.encode() in writer.blocks[0]
        ws = active_ws(load_workbook(io.BytesIO(b"".join(writer.blocks))))
        assert ws["A120001"].value == 119_999

    def test_short_writes_are_retried(self) -> None:
        """A raw stream that takes a part of each block is called again."""

        class Trickle(io.BytesIO):
            def write(self, data: Any) -> int:
                return super().write(bytes(data[:1000]))

        frame = pd.DataFrame(_data(2_000))
        trickle = Trickle()
        xlsxturbo.df_to_xlsx(frame, trickle, streaming=True)
        assert _parts(trickle.getvalue()) == _export(xlsxturbo.df_to_xlsx, frame, constant_memory=True)[1]

    @pytest.mark.parametrize("fail_at", [1, 3, None])
    @pytest.mark.parametrize("kind", [BrokenPipeError, KeyboardInterrupt, ZeroDivisionError])
    @pytest.mark.parametrize("export", EXPORTS)
    def test_exception_of_write(
        self, fail_at: int | None, kind: type[BaseException], export: Callable[..., None]
    ) -> None:
        """The object's own exception arrives as itself, and ``write()`` is not called again."""
        if fail_at is None:  # the block sent after the last row
            count = CountingWriter()
            export(BIG, count, streaming=True)
            fail_at = count.calls
        error = kind("client went away")
        writer = CountingWriter(fail_at, error)
        with pytest.raises(kind) as caught:
            export(BIG, writer, streaming=True)
        assert caught.value is error
        assert writer.calls == fail_at

    def test_object_that_takes_nothing(self) -> None:
        """A ``write()`` that returns 0 is a ``FileError``, as for the other modes."""

        class Stuck:
            def write(self, _data: bytes) -> int:
                return 0

        with pytest.raises(xlsxturbo.FileError, match="accepted 0 of the remaining"):
            xlsxturbo.df_to_xlsx(BIG, Stuck(), streaming=True)

    def test_object_that_would_block(self) -> None:
        """``None`` from a raw stream keeps its ``errno``."""
        with io.RawIOBase() as writer:
            writer.write = lambda _data: None  # type: ignore[method-assign]
            with pytest.raises(xlsxturbo.FileError, match="would block") as caught:
                xlsxturbo.df_to_xlsx(BIG, writer, streaming=True)
        assert caught.value.errno == errno.EAGAIN

    def test_failed_export_leaves_an_unreadable_part(self) -> None:
        """What was sent stays, and is no complete archive that could pass for the export."""
        writer = CountingWriter()
        with pytest.raises(xlsxturbo.ConfigurationError, match="row 120000, col 0"):
            xlsxturbo.df_to_xlsx(LATE_ERROR, writer, streaming=True)
        assert writer.blocks
        assert not zipfile.is_zipfile(io.BytesIO(b"".join(writer.blocks)))

    def test_write_is_not_called_after_a_failure(self) -> None:
        """Dropping the unfinished archive writes its end, and none of that reaches the object.

        That end is only seen here when it fills a block, so the exports differ in size.
        """
        random = Random(1)  # noqa: S311 - incompressible text, not a secret
        for share in range(500, 1000, 40):
            texts = [f"{random.getrandbits(4 * share):x}".ljust(1000) for _ in range(2_200)]
            writer = CountingWriter()
            calls = []

            class Failing(pl.DataFrame):
                def iter_rows(self, **options: Any) -> Any:
                    yield from super().iter_rows(**options)
                    calls.append(writer.calls)  # noqa: B023 - used within this pass
                    raise ValueError("the source broke off")

            with pytest.raises(xlsxturbo.ConfigurationError, match="yielded more than 2200 rows"):
                xlsxturbo.df_to_xlsx(Failing({"a": texts}), writer, streaming=True)
            assert calls == [writer.calls]
            assert calls[0] > 0

    def test_other_threads_run_during_the_rows(self) -> None:
        """The rows are compressed without the GIL, so another thread gets on meanwhile."""
        ticks = 0
        done = threading.Event()
        seen: list[int] = []

        def tick() -> None:
            nonlocal ticks
            while not done.is_set():
                ticks += 1
                time.sleep(0)

        class Watching:
            def write(self, data: bytes) -> int:
                seen.append(ticks)
                return len(data)

        # The interpreter never takes the GIL away with this interval, so the other
        # thread runs only when the export lets go of it.
        interval = sys.getswitchinterval()
        sys.setswitchinterval(1000)
        thread = threading.Thread(target=tick)
        try:
            thread.start()
            xlsxturbo.df_to_xlsx(BIG, Watching(), streaming=True)
        finally:
            done.set()
            sys.setswitchinterval(interval)
            thread.join()
        assert len(set(seen)) > len(seen) / 2, f"no progress of the other thread between the blocks: {seen}"


class TestNothingSentForAWrongOption:
    """An option that is refused is refused before the target has a byte."""

    BAD: ClassVar[dict[str, tuple[dict[str, Any], dict[str, Any], str]]] = {
        "sheet name": ({}, {}, "Failed to set sheet name"),
        "column width": ({"column_widths": {99_999: 9}}, {}, "column_widths"),
        "header format": ({"header_format": {"bold": "x"}}, {}, "bold"),
        "column format": ({"column_formats": {"a": {"bg_color": "nocolor"}}}, {}, "nocolor"),
        "startrow": ({"startrow": 1_048_575}, {}, "startrow=1048575 leaves room for 1 rows"),
        "background": ({"sheet_view": {"background_image": "missing.png"}}, {}, "background_image"),
        "filter column": ({"autofilter": True, "filters": {"x": [1]}}, {}, "no column with this name"),
        "filter alone": ({"filters": {"a": [1]}}, {}, "filters needs autofilter=True"),
        "pivot field": ({"pivot_tables": {"P!A3": {"rows": ["x"]}}}, {}, "x"),
        "pivot place": ({"pivot_tables": {"A2": {"rows": ["a"]}}}, {}, "inside the frame"),
        "defined name": ({}, {"defined_names": {"A1": "Sheet1!$A$1"}}, "is a cell reference"),
        "chartsheet": ({}, {"chartsheets": {"C": {"chart": {"type": "nonsense"}}}}, "nonsense"),
        "chart range": (
            {},
            {"chartsheets": {"C": {"chart": {"type": "bar", "values_range": "None!$A$2:$A$3"}}}},
            "Failed to save workbook to",
        ),
    }

    @pytest.mark.parametrize("name", BAD)
    @pytest.mark.parametrize("target", ["object", "path"])
    def test_wrong_option_of_a_later_sheet(self, name: str, target: str, tmp_path: Path) -> None:
        """The first sheet is big enough that some of it would have been sent."""
        per_sheet, workbook, message = self.BAD[name]
        second = "a/b" if name == "sheet name" else "Two"
        entries = [(BIG, "Sheet1"), (BIG.head(2), second, per_sheet)]
        writer = CountingWriter()
        path = tmp_path / "kept.xlsx"
        path.write_bytes(b"old")
        with pytest.raises(xlsxturbo.XlsxTurboError, match=message) as caught:
            xlsxturbo.dfs_to_xlsx(entries, writer if target == "object" else path, streaming=True, **workbook)
        assert writer.calls == 0
        assert path.read_bytes() == b"old"

        with pytest.raises(type(caught.value)) as reference:
            xlsxturbo.dfs_to_xlsx(entries, tmp_path / "other.xlsx", constant_memory=True, **workbook)
        assert str(reference.value).split("'")[-1] == str(caught.value).split("'")[-1]


class TestPath:
    """A path keeps the promise of the other modes."""

    @pytest.mark.parametrize("export", EXPORTS)
    def test_failed_export_keeps_the_old_file(self, export: Callable[..., None], tmp_path: Path) -> None:
        """An error in the last row leaves the old file and no temporary one."""
        target = tmp_path / "report.xlsx"
        target.write_bytes(b"old")
        with pytest.raises(xlsxturbo.ConfigurationError, match="row 120000, col 0"):
            export(LATE_ERROR, target, streaming=True)
        assert target.read_bytes() == b"old"
        assert [p.name for p in tmp_path.iterdir()] == ["report.xlsx"]

    def test_missing_folder(self, tmp_path: Path) -> None:
        """The message and the ``errno`` are those of the other modes."""
        with pytest.raises(xlsxturbo.FileError, match=r"Failed to save workbook to '.*out\.xlsx'") as caught:
            xlsxturbo.df_to_xlsx(BIG, tmp_path / "no" / "out.xlsx", streaming=True)
        assert caught.value.errno == errno.ENOENT


def test_rows_are_read_once() -> None:
    """The run that checks the options does not read the rows."""
    reads = []

    class Counting(pl.DataFrame):
        def iter_rows(self, **options: Any) -> Any:
            reads.append(options)
            return super().iter_rows(**options)

    xlsxturbo.df_to_xlsx(Counting({"a": [1, 2]}), io.BytesIO(), streaming=True)
    assert len(reads) == 1


def test_frame_that_yields_other_rows_than_its_shape() -> None:
    """The used range and the filter come from the shape, so the rows have to agree with it."""

    class Lying(pl.DataFrame):
        @property
        def shape(self) -> tuple[int, int]:
            return (5, 1)

    with pytest.raises(xlsxturbo.ConfigurationError, match="yielded fewer than 5 rows"):
        xlsxturbo.df_to_xlsx(Lying({"a": [1, 2]}), io.BytesIO(), streaming=True)


@pytest.mark.parametrize("parallel", [False, True])
def test_stream_csv(tmp_path: Path, parallel: bool) -> None:
    """A quoted newline counts once and the widest row follows the first chunk."""
    source = tmp_path / "ragged.csv"
    source.write_bytes(
        b'\xef\xbb\xbf"two\nlines",day\n' + b"1,01-02-2024\n" * 9999
        + b"=1+1,true,9007199254740993,tail\n"
    )
    target = tmp_path / "stream.xlsx"
    buffer = io.BytesIO()
    for output in (target, buffer):
        assert xlsxturbo.csv_to_xlsx(
            source, output, "Data", parallel, "us", 1, streaming=True
        ) == (10001, 4)
        with zipfile.ZipFile(output) as archive:
            xml = archive.read("xl/worksheets/sheet1.xml")
            assert b'inlineStr' in xml
            assert b'<dimension ref="A1:D10001"' in xml
        book = load_workbook(output, read_only=True)
        try:
            sheet = book["Data"]
            assert (sheet.max_row, sheet.max_column) == (10001, 4)
            rows = sheet.iter_rows()
            assert next(rows)[0].value == "two\nlines"
            for index in range(9999):
                record = next(rows)
                assert record[0].value == 1, index
                assert record[1].value == datetime(2024, 1, 2), index
            last = next(rows)
            assert last[0].data_type == "s"
            assert [cell.value for cell in last] == ["=1+1", True, "9007199254740993", "tail"]
            assert next(rows, None) is None
        finally:
            book.close()


def test_stream_csv_failures(tmp_path: Path) -> None:
    """Malformed records fail before delivery. A cell error never replaces a path."""
    source = tmp_path / "bad.csv"
    target = tmp_path / "previous.xlsx"
    target.write_bytes(b"previous")
    sink = io.BytesIO()
    source.write_bytes(b"header\n" + b"value\n" * 50000 + b"\xff\n")
    with pytest.raises(xlsxturbo.ConfigurationError, match="CSV parse error at row 50002"):
        xlsxturbo.csv_to_xlsx(source, sink, streaming=True)
    assert sink.getvalue() == b""
    source.write_bytes(b"header\n" + b"value\n" * 50000 + b"x" * 32768 + b"\n")
    with pytest.raises(xlsxturbo.ConfigurationError, match="row 50002, column 1"):
        xlsxturbo.csv_to_xlsx(source, target, streaming=True)
    assert target.read_bytes() == b"previous"
    assert set(tmp_path.iterdir()) == {source, target}


def test_stream_csv_writer_failure(tmp_path: Path) -> None:
    """The first block reaches the caller before a later cell fails."""
    source = tmp_path / "rows.csv"
    source.write_bytes(b"item\n" + b"abc,123\n" * 80000 + b"x" * 32768 + b"\n")
    calls = []

    class Broken:
        def write(self, block: bytes) -> int:
            calls.append(len(block))
            raise BrokenPipeError("closed by reader")

    with pytest.raises(BrokenPipeError, match="closed by reader"):
        xlsxturbo.csv_to_xlsx(source, Broken(), streaming=True)
    assert len(calls) == 1
