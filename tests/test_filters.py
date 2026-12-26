"""Tests for `filters`: conditions on the autofilter, and the rows they hide.

Excel does not filter again when it opens a file, so the hidden rows in the file
have to be the ones Excel would hide. The rows in ``CASES`` are Excel's own:
``TestInExcel`` lets Excel apply every filter again and compares. It runs only
with ``XLSXTURBO_EXCEL=1`` on Windows with Excel installed.
"""

from __future__ import annotations

import base64
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import warnings
from pathlib import Path
from typing import Any

import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import REPO_ROOT, TINY_PNG_B64, active_ws, load_workbook, repo_checkout_available

DAY = dt.date(2026, 1, 1)
NOON = dt.datetime(2026, 1, 1, 12, 0, 0)

# One cell of every kind; a case names the ones that stay visible by index.
VALUES: list[Any] = [
    "East",  # 0
    " east ",  # 1
    "Northeast",  # 2
    "5",  # 3
    5,  # 4
    7.5,  # 5
    -5,  # 6
    True,  # 7
    "TRUE",  # 8
    DAY,  # 9
    NOON,  # 10
    None,  # 11
    "",  # 12
    "  ",  # 13
    "a*b",  # 14
    "axb",  # 15
    "Straße",  # 16
    1 / 3,  # 17
    "~x",  # 18
    chr(9) + "East",  # 19, a tab is no space
    0.1 + 0.2,  # 20
]
EVERY = set(range(len(VALUES)))
BLANK = {11, 12, 13}


def _is(criteria: str, value: Any = None) -> dict[str, Any]:
    return {"criteria": criteria} if value is None else {"criteria": criteria, "value": value}


CASES: dict[str, tuple[Any, set[int]]] = {
    # A list and `==` compare the text Excel shows.
    "list text": (["EAST"], {0, 1}),
    "list spaces": ([" East "], {0, 1}),
    "list number": ([5], {3, 4}),
    "list number text": (["5"], {3, 4}),
    "list bool": ([True], {7, 8}),
    "list date": ([DAY], {9}),
    "list date text": (["2026-01-01"], {9}),
    "list datetime": ([NOON], {10}),
    "list fraction": ([1 / 3], {17}),
    "list fraction text": (["0.333333333"], {17}),
    "list wildcard is plain": (["a*b"], {14}),
    "list sharp s": (["STRASSE"], {16}),
    "list tilde": (["~x"], {18}),
    "list none": ([None], BLANK),
    "list nan": ([float("nan")], BLANK),
    "list several": (["East", 7.5, None], {0, 1, 5} | BLANK),
    "equal text": (_is("==", "east"), {0, 1}),
    "equal number": (_is("equal_to", 5), {3, 4}),
    "blanks": (_is("blanks"), BLANK),
    "no blanks": (_is("no_blanks"), EVERY - BLANK),
    # `!=` compares the value, and shows every other kind of cell.
    "not text": (_is("!=", "East"), EVERY - {0, 1}),
    "not number": (_is("not_equal_to", 5), EVERY - {4}),
    "not bool": (_is("!=", True), EVERY - {7}),
    "not date": (_is("!=", DAY), EVERY - {9}),
    "not wildcard": (_is("!=", "a*b"), EVERY - {14}),
    "not sharp s": (_is("!=", "Strasse"), EVERY),
    # The order comparisons see numbers and dates only.
    "greater": (_is(">", 5), {5, 9, 10}),
    "greater or equal": (_is(">=", 5), {4, 5, 9, 10}),
    "less": (_is("<", 5), {6, 17, 20}),
    "less or equal": (_is("less_than_or_equal_to", 5), {4, 6, 17, 20}),
    "after a date": (_is(">", DAY), {10}),
    "huge": (_is("<", 1e300), {4, 5, 6, 9, 10, 17, 20}),
    "fifteen digits": (_is("<=", 0.3), {6, 20}),
    "not fifteen digits": (_is("!=", 0.3), EVERY - {20}),
    # The text conditions see text only.
    "containing": (_is("containing", "EAST"), {0, 1, 2, 19}),
    "containing digit": (_is("containing", "5"), {3}),
    "containing wildcard": (_is("containing", "a*b"), {14}),
    "containing tilde": (_is("containing", "~"), {18}),
    "not containing": (_is("not_containing", "east"), EVERY - {0, 1, 2, 19}),
    "begins": (_is("begins_with", "e"), {0, 1}),
    "not begins": (_is("not_begins_with", "e"), EVERY - {0, 1}),
    "ends": (_is("ends_with", "st"), {0, 1, 2, 19}),
    "not ends": (_is("not_ends_with", "st"), EVERY - {0, 1, 2, 19}),
    # Two conditions.
    "between": ({"and": [_is(">=", 5), _is("<=", 7.5)]}, {4, 5}),
    "outside": ({"or": [_is("<", 0), _is(">", 7.5)]}, {6, 9, 10}),
    "or equal": ({"or": [_is("==", "east"), _is("==", 5)]}, {0, 1, 3, 4}),
    "or blank": ({"or": [_is("blanks"), _is("begins_with", "e")]}, {0, 1} | BLANK),
    "and not blank": ({"and": [_is("no_blanks"), _is("!=", 5)]}, EVERY - BLANK - {4}),
}


def _frame() -> pd.DataFrame:
    return pd.DataFrame({"Value": pd.Series(VALUES, dtype=object)})


def _hidden(path: str | Path, sheet: str | None = None) -> set[int]:
    """The hidden sheet rows, 1-based."""
    book = load_workbook(path)
    ws = book[sheet] if sheet else active_ws(book)
    return {row for row, dim in ws.row_dimensions.items() if dim.hidden}


def _sales(frame_type: Any = pd.DataFrame) -> Any:
    return frame_type(
        {"Region": ["East", "West", None, "East"], "Sales": [1200.0, 3000.0, 50.0, 10.0]}
    )


SALES_FILTER: dict[str, Any] = {"Region": ["East", None], "Sales": _is(">=", 50)}
SALES_HIDDEN = {3, 5}


class TestShownRows:
    """Which rows stay visible."""

    @pytest.mark.parametrize("name", CASES)
    def test_shows_what_excel_shows(self, name: str, tmp_xlsx: str) -> None:
        """Only the rows Excel hides are hidden."""
        condition, shown = CASES[name]
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, autofilter=True, filters={"Value": condition})
        assert {row - 2 for row in _hidden(tmp_xlsx)} == EVERY - shown

    @pytest.mark.parametrize("frame_type", [pd.DataFrame, pl.DataFrame])
    @pytest.mark.parametrize("constant_memory", [False, True])
    @pytest.mark.parametrize("startrow", [0, 3])
    def test_several_columns(self, frame_type: Any, constant_memory: bool, startrow: int, tmp_xlsx: str) -> None:
        """A row has to pass the condition of every column; streaming hides the same rows."""
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.df_to_xlsx(
                _sales(frame_type), tmp_xlsx, autofilter=True, filters=SALES_FILTER,
                constant_memory=constant_memory, startrow=startrow,
            )
        assert _hidden(tmp_xlsx) == {row + startrow for row in SALES_HIDDEN}

    def test_row_options_keep_the_rows_hidden(self, tmp_xlsx: str) -> None:
        """A height or an outline group on a hidden row does not show it again."""
        xlsxturbo.df_to_xlsx(
            _sales(), tmp_xlsx, autofilter=True, filters=SALES_FILTER, autofit=True,
            row_heights={2: 30, 3: 30}, row_groups=["2:3"],
        )
        assert _hidden(tmp_xlsx) == SALES_HIDDEN
        rows = active_ws(load_workbook(tmp_xlsx)).row_dimensions
        assert (rows[3].height, rows[4].height, rows[3].outlineLevel) == (30, 30, 1)

    def test_several_frames_on_one_sheet(self, tmp_xlsx: str) -> None:
        """The filter hides rows of its own frame only."""
        options: Any = {"autofilter": True, "filters": SALES_FILTER, "startrow": 7}
        xlsxturbo.dfs_to_xlsx([(_sales(), "S"), (_sales(), "S", options)], tmp_xlsx)
        assert _hidden(tmp_xlsx) == {10, 12}

    def test_an_empty_dict_switches_a_workbook_wide_filter_off(self, tmp_xlsx: str) -> None:
        """`{}` for one sheet shows every row of it."""
        xlsxturbo.dfs_to_xlsx(
            [(_sales(), "A"), (_sales(), "B", {"filters": {}})], tmp_xlsx, autofilter=True, filters=SALES_FILTER,
        )
        assert _hidden(tmp_xlsx, "A") == SALES_HIDDEN
        assert _hidden(tmp_xlsx, "B") == set()

    def test_values_the_writer_stores_as_text(self, tmp_xlsx: str) -> None:
        """A date before 1900-03-01 and a huge integer are text in the sheet, and match as such."""
        values: list[Any] = [dt.date(1900, 2, 28), 2**60, "x"]
        frame = pd.DataFrame({"Value": pd.Series(values, dtype=object)})
        xlsxturbo.df_to_xlsx(frame, tmp_xlsx, autofilter=True, filters={"Value": values[:2]})
        assert _hidden(tmp_xlsx) == {4}

    @pytest.mark.parametrize(("criteria", "hidden"), [("<", {3}), (">=", {2})])
    def test_the_largest_number(self, criteria: str, hidden: set[int], tmp_xlsx: str) -> None:
        """The largest float does not become infinity when it is cut to 15 digits."""
        frame = pd.DataFrame({"Value": [1.0, sys.float_info.max]})
        condition: Any = _is(criteria, sys.float_info.max)
        xlsxturbo.df_to_xlsx(frame, tmp_xlsx, autofilter=True, filters={"Value": condition})
        assert _hidden(tmp_xlsx) == hidden
        custom = active_ws(load_workbook(tmp_xlsx)).auto_filter.filterColumn[0].customFilters
        assert float(custom.customFilter[0].val) == sys.float_info.max

    def test_a_frame_without_rows(self, tmp_xlsx: str) -> None:
        """The condition is written and the header stays visible."""
        xlsxturbo.df_to_xlsx(_sales().iloc[:0], tmp_xlsx, autofilter=True, filters=SALES_FILTER)
        ws = active_ws(load_workbook(tmp_xlsx))
        assert ws.auto_filter.ref == "A1:B1"
        assert len(ws.auto_filter.filterColumn) == 2
        assert _hidden(tmp_xlsx) == set()


class TestWrittenConditions:
    """What the file says the condition is."""

    @staticmethod
    def _custom(path: str, condition: Any) -> list[tuple[str | None, str]]:
        xlsxturbo.df_to_xlsx(_frame(), path, autofilter=True, filters={"Value": condition})
        custom = active_ws(load_workbook(path)).auto_filter.filterColumn[0].customFilters
        return [(f.operator, f.val) for f in custom.customFilter]

    def test_list(self, tmp_xlsx: str) -> None:
        """A list is written trimmed, once per text, with its blanks apart."""
        xlsxturbo.df_to_xlsx(
            _frame(), tmp_xlsx, autofilter=True, filters={"Value": [" East", "EAST", 5, "a*b", None]}
        )
        column = active_ws(load_workbook(tmp_xlsx)).auto_filter.filterColumn[0]
        assert column.filters.filter == ["East", "5", "a*b"]
        assert column.filters.blank is True

    @pytest.mark.parametrize(
        ("condition", "written"),
        [
            (_is("containing", "a*b?~"), ("equal", "*a~*b~?~~*")),
            (_is("not_begins_with", "x"), ("notEqual", "x*")),
            (_is("ends_with", "x"), ("equal", "*x")),
            (_is("!=", "a*b"), ("notEqual", "a~*b")),
            (_is("no_blanks"), ("notEqual", " ")),
            (_is(">", DAY), ("greaterThan", "46023")),
            (_is(">", 1e300), ("greaterThan", "1E+300")),
            (_is("<", 1e-7), ("lessThan", "1E-7")),
            (_is("!=", True), ("notEqual", "TRUE")),
        ],
    )
    def test_custom(self, condition: dict[str, Any], written: tuple[str, str], tmp_xlsx: str) -> None:
        """Wildcards are escaped, dates are serial numbers and huge numbers stay short."""
        assert self._custom(tmp_xlsx, condition) == [written]

    @pytest.mark.parametrize(("joiner", "both"), [("and", True), ("or", False)])
    def test_joiner(self, joiner: str, both: bool, tmp_xlsx: str) -> None:
        """`and` and `or` reach the file."""
        pair = self._custom(tmp_xlsx, {joiner: [_is(">", 1), _is("<", 9)]})
        assert pair == [("greaterThan", "1"), ("lessThan", "9")]
        custom = active_ws(load_workbook(tmp_xlsx)).auto_filter.filterColumn[0].customFilters
        assert bool(custom._and) is both


LONG = "x" * 255


class TestRefusals:
    """What cannot be filtered the way Excel does is refused before a file is written."""

    @pytest.mark.parametrize(
        ("condition", "message"),
        [
            ([], "at least one value"),
            ({}, "needs 'criteria', 'and' or 'or'"),
            ({"value": 1}, "missing 'criteria' key"),
            (_is(">"), "missing 'value' key"),
            (_is("blanks", 1), "takes no 'value'"),
            (_is("around", 1), "Unknown criteria 'around'"),
            (_is(">", "5"), "needs a number or a date"),
            (_is("<", True), "needs a number or a date"),
            (_is("containing", 5), "needs a string"),
            (_is("==", ""), "'value' is empty"),
            (_is("!=", float("nan")), "'value' is empty"),
            ({"and": [_is(">", 1)]}, "exactly two conditions, got 1"),
            ({"and": _is(">", 1)}, "must be a list of two conditions, got dict"),
            ({"or": [_is(">", 1), 5]}, r"'or'\[1\]: must be a dict, got int"),
            ({"and": [_is(">", 1), _is("<", 2)], "or": []}, "unknown"),
            ({"criteria": ">", "value": 1, "color": 1}, "unknown"),
            ([b"x"], "got bytes"),
            ([["x"]], "got list"),
            ("East", "must be a list of values or a dict"),
            ([LONG + "x"], "longer than 255 characters"),
            (_is("containing", LONG[:254]), "longer than 255 characters"),
            (_is("begins_with", LONG), "longer than 255 characters"),
            (_is("containing", "*" * 127), "longer than 255 characters"),
            (["\U0001f600" * 128], "longer than 255 characters"),
            ({"or": [_is("==", "~x"), _is("==", "y")]}, "cannot match a text with '~'"),
            *((_is("!=", text), "Excel reads") for text in ("5", "5%", "1/2/2026", "-", "#N/A", "true", "3 Jan")),
        ],
    )
    def test_conditions(self, condition: Any, message: str, tmp_xlsx: str) -> None:
        """A condition that is malformed, or that Excel reads in another way."""
        with pytest.raises((xlsxturbo.ConfigurationError, xlsxturbo.ConfigurationTypeError), match=message):
            xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, autofilter=True, filters={"Value": condition})

    @pytest.mark.parametrize(
        "condition",
        [
            [LONG], _is("containing", LONG[:253]), _is("begins_with", LONG[:254]), _is("!=", LONG),
            ["\U0001f600" * 127], _is("!=", "1st"), _is("!=", "Q1 total"),
        ],
    )
    def test_conditions_just_inside_the_limits(self, condition: Any, tmp_xlsx: str) -> None:
        """The longest texts Excel opens, and texts with digits that stay texts."""
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, autofilter=True, filters={"Value": condition})

    @pytest.mark.parametrize(
        ("options", "message"),
        [
            ({"autofilter": False}, "filters needs autofilter=True"),
            ({"autofilter": False, "table_style": "Medium2"}, "cannot be combined with table_style"),
            ({"filters": {"Regoin": ["East"]}}, r"filters\['Regoin'\]: the frame has no column"),
            ({"filters": {"Reg*": ["East"]}}, "the frame has no column"),
            (
                {"filters": {"Twice": _is(">", 1)}, "formula_columns": {"Twice": "=B{row}*2"}},
                "a formula column cannot be filtered",
            ),
            ({"cells": {"A3": "x"}}, "cells.*changes a cell of this column"),
            ({"cells": {"B2": {"num_format": "0.0"}}}, "changes a cell of this column"),
            ({"array_formulas": {"B2:B3": "=D2:D3"}}, "changes a cell of this column"),
            ({"rich_text": {"A2": ["x"]}}, "changes a cell of this column"),
            ({"hyperlinks": [("A2", "https://example.com")]}, "changes a cell of this column"),
            ({"merged_ranges": [("A4:C4", "x")]}, "changes a cell of this column"),
            ({"checkboxes": {"A2": True}}, "changes a cell of this column"),
        ],
    )
    def test_other_options(self, options: dict[str, Any], message: str, tmp_xlsx: str) -> None:
        """An option that leaves the filtered values unknown."""
        call: dict[str, Any] = {"autofilter": True, "filters": SALES_FILTER, **options}
        with pytest.raises(xlsxturbo.ConfigurationError, match=message):
            xlsxturbo.df_to_xlsx(_sales(), tmp_xlsx, **call)

    def test_an_image_in_a_filtered_cell(self, tmp_xlsx: str, tmp_path: Path) -> None:
        """An image placed in a cell replaces its value; one over the cells does not."""
        image: Any = {"data": base64.b64decode(TINY_PNG_B64)}
        xlsxturbo.df_to_xlsx(_sales(), tmp_xlsx, autofilter=True, filters=SALES_FILTER, images={"A2": image})
        placed: Any = {"A2": {**image, "place_in_cell": True}}
        with pytest.raises(xlsxturbo.ConfigurationError, match="changes a cell of this column"):
            xlsxturbo.df_to_xlsx(_sales(), tmp_path / "o.xlsx", autofilter=True, filters=SALES_FILTER, images=placed)

    def test_a_cell_written_by_another_entry(self, tmp_xlsx: str) -> None:
        """A later frame of the sheet may not change the filtered frame either."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="changes a cell of this column"):
            xlsxturbo.dfs_to_xlsx(
                [
                    (_sales(), "S", {"autofilter": True, "filters": SALES_FILTER}),
                    (_sales(), "S", {"startrow": 9, "cells": {"A2": "x"}}),
                ],
                tmp_xlsx,
            )

    def test_cells_beside_the_filtered_values_are_free(self, tmp_xlsx: str) -> None:
        """The header, another column and the rows below may change, and a font may, too."""
        cells: Any = {"A1": "Area", "D2": "x", "A9": "x", "A2": {"format": {"bold": True}}}
        xlsxturbo.df_to_xlsx(_sales(), tmp_xlsx, autofilter=True, filters=SALES_FILTER, cells=cells)
        assert _hidden(tmp_xlsx) == SALES_HIDDEN

    def test_an_object_without_text_is_no_blank(self, tmp_xlsx: str) -> None:
        """Only a missing value stands for blanks."""

        class Silent:
            def __str__(self) -> str:
                return ""

        filters: Any = {"Value": [Silent()]}
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="got Silent"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, autofilter=True, filters=filters)

    def test_a_value_that_changes_the_dict(self, tmp_xlsx: str) -> None:
        """Reading a value runs its code; changing the dict there is no panic."""
        filters: Any = {}

        class Changing:
            def __float__(self) -> float:
                filters.clear()
                return 5.0

        filters["Value"] = [Changing()]
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, autofilter=True, filters=filters)
        assert {row - 2 for row in _hidden(tmp_xlsx)} == EVERY - {3, 4}

    def test_columns_with_the_same_name(self, tmp_xlsx: str) -> None:
        """The name has to say which column is meant."""
        frame = pd.DataFrame([[1, 2]], columns=["A", "A"])
        with pytest.raises(xlsxturbo.ConfigurationError, match="several columns with this name"):
            xlsxturbo.df_to_xlsx(frame, tmp_xlsx, autofilter=True, filters={"A": [1]})


NUMBERS = pd.DataFrame({"Value": pd.Series([5, 0, 1234.5, "x", None, "  "], dtype=object)})
ACCOUNTING = '_(#,##0_);_(-#,##0_);_("-"??_);_(@_)'


class TestNumberFormats:
    """A number format decides what a cell shows, and with it what a list matches."""

    @staticmethod
    def _write(path: str, num_format: str, condition: Any, frame: pd.DataFrame = NUMBERS) -> None:
        xlsxturbo.df_to_xlsx(
            frame, path, autofilter=True, filters={"Value": condition},
            column_formats={"Value": {"num_format": num_format}},
        )

    @pytest.mark.parametrize(
        ("num_format", "condition", "message"),
        [
            ("#,##0.00", ["5.00"], "leave the num_format out"),
            ("#,##0.00", _is("==", 5), "leave the num_format out"),
            ("#,##0", {"or": [_is("==", 5), _is(">", 9)]}, "leave the num_format out"),
            (";;;", [None], "can show nothing"),
            ("#", _is("no_blanks"), "can show nothing"),
            ("0;-0;;@", {"or": [_is("blanks"), _is(">", 1)]}, "can show nothing"),
            ('0;0;0;"x "@', [None], "changes how text is shown"),
            ('0;0;0;"x "@', ["x"], "changes how text is shown"),
        ],
    )
    def test_refused(self, num_format: str, condition: Any, message: str, tmp_xlsx: str) -> None:
        """Nothing is guessed about the text a format gives."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=message):
            self._write(tmp_xlsx, num_format, condition)

    @pytest.mark.parametrize(
        ("num_format", "condition", "shown"),
        [
            ("#,##0.00", {"and": [_is(">=", 5), _is("<=", 5)]}, {0}),
            ("#,##0.00", _is("!=", 5), {1, 2, 3, 4, 5}),
            ("#,##0.00", [None], {4, 5}),
            (ACCOUNTING, _is("no_blanks"), {0, 1, 2, 3}),
            (";;;", _is(">", 1), {0, 2}),
        ],
    )
    def test_values_compare_under_any_format(
        self, num_format: str, condition: Any, shown: set[int], tmp_xlsx: str
    ) -> None:
        """A comparison of values does not depend on the format."""
        self._write(tmp_xlsx, num_format, condition)
        assert {row - 2 for row in _hidden(tmp_xlsx)} == set(range(6)) - shown

    def test_a_text_column_may_have_a_format(self, tmp_xlsx: str) -> None:
        """The refusal is about numbers and dates, not about the format alone."""
        frame = pd.DataFrame({"Value": ["x", "y"]})
        self._write(tmp_xlsx, "0.00", ["x"], frame)
        assert _hidden(tmp_xlsx) == {3}


PWSH = shutil.which("pwsh")


@pytest.mark.skipif(
    not (os.environ.get("XLSXTURBO_EXCEL") == "1" and sys.platform == "win32" and PWSH and repo_checkout_available()),
    reason="applies filters in Excel: set XLSXTURBO_EXCEL=1 on Windows with Excel",
)
class TestInExcel:
    """Excel applies the filters again and hides the same rows."""

    @pytest.mark.parametrize("constant_memory", [False, True])
    def test_excel_hides_the_same_rows(self, constant_memory: bool, tmp_path: Path) -> None:
        """Every case on a sheet of its own, in one workbook."""
        assert PWSH is not None
        out = tmp_path / "filters.xlsx"
        sheets: Any = [(_frame(), name, {"filters": {"Value": case[0]}}) for name, case in CASES.items()]
        xlsxturbo.dfs_to_xlsx(sheets, out, autofilter=True, constant_memory=constant_memory)
        run = subprocess.run(  # noqa: S603 - fixed repository script and resolved interpreter
            [PWSH, "-NoProfile", "-File", str(REPO_ROOT / "scripts" / "excel_apply_filters.ps1"), "-Path", str(out)],
            capture_output=True, text=True, encoding="utf-8", timeout=300, check=False,
        )
        assert run.returncode == 0, run.stdout + run.stderr
        result: dict[str, dict[str, list[int]]] = json.loads(run.stdout.strip().splitlines()[-1])
        assert set(result) == set(CASES)
        for name, (_, shown) in CASES.items():
            expected = sorted(index + 2 for index in EVERY - shown)
            assert result[name]["file"] == expected, name
            assert result[name]["excel"] == expected, name
