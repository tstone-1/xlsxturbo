"""Tests for the dict form of ``formula_columns``: stored ``results`` and ``in_table``.

The results are checked as programs read them that do not calculate (openpyxl with
``data_only=True``) and, for their type, in the sheet XML. A column in the table is checked in
the table part and in everything that uses the table's width: totals, header formats, the capped
autofit, the total row's cell writes and pivot tables.
"""

from __future__ import annotations

import re
import warnings
import zipfile
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import polars as pl
import pytest
import xlsxturbo
from xlsxturbo.types import FormulaColumnOptions, TableOptions

from tests.helpers import active_ws, load_workbook

TABLE = "xl/tables/table1.xml"
SHEET = "xl/worksheets/sheet1.xml"


def _frame() -> pd.DataFrame:
    """Two columns and three rows, so a first formula column is C and the data is A2:B4."""
    return pd.DataFrame({"price": [10, 20, 30], "qty": [3, 4, 5]})


def _part(path: Path, part: str) -> str:
    """One part of the written package, as text."""
    with zipfile.ZipFile(path) as package:
        return package.read(part).decode("utf-8")


def _cell(path: Path, ref: str) -> str:
    """The ``<c>`` element of one cell of the first sheet."""
    match = re.search(rf'<c r="{ref}"[^>]*?(?:/>|>.*?</c>)', _part(path, SHEET), re.DOTALL)
    assert match, ref
    return match.group(0)


def _write(path: Path, columns: dict[str, Any], **kwargs: Any) -> Path:
    """Write the frame with the given formula columns."""
    xlsxturbo.df_to_xlsx(_frame(), path, formula_columns=columns, **kwargs)
    return path


def _results(path: Path, values: Any) -> Path:
    """Write one formula column T with these results."""
    return _write(path, {"T": {"formula": "=A{row}*B{row}", "results": values}})


class TestResults:
    """``results`` are what a program reads that does not calculate."""

    def test_numbers_are_read_without_a_calculation(self, tmp_path: Path) -> None:
        """The formula stays, and its stored value is the given one, row by row."""
        path = _results(tmp_path / "t.xlsx", [30, 80.5, 150])
        assert [c.value for c in active_ws(load_workbook(path, data_only=True))["C"]] == ["T", 30, 80.5, 150]
        assert [c.value for c in active_ws(load_workbook(path))["C"]] == ["T", "=A2*B2", "=A3*B3", "=A4*B4"]

    def test_without_results_the_stored_value_is_zero(self, tmp_path: Path) -> None:
        """The dict form alone changes nothing: the same bytes as the plain string."""
        plain = _write(tmp_path / "p.xlsx", {"T": "=A{row}"})
        options: dict[str, Any] = {"formula": "=A{row}", "results": None, "in_table": False}
        for name, entry in (("d.xlsx", {"formula": "=A{row}"}), ("n.xlsx", options)):
            path = _write(tmp_path / name, {"T": entry})
            assert _part(path, SHEET) == _part(plain, SHEET)
        assert _cell(plain, "C2") == '<c r="C2"><f>A2</f><v>0</v></c>'

    @pytest.mark.parametrize(
        ("value", "attribute", "stored"),
        [
            (True, ' t="b"', "1"),
            (False, ' t="b"', "0"),
            (np.bool_(True), ' t="b"', "1"),
            (0, "", "0"),
            (-1.5, "", "-1.5"),
            (np.int64(7), "", "7"),
            (np.float64(0.25), "", "0.25"),
            (2**53, "", "9007199254740992"),
            ("abc", ' t="str"', "abc"),
            ("a < b & c", ' t="str"', "a &lt; b &amp; c"),
            ("True", ' t="str"', "True"),
            ("1,5", ' t="str"', "1,5"),
            ("", ' t="str"', ""),
            (None, ' t="str"', ""),
            ("007", ' t="str"', "007"),
            ("1e5", ' t="str"', "1e5"),
            ("0", ' t="str"', "0"),
            ("nan", ' t="str"', "nan"),
            ("inf", ' t="str"', "inf"),
            ("TRUE", ' t="str"', "TRUE"),
            ("FALSE", ' t="str"', "FALSE"),
            ("#7", ' t="str"', "#7"),
            ("#N/A", ' t="e"', "#N/A"),
            ("#DIV/0!", ' t="e"', "#DIV/0!"),
            ("#GETTING_DATA", ' t="e"', "#GETTING_DATA"),
        ],
    )
    def test_each_kind_of_result_has_its_type(self, tmp_path: Path, value: Any, attribute: str, stored: str) -> None:
        """The cell carries the type a reader needs to tell a text from a number."""
        path = _results(tmp_path / "t.xlsx", ["x", value, "y"])
        assert _cell(path, "C3") == f'<c r="C3"{attribute}><f>A3*B3</f><v>{stored}</v></c>'

    @pytest.mark.parametrize("number", [1e300, 1.7976931348623157e308, 5e-324, -1.5e-9, 1e16, 12345678901234568e1, 0.1])
    def test_extreme_numbers_stay_short_and_exact(self, tmp_path: Path, number: float) -> None:
        """Excel does not open a file with a number of about 255 digits."""
        path = _results(tmp_path / "t.xlsx", [number, 1, 1])
        match = re.search(r"<v>(.*)</v>", _cell(path, "C2"))
        assert match
        assert float(match.group(1)) == number
        assert len(match.group(1)) < 25

    @pytest.mark.parametrize(
        ("value", "message"),
        [
            (float("nan"), "expected a finite number, a text, True, False or None, got nan (float)"),
            (float("inf"), "got inf (float)"),
            (np.float64("nan"), "got nan (float64)"),
            (pd.NA, "got <NA> (NAType)"),
            (pd.NaT, "got NaT (NaTType)"),
            (pd.Timestamp("2026-01-02"), "got 2026-01-02 00:00:00 (Timestamp)"),
            (2**60, "got 1152921504606846976 (int)"),
            ([1], "got [1] (list)"),
            ("x" * 32768, "the text is 32768 characters long and Excel allows 32767"),
            ("\U0001f600" * 16384, "the text is 32768 characters long"),
            ("\ud800", "lone surrogate"),
        ],
    )
    def test_a_value_that_would_change_is_refused(self, tmp_path: Path, value: Any, message: str) -> None:
        """The message names the column and the position in the list."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            _results(tmp_path / "t.xlsx", [1, value, 3])
        assert str(caught.value).startswith("formula_columns['T']: 'results'[1]: ")
        assert message in str(caught.value)

    def test_the_longest_text_a_cell_holds_is_written(self, tmp_path: Path) -> None:
        """The boundary beside the refused length."""
        path = _results(tmp_path / "t.xlsx", ["x" * 32767, 1, 1])
        assert active_ws(load_workbook(path, data_only=True))["C2"].value == "x" * 32767

    @pytest.mark.parametrize("values", [[], [1, 2], [1, 2, 3, 4]])
    @pytest.mark.parametrize("constant_memory", [False, True])
    def test_another_length_than_the_frame_is_refused(
        self, tmp_path: Path, values: list[int], constant_memory: bool
    ) -> None:
        """Also in constant memory mode, which skips the columns."""
        columns: dict[str, Any] = {"T": {"formula": "=A{row}", "results": values}}
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=rf"formula_columns\['T'\]: 'results' has {len(values)} values and the frame has 3 data rows",
        ):
            _write(tmp_path / "t.xlsx", columns, constant_memory=constant_memory)

    @pytest.mark.parametrize("values", [pd.Series([1, 2, 3]), np.array([1, 2, 3]), "abc", 5])
    def test_what_is_no_sequence_is_refused(self, tmp_path: Path, values: Any) -> None:
        """A Series and an array need ``.tolist()``, and the message says so."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=r"'results' must be a list .*\.tolist\(\)"):
            _results(tmp_path / "t.xlsx", values)

    def test_a_tuple_and_a_frame_without_rows(self, tmp_path: Path) -> None:
        """Any sequence will do, and an empty frame takes an empty list."""
        path = _results(tmp_path / "t.xlsx", (1, 2, 3))
        assert active_ws(load_workbook(path, data_only=True))["C4"].value == 3
        columns: dict[str, Any] = {"T": {"formula": "=A{row}", "results": [], "in_table": True}}
        empty = _frame().iloc[:0]
        size = xlsxturbo.df_to_xlsx(empty, tmp_path / "e.xlsx", formula_columns=columns, table_style="Medium2")
        assert size == (1, 2)

    def test_startrow_and_no_header(self, tmp_path: Path) -> None:
        """The first result belongs to the first data row, wherever that is."""
        columns: dict[str, Any] = {"T": {"formula": "=A{row}", "results": [7, 8, 9]}}
        path = _write(tmp_path / "t.xlsx", columns, startrow=4, header=False)
        assert _cell(path, "C5") == '<c r="C5"><f>A5</f><v>7</v></c>'
        assert _cell(path, "C7") == '<c r="C7"><f>A7</f><v>9</v></c>'

    def test_a_dynamic_formula_takes_a_result(self, tmp_path: Path) -> None:
        """The writer stores such a formula as an array formula, which has a result too."""
        entry = {"formula": "=SUM(FILTER(A$2:A$4,A$2:A$4>=A{row}))", "results": [60, "", 30]}
        path = _write(tmp_path / "t.xlsx", {"T": entry})
        assert 't="array"' in _cell(path, "C2")
        assert "<v>60</v>" in _cell(path, "C2")
        assert "<v></v>" in _cell(path, "C3")

    def test_a_dynamic_formula_takes_a_text_that_reads_as_a_number(self, tmp_path: Path) -> None:
        """Array formulas are written by a function of their own."""
        entry = {"formula": '=TEXT(SUM(FILTER(A$2:A$4,A$2:A$4>=A{row})),"000")', "results": ["060", "050", "TRUE"]}
        path = _write(tmp_path / "t.xlsx", {"T": entry})
        cells = [_cell(path, f"C{row}") for row in (2, 3, 4)]
        assert all('t="str"' in cell and 't="array"' in cell for cell in cells)
        assert [c.value for c in active_ws(load_workbook(path, data_only=True))["C"]] == ["T", "060", "050", "TRUE"]

    @pytest.mark.parametrize("in_table", [False, True])
    def test_the_results_count_for_the_capped_width(self, tmp_path: Path, in_table: bool) -> None:
        """Without them only the header has a known length."""
        widths = []
        for number, results in enumerate(([1, 2, 3], [1, "x" * 30, 3])):
            path = _write(
                tmp_path / f"{number}.xlsx",
                {"T": {"formula": "=A{row}", "results": results, "in_table": in_table}},
                table_style="Medium2",
                autofit=True,
                column_widths={"_all": 60},
            )
            match = re.search(r'<col min="3" max="3" width="([\d.]+)"', _part(path, SHEET))
            widths.append(float(match.group(1)) if match else 0.0)
        assert widths[0] < 12
        assert widths[1] == pytest.approx(31, abs=1)

    def test_per_sheet_and_polars(self, tmp_path: Path) -> None:
        """The same option in a sheet's own dict, over a polars frame."""
        frame = pl.DataFrame({"a": [1, 2]})
        path = tmp_path / "t.xlsx"
        columns: dict[str, str | FormulaColumnOptions] = {"T": {"formula": "=A{row}*2", "results": [2, 4]}}
        xlsxturbo.dfs_to_xlsx([(frame, "S", {"formula_columns": columns})], path)
        assert [c.value for c in active_ws(load_workbook(path, data_only=True))["B"]] == ["T", 2, 4]


class TestInTable:
    """``in_table`` makes the formula column a calculated column of the Excel table."""

    def test_the_table_covers_the_column(self, tmp_path: Path) -> None:
        """The first data row's formula is the column's, and each cell keeps its own."""
        entry = {"formula": "=A{row}*B{row}", "in_table": True, "results": [30, 80, 150]}
        columns = {"T": entry, "Beside": "=C{row}*2"}
        path = _write(tmp_path / "t.xlsx", columns, table_style="Medium2")
        table = _part(path, TABLE)
        assert 'ref="A1:C4"' in table
        assert '<autoFilter ref="A1:C4"/>' in table
        assert '<tableColumn id="3" name="T"><calculatedColumnFormula>A2*B2</calculatedColumnFormula>' in table
        assert "Beside" not in table
        assert [_cell(path, f"C{row}") for row in (2, 3, 4)] == [
            f'<c r="C{row}"><f>A{row}*B{row}</f><v>{value}</v></c>' for row, value in ((2, 30), (3, 80), (4, 150))
        ]
        assert active_ws(load_workbook(path))["D4"].value == "=C4*2"

    def test_without_it_the_column_stays_beside_the_table(self, tmp_path: Path) -> None:
        """The control: the default of a 1.x call."""
        path = _write(tmp_path / "t.xlsx", {"T": {"formula": "=A{row}"}}, table_style="Medium2")
        assert 'ref="A1:B4"' in _part(path, TABLE)
        assert "calculatedColumnFormula" not in _part(path, TABLE)

    def test_a_reference_to_the_same_row(self, tmp_path: Path) -> None:
        """``[@price]`` is stored in a form Excel reads, in the table and in every cell."""
        entry = {"formula": '=[@price]&" @ "&[@[qty]]', "in_table": True}
        path = _write(tmp_path / "t.xlsx", {"T": entry}, table_style="Medium2")
        stored = '[[#This Row],price]&amp;" @ "&amp;[[#This Row],[qty]]'
        assert f"<calculatedColumnFormula>{stored}</calculatedColumnFormula>" in _part(path, TABLE)
        assert f"<f>{stored}</f>" in _cell(path, "C2")
        assert f"<f>{stored}</f>" in _cell(path, "C4")

    @pytest.mark.parametrize(
        ("formula", "position"),
        [
            ("=@A1:A3", 2),
            ("='a@b'!A1", 4),
            ("=[cost'@site]", 8),
            ("=[@price]*@A1", 11),
            ("=SUM(T[[@x]:@y])", 13),
            ("=COUNT([@])", 9),
        ],
    )
    def test_another_at_sign_is_refused(self, tmp_path: Path, formula: str, position: int) -> None:
        """The writer would rewrite it and break the reference."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"\['T'\]: the '@' at character {position} cannot"):
            _write(tmp_path / "t.xlsx", {"T": {"formula": formula, "in_table": True}}, table_style="Medium2")
        _write(tmp_path / "beside.xlsx", {"T": {"formula": formula}}, table_style="Medium2")

    def test_a_quotation_mark_in_a_name(self, tmp_path: Path) -> None:
        """The writer takes it for the start of a string, which matters only to a later ``@``."""
        frame = _frame().set_axis(['Size "', "qty"], axis=1)
        for formula, accepted in (('=[@qty]*[@[Size "]]', True), ('=[@[Size "]]&" @ "&[@qty]', False)):
            columns: dict[str, FormulaColumnOptions] = {"T": {"formula": formula, "in_table": True}}
            path = tmp_path / f"{accepted}.xlsx"
            if accepted:
                xlsxturbo.df_to_xlsx(frame, path, formula_columns=columns, table_style="Medium2")
                assert '<f>[[#This Row],qty]*[[#This Row],[Size "]]</f>' in _cell(path, "C2")
            else:
                with pytest.raises(xlsxturbo.ConfigurationError, match=r"\['T'\]: .* name with a quotation mark"):
                    xlsxturbo.df_to_xlsx(frame, path, formula_columns=columns, table_style="Medium2")

    @pytest.mark.parametrize(
        ("formula", "unknown"),
        [
            ("=[@pirce]*2", "pirce"),
            ("=[@price]*[@[x y]]", "x y"),
            ("=SUM([@[price]:[last]])", "last"),
            ("=[@[it''s]]", "it's"),
            ("=[@PRICE]*[@ qty ]*[@T]", None),
            ("=SUM([@[price]:[qty]])", None),
            ("=Other[@missing]", None),
            ('="[@missing]"', None),
        ],
    )
    def test_a_name_that_is_no_header_is_refused(self, tmp_path: Path, formula: str, unknown: str | None) -> None:
        """Excel does not open a file with such a formula. Another table's columns are not checked."""
        columns: dict[str, Any] = {"T": {"formula": formula, "in_table": True}}
        if unknown is None:
            _write(tmp_path / "t.xlsx", columns, table_style="Medium2")
        else:
            with pytest.raises(xlsxturbo.ConfigurationError, match=rf"\['T'\]: the formula reads '\[@{unknown}\]'"):
                _write(tmp_path / "t.xlsx", columns, table_style="Medium2")

    def test_the_name_is_compared_with_the_final_header(self, tmp_path: Path) -> None:
        """A header that ``cells`` rewrites is the one the formula has to name."""
        options: dict[str, Any] = {"table_style": "Medium2", "cells": {"A1": "Cost"}}
        _write(tmp_path / "t.xlsx", {"T": {"formula": "=[@Cost]", "in_table": True}}, **options)
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"reads '\[@price\]'"):
            _write(tmp_path / "u.xlsx", {"T": {"formula": "=[@price]", "in_table": True}}, **options)

    def test_a_total_on_a_frame_that_writes_no_table(self, tmp_path: Path) -> None:
        """Whether a call is right does not depend on the data: no rows, or no columns."""
        columns: dict[str, Any] = {"T": {"formula": "=1", "in_table": True}}
        options: TableOptions = {"total_row": True, "columns": {"T": {"total_function": "sum"}}}
        path = tmp_path / "t.xlsx"
        for frame in (_frame().iloc[:0], pd.DataFrame(index=range(2))):
            xlsxturbo.df_to_xlsx(frame, path, table_style="Medium2", formula_columns=columns, table_options=options)
            with zipfile.ZipFile(path) as package:
                assert TABLE not in package.namelist()
        # The frame without columns has rows, so the column stands alone, header included.
        assert [c.value for c in active_ws(load_workbook(path))["A"]] == ["T", "=1", "=1"]

    def test_a_refusal_on_one_sheet_names_the_way_out(self, tmp_path: Path) -> None:
        """The workbook-wide option cannot be left out for one sheet, but the sheet can have its own."""
        columns: dict[str, Any] = {"T": {"formula": "=A{row}", "in_table": True}}
        path = tmp_path / "t.xlsx"
        hint = "give this sheet its own 'formula_columns' in its options"
        with pytest.raises(xlsxturbo.ConfigurationError, match=hint):
            xlsxturbo.dfs_to_xlsx([(_frame(), "A", {"table_style": None})], path, formula_columns=columns)
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"leave out 'in_table'$"):
            _write(path, columns)
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "A"), (_frame(), "B", {"table_style": None, "formula_columns": {}})],
            path,
            table_style="Medium2",
            formula_columns=columns,
        )

    def test_startrow_total_and_header_formats(self, tmp_path: Path) -> None:
        """A total below the column, a header format on it, and formulas on their real rows."""
        path = _write(
            tmp_path / "t.xlsx",
            {"T": {"formula": "=A{row}", "in_table": True}},
            table_style="Medium2",
            startrow=2,
            table_options={"total_row": True, "columns": {"T": {"total_function": "sum"}}},
            header_formats={"T": {"bold": True}},
        )
        table = _part(path, TABLE)
        assert 'ref="A3:C7"' in table
        assert 'totalsRowFunction="sum"' in table
        assert "<calculatedColumnFormula>A4</calculatedColumnFormula>" in table
        sheet = active_ws(load_workbook(path))
        assert sheet["C7"].value == "=SUBTOTAL(109,[T])"
        assert sheet["C6"].value == "=A6"
        assert sheet["C3"].font.bold is True
        assert sheet["B3"].font.bold is not True

    def test_a_total_needs_the_column_in_the_table(self, tmp_path: Path) -> None:
        """A column beside the table is none of its columns."""
        options: dict[str, Any] = {"total_row": True, "columns": {"T": {"total_function": "sum"}}}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"\['T'\]: pattern matched no column of the table"):
            _write(tmp_path / "t.xlsx", {"T": "=A{row}"}, table_style="Medium2", table_options=options)

    def test_a_write_into_its_total_cell_is_refused(self, tmp_path: Path) -> None:
        """The total row is as wide as the table; beside the table the cell is free."""
        for in_table in (True, False):
            columns = {"T": {"formula": "=A{row}", "in_table": in_table}}
            options: dict[str, Any] = {"table_style": "Medium2", "cells": {"C5": 1}}
            options["table_options"] = {"total_row": True}
            path = tmp_path / f"{in_table}.xlsx"
            if in_table:
                with pytest.raises(xlsxturbo.ConfigurationError, match="C5"):
                    _write(path, columns, **options)
            else:
                assert active_ws(load_workbook(_write(path, columns, **options)))["C5"].value == 1

    def test_a_cell_can_rename_the_header(self, tmp_path: Path) -> None:
        """The table takes the final header text, as for the frame's own columns."""
        columns = {"T": {"formula": "=A{row}", "in_table": True}}
        path = _write(tmp_path / "t.xlsx", columns, table_style="Medium2", cells={"C1": "Total"})
        assert '<tableColumn id="3" name="Total">' in _part(path, TABLE)
        assert active_ws(load_workbook(path))["C1"].value == "Total"

    def test_the_header_checks_of_a_table_apply(self, tmp_path: Path) -> None:
        """A long name and a repeated one cannot be the header of a table column."""
        for name, message in (("x" * 256, "256 characters long"), ("PRICE", "already exists")):
            with pytest.raises(xlsxturbo.ConfigurationError, match=message):
                _write(tmp_path / "t.xlsx", {name: {"formula": "=A{row}", "in_table": True}}, table_style="Medium2")

    def test_the_capped_width_leaves_room_for_the_filter_button(self, tmp_path: Path) -> None:
        """One estimate per column, with the button only in the table."""
        name = "A_LONG_COLUMN_NAME"
        path = _write(
            tmp_path / "t.xlsx",
            {name: {"formula": "=A{row}", "in_table": True}, name + "2": "=A{row}", "L": "=1"},
            table_style="Medium2",
            autofit=True,
            column_widths={"_all": 60},
        )
        widths = {
            int(m.group(1)): float(m.group(2))
            for m in re.finditer(r'<col min="(\d+)" max="\d+" width="([\d.]+)"', _part(path, SHEET))
        }
        # 18 characters and the button against 19 characters without one.
        assert widths[3] == pytest.approx(18 + 1 + 16 / 7, abs=0.8)
        assert widths[4] == pytest.approx(19 + 1, abs=0.8)
        assert widths[3] > widths[4]
        assert widths.get(5, 9.14) < 10

    def test_a_pivot_table_reads_the_column(self, tmp_path: Path) -> None:
        """The pivot source covers the columns in and beside the table."""
        columns = {"T": {"formula": "=A{row}", "in_table": True, "results": [1, 2, 3]}, "U": "=A{row}"}
        pivot = {"Pivot!A3": {"rows": ["price"], "values": [{"field": "T"}, {"field": "U"}]}}
        path = _write(tmp_path / "t.xlsx", columns, table_style="Medium2", pivot_tables=pivot)
        cache = _part(path, "xl/pivotCache/pivotCacheDefinition1.xml")
        assert "A1:D4" in cache
        assert re.findall(r'<cacheField name="([^"]*)"', cache) == ["price", "qty", "T", "U"]
        assert 'ref="A1:C4"' in _part(path, TABLE)

    def test_several_frames_and_their_own_columns(self, tmp_path: Path) -> None:
        """Each frame on a sheet gets its own table with its own calculated column."""
        path = tmp_path / "t.xlsx"
        entry: FormulaColumnOptions = {"formula": "=[@price]*2", "in_table": True}
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "S", {"formula_columns": {"T": entry}}), (_frame(), "S", {"startrow": 6})],
            path,
            table_style="Medium2",
        )
        assert 'ref="A1:C4"' in _part(path, TABLE)
        assert 'ref="A7:B10"' in _part(path, "xl/tables/table2.xml")

    @pytest.mark.parametrize(
        ("options", "message"),
        [
            ({}, "table_style is not set"),
            ({"table_style": "Medium2", "header": False}, "header=False writes no table"),
        ],
    )
    def test_without_a_table_it_is_refused(self, tmp_path: Path, options: dict[str, Any], message: str) -> None:
        """An option that would do nothing raises."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"\['T'\]: 'in_table' .*{message}"):
            _write(tmp_path / "t.xlsx", {"T": {"formula": "=A{row}", "in_table": True}}, **options)

    def test_the_columns_in_the_table_come_first(self, tmp_path: Path) -> None:
        """The table is one block of columns."""
        columns: dict[str, Any] = {"U": "=A{row}", "V": "=1", "T": {"formula": "=A{row}", "in_table": True}}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"\['T'\]: .* before .*'U' is listed first"):
            _write(tmp_path / "t.xlsx", columns, table_style="Medium2")

    def test_constant_memory_skips_it_with_the_table(self, tmp_path: Path) -> None:
        """The warning names both, and no part of either is written."""
        columns = {"T": {"formula": "=A{row}", "in_table": True, "results": [1, 2, 3]}}
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            path = _write(tmp_path / "t.xlsx", columns, table_style="Medium2", constant_memory=True)
        assert any("table_style" in str(w.message) and "formula_columns" in str(w.message) for w in caught)
        assert active_ws(load_workbook(path)).max_column == 2


class TestEntry:
    """What an entry of the mapping may be."""

    @pytest.mark.parametrize(
        ("entry", "error", "message"),
        [
            ({"results": [1, 2, 3]}, xlsxturbo.ConfigurationTypeError, r"\['T'\]: missing 'formula' key"),
            ({"formula": 5}, xlsxturbo.ConfigurationTypeError, r"\['T'\]: 'formula' must be a string, got int"),
            ({"formula": "=1", "in_table": 1}, xlsxturbo.ConfigurationTypeError, r"'in_table' must be a bool, got int"),
            ({"formula": "=1", "result": [1]}, xlsxturbo.ConfigurationError, r"\['T'\].*'result'"),
            (5, xlsxturbo.ConfigurationTypeError, r"\['T'\]: expected a string formula template or a dict, got int"),
        ],
    )
    def test_a_wrong_entry_is_refused(self, tmp_path: Path, entry: Any, error: type[Exception], message: str) -> None:
        """The message names the column."""
        with pytest.raises(error, match=message):
            _write(tmp_path / "t.xlsx", {"T": entry})
