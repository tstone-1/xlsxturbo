"""Numbers and font sizes that make Excel reject the whole file.

The writer puts every digit of a number in the file, and Excel does not open a file
with a cell or chart number of more than 254 characters, or with a cell font outside
1 to 409.55 points. Both limits were measured with Excel 16.0 on 2026-12-26.
"""
from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import active_ws

# The longest that Excel opens, and the next power of ten, which it does not.
OPENS = [1e253, -1e252, 1e-252, -1e-251, 1.2345678901234567e-236]
REFUSED = [1e254, -1e253, 1e-253, -1e-252, 1.2345678901234567e-237, 1e300, 1e-300, 5e-324]


def _part(path: str | Path, name: str) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read(name).decode("utf-8")


class TestCells:
    """A cell is written up to the limit and refused beyond it."""

    @pytest.mark.parametrize("value", OPENS)
    def test_the_longest_numbers_are_written(self, tmp_xlsx: str, value: float) -> None:
        """The control: every number Excel still opens is written unchanged."""
        xlsxturbo.df_to_xlsx(pd.DataFrame({"A": [value]}), tmp_xlsx)
        assert float(active_ws(openpyxl.load_workbook(tmp_xlsx))["A2"].value) == value

    @pytest.mark.parametrize("value", REFUSED)
    @pytest.mark.parametrize("frame", [pd.DataFrame, pl.DataFrame])
    @pytest.mark.parametrize("constant_memory", [False, True])
    def test_a_longer_number_is_refused(
        self, tmp_path: Path, value: float, frame: Any, constant_memory: bool
    ) -> None:
        """The error names the cell, and no file is left behind."""
        out = tmp_path / "out.xlsx"
        df = frame({"A": [1.0, 2.0], "B": [1.0, value]})
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"cell B3: .* write it as text"):
            xlsxturbo.df_to_xlsx(df, str(out), constant_memory=constant_memory)
        assert list(tmp_path.iterdir()) == []

    def test_cells_option_and_second_sheet(self, tmp_xlsx: str) -> None:
        """The ``cells`` option and a later sheet go through the same check."""
        df = pd.DataFrame({"A": [1.0]})
        with pytest.raises(xlsxturbo.ConfigurationError, match="cell D4: the number 1e300 takes 301"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"D4": 1e300})
        bad = pd.DataFrame({"A": [1e-300]})
        with pytest.raises(xlsxturbo.ConfigurationError, match="cell A2: the number 1e-300 takes 302"):
            xlsxturbo.dfs_to_xlsx([(df, "One"), (bad, "Two")], tmp_xlsx)

    @pytest.mark.parametrize("parallel", [False, True])
    def test_csv(self, tmp_path: Path, parallel: bool) -> None:
        """Both CSV converters check, too."""
        source, out = tmp_path / "in.csv", tmp_path / "out.xlsx"
        source.write_text("a,b\n1,1e253\n", encoding="utf-8")
        xlsxturbo.csv_to_xlsx(str(source), str(out), parallel=parallel)
        assert float(active_ws(openpyxl.load_workbook(out))["B2"].value) == 1e253
        out.unlink()
        source.write_text("a,b\n1,1e-300\n", encoding="utf-8")
        with pytest.raises(
            xlsxturbo.ConfigurationError, match=r"row 2, column 2: the number 1e-300 .* as text"
        ):
            xlsxturbo.csv_to_xlsx(str(source), str(out), parallel=parallel)
        assert not out.exists()

    def test_the_advice_works(self, tmp_xlsx: str) -> None:
        """Rounded to 0 or passed as text, the value is written."""
        df = pd.DataFrame({"p": [1e-300]})
        xlsxturbo.df_to_xlsx(df.round(200), tmp_xlsx)
        assert active_ws(openpyxl.load_workbook(tmp_xlsx))["A2"].value == 0
        xlsxturbo.df_to_xlsx(df.astype(str), tmp_xlsx)
        assert active_ws(openpyxl.load_workbook(tmp_xlsx))["A2"].value == "1e-300"


CHART_NUMBERS: dict[str, Any] = {
    "min": lambda v: {"y_axis": {"min": v}},
    "max": lambda v: {"y_axis": {"max": v}},
    "major_unit": lambda v: {"y_axis": {"major_unit": v}},
    "minor_unit": lambda v: {"y_axis": {"minor_unit": v}},
    "crossing": lambda v: {"y_axis": {"crossing": v}},
    "forward": lambda v: {"trendline": {"type": "linear", "forward": v}},
    "backward": lambda v: {"trendline": {"type": "linear", "backward": v}},
    "intercept": lambda v: {"trendline": {"type": "linear", "intercept": v}},
    "value": lambda v: {"y_error_bars": {"type": "fixed", "value": v}},
}


class TestOptions:
    """Options whose number reaches a chart or the page setup."""

    @staticmethod
    def _chart(option: dict[str, Any]) -> dict[str, Any]:
        series: dict[str, Any] = {
            "values_range": "Sheet1!$A$2:$A$4", "categories_range": "Sheet1!$A$2:$A$4",
        }
        axes = {k: v for k, v in option.items() if k.endswith("axis")}
        series.update({k: v for k, v in option.items() if not k.endswith("axis")})
        return {"type": "scatter", "series": [series], **axes}

    @pytest.mark.parametrize("key", CHART_NUMBERS)
    def test_chart_numbers(self, tmp_xlsx: str, key: str) -> None:
        """Every number of a chart is written up to the limit and refused beyond it."""
        df = pd.DataFrame({"A": [1.0, 2.0, 3.0]})
        good: Any = {"D2": self._chart(CHART_NUMBERS[key](1e-252))}
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, charts=good)
        assert f'"{1e-252:.252f}"' in _part(tmp_xlsx, "xl/charts/chart1.xml")
        bad: Any = {"D2": self._chart(CHART_NUMBERS[key](1e-300))}
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"'{key}': the number 1e-300"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, charts=bad)

    def test_chart_layout_and_margin(self, tmp_xlsx: str) -> None:
        """The two options whose own range check lets a tiny number through."""
        df = pd.DataFrame({"A": [1.0]})
        chart: Any = {
            "type": "column", "data_range": "Sheet1!$A$2:$A$2", "title": "T",
            "title_layout": {"x": 1e-300, "y": 0.1},
        }
        with pytest.raises(xlsxturbo.ConfigurationError, match="'x': the number 1e-300"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, charts={"D2": chart})
        with pytest.raises(xlsxturbo.ConfigurationError, match="'left': the number 1e-300"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, page_setup={"margins": {"left": 1e-300}})

    def test_options_excel_reads_stay_allowed(self, tmp_xlsx: str) -> None:
        """Excel opens a rule, a sparkline, a filter and a formula result of this size."""
        df = pd.DataFrame({"A": [1.0, 2.0], "B": [3.0, 4.0]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, autofilter=True,
            filters={"A": {"criteria": "<", "value": 1e300}},
            conditional_formats={
                "A": {"type": "cell", "criteria": ">", "value": 1e300, "format": {"bold": True}}
            },
            validations={"B": {"type": "decimal", "min": 1e-300, "max": 1e300}},
            sparklines={"E2": {"range": "Sheet1!A2:B2", "custom_max": 1e300}},
            formula_columns={"C": {"formula": "=1", "results": [1e300, 1e-300]}},
        )
        assert "<v>1E300</v>" in _part(tmp_xlsx, "xl/worksheets/sheet1.xml")


class TestFontSize:
    """Font sizes Excel does not open a file with."""

    @pytest.mark.parametrize("size", [1, 409, 409.55])
    def test_the_limits_are_written(self, tmp_xlsx: str, size: float) -> None:
        """The control: the smallest and largest size Excel opens."""
        df = pd.DataFrame({"A": [1.0]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={"font_size": size})
        assert f'<sz val="{size}"/>' in _part(tmp_xlsx, "xl/styles.xml")

    @pytest.mark.parametrize("size", [0, 0.99, 409.6, 500])
    @pytest.mark.parametrize("option", ["header_format", "column_formats", "cells"])
    def test_a_cell_font_outside_them_is_refused(
        self, tmp_xlsx: str, size: float, option: str
    ) -> None:
        """Each option that makes a cell format checks the size."""
        options: dict[str, Any] = {
            "header_format": {"font_size": size},
            "column_formats": {"A": {"font_size": size}},
            "cells": {"C1": {"value": 1, "format": {"font_size": size}}},
        }
        kwargs: Any = {option: options[option]}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"'font_size' must be from 1 to 409\.55"):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"A": [1.0]}), tmp_xlsx, **kwargs)

    def test_rich_text_and_notes(self, tmp_xlsx: str) -> None:
        """Excel opens any size there, but not a long number."""
        df = pd.DataFrame({"A": [1.0]})
        for size in (0.5, 500, 1e-300):
            options: dict[str, Any] = {
                "rich_text": {"C1": [("a", {"font_size": size}), "b"]},
                "comments": {"C1": {"text": "a", "font_size": size}},
            }
            for key, value in options.items():
                kwargs: Any = {key: value}
                if size == 1e-300:
                    with pytest.raises(xlsxturbo.ConfigurationError, match="the number 1e-300"):
                        xlsxturbo.df_to_xlsx(df, tmp_xlsx, **kwargs)
                else:
                    xlsxturbo.df_to_xlsx(df, tmp_xlsx, **kwargs)

    @pytest.mark.parametrize(("size", "opens"), [
        (0, True), (0.99, False), (1, True), (4000, True), (4001, False),
    ])
    def test_textbox(self, tmp_xlsx: str, size: float, opens: bool) -> None:
        """A textbox has a wider range, and Excel opens 0."""
        df = pd.DataFrame({"A": [1.0]})
        box: Any = {"C1": {"text": "a", "font": {"size": size}}}
        if opens:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, textboxes=box)
        else:
            with pytest.raises(xlsxturbo.ConfigurationError, match="must be in the range 1-4000"):
                xlsxturbo.df_to_xlsx(df, tmp_xlsx, textboxes=box)
