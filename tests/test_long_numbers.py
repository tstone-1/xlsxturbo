"""Numbers and font sizes that make Excel reject the whole file.

Excel does not open a file with a chart, margin, cell or font number of more than 254
characters. The writer uses the exponent form since 0.108.0 (#253, #260), so each of them
takes any number. What Excel still refuses, measured with Excel 16.0 on 2026-12-26 and -30:
a cell font outside 1 to 409.55 points, a denormal in a cell rule, a validation or a
sparkline, a cell rule beyond Excel's largest number, and a line weight over 1584 points.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import polars as pl
import pytest
import xlsxturbo

# Beyond 254 characters written out, up to the largest and smallest double.
EXTREME = [1e254, -1e253, 1e-253, -1e-252, 1.2345678901234567e-237, 1e300, 1e-300, 1.7976931348623157e308, 5e-324]


def _part(path: str | Path, name: str) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read(name).decode("utf-8")


class TestCells:
    """A cell holds every number, in the short form Excel itself writes."""

    @pytest.mark.parametrize("value", [1e253, 0.003, 1e16, *EXTREME])
    @pytest.mark.parametrize("frame", [pd.DataFrame, pl.DataFrame])
    @pytest.mark.parametrize("constant_memory", [False, True])
    def test_written_short_and_unchanged(
        self, tmp_xlsx: str, value: float, frame: Any, constant_memory: bool
    ) -> None:
        """The text reads back as the same double."""
        xlsxturbo.df_to_xlsx(frame({"A": [value]}), tmp_xlsx, constant_memory=constant_memory)
        texts = re.findall(r'<c r="A2"[^>]*><v>([^<]*)</v>', _part(tmp_xlsx, "xl/worksheets/sheet1.xml"))
        assert [float(text) for text in texts] == [value]
        assert len(texts[0]) < 30

    def test_cells_option_and_second_sheet(self, tmp_xlsx: str) -> None:
        """The ``cells`` option and a later sheet write the same form."""
        df = pd.DataFrame({"A": [1.0]})
        entry: Any = {"cells": {"D4": 1e300}}
        xlsxturbo.dfs_to_xlsx([(df, "One"), (pd.DataFrame({"A": [1e-300]}), "Two", entry)], tmp_xlsx)
        sheet = openpyxl.load_workbook(tmp_xlsx)["Two"]
        assert (sheet["A2"].value, sheet["D4"].value) == (1e-300, 1e300)

    @pytest.mark.parametrize("parallel", [False, True])
    @pytest.mark.parametrize("streaming", [False, True])
    def test_csv(self, tmp_path: Path, parallel: bool, streaming: bool) -> None:
        """Both parsers preserve the numbers in ordinary and streamed exports."""
        source, out = tmp_path / "in.csv", tmp_path / "out.xlsx"
        source.write_text("a,b\n1e300,1e-300\n", encoding="utf-8")
        xlsxturbo.csv_to_xlsx(str(source), str(out), parallel=parallel, streaming=streaming)
        texts = re.findall(r"<v>([^<]*E[^<]*)</v>", _part(out, "xl/worksheets/sheet1.xml"))
        assert [float(text) for text in texts] == [1e300, 1e-300]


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
        """Every number of a chart is written in the short form."""
        df = pd.DataFrame({"A": [1.0, 2.0, 3.0]})
        for value in (1e-300, 1e300, 1.7976931348623157e308, 5e-324):
            chart: Any = {"D2": self._chart(CHART_NUMBERS[key](value))}
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, charts=chart)
            texts = re.findall(r'val="([^"]*E[-+][^"]*)"', _part(tmp_xlsx, "xl/charts/chart1.xml"))
            assert [float(text) for text in texts] == [value]
            assert len(texts[0]) < 30

    def test_chart_layout_and_margin(self, tmp_xlsx: str) -> None:
        """The two options with a range of their own take a tiny number, too."""
        df = pd.DataFrame({"A": [1.0]})
        chart: Any = {
            "type": "column", "data_range": "Sheet1!$A$2:$A$2", "title": "T",
            "title_layout": {"x": 1e-300, "y": 0.1},
        }
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, charts={"D2": chart}, page_setup={"margins": {"left": 1e-300}})
        x = re.search(r'<c:x val="([^"]*)"', _part(tmp_xlsx, "xl/charts/chart1.xml"))
        left = re.search(r'<pageMargins left="([^"]*)"', _part(tmp_xlsx, "xl/worksheets/sheet1.xml"))
        assert x
        assert left
        assert (x[1], left[1]) == ("1E-300", "1E-300")

    @pytest.mark.parametrize("value", [5e-324, -1e-310, 2.225e-308])
    def test_a_denormal_is_written_as_zero(self, tmp_xlsx: str, value: float) -> None:
        """Excel does not open a rule, a validation or a sparkline with one."""
        rule: Any = {"type": "cell", "format": {"bold": True}}
        sheet = self._bounds(tmp_xlsx, value, rule)
        assert re.findall(r"<formula>([^<]*)", sheet) == ["0", "0", "1"]
        assert re.findall(r"<formula1>([^<]*)", sheet) == ["0"]
        assert 'manualMax="0"' in sheet
        assert 'manualMin="0"' in sheet
        assert 'lineWeight="0"' in sheet

    def test_the_smallest_normal_number_is_kept(self, tmp_xlsx: str) -> None:
        """The control: Excel opens it in each of these places."""
        value = 2.2250738585072014e-308
        sheet = self._bounds(tmp_xlsx, value, {"type": "cell", "format": {"bold": True}})
        texts = re.findall(r"<formula>([^<]*)", sheet) + re.findall(r"<formula1>([^<]*)", sheet)
        texts += re.findall(r'(?:manualMax|manualMin|lineWeight)="([^"]*)"', sheet)
        assert [float(text) for text in texts] == [value, value, 1, value, value, value, value]

    @staticmethod
    def _bounds(path: str, value: float, rule: dict[str, Any]) -> str:
        """The sheet with ``value`` in two rules, a validation and a sparkline."""
        rules: dict[str, Any] = {
            "A": {**rule, "criteria": ">", "value": value},
            "B": {**rule, "criteria": "between", "min_value": value, "max_value": 1},
        }
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"A": [1.0], "B": [1.0], "C": [1.0]}), path,
            conditional_formats=rules,
            validations={"C": {"type": "decimal", "min": value}},
            sparklines={"E2": {
                "range": "Sheet1!A2:C2", "custom_max": value, "custom_min": value, "line_weight": abs(value),
            }},
        )
        return _part(path, "xl/worksheets/sheet1.xml")

    @pytest.mark.parametrize("rule", [
        {"criteria": ">", "value": 1e308},
        {"criteria": "between", "min_value": 0, "max_value": 1e308},
        {"criteria": "not_between", "min_value": -1e308, "max_value": 0},
    ])
    def test_a_rule_beyond_excels_largest_number_is_refused(self, tmp_xlsx: str, rule: dict[str, Any]) -> None:
        """The largest number itself is written."""
        df = pd.DataFrame({"A": [1.0]})
        entry: Any = {"type": "cell", "format": {"bold": True}, **rule}
        with pytest.raises(xlsxturbo.ConfigurationError, match="beyond Excel's largest number"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={"A": entry})
        entry = {k: 9.99999999999999e307 if v == 1e308 else -9.99999999999999e307 if v == -1e308 else v
                 for k, v in entry.items()}
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={"A": entry})
        assert "E+307</formula>" in _part(tmp_xlsx, "xl/worksheets/sheet1.xml")

    def test_line_weight(self, tmp_xlsx: str) -> None:
        """Excel opens a sparkline of up to 1584 points."""
        df = pd.DataFrame({"A": [1.0]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, sparklines={"E2": {"range": "Sheet1!A2:A2", "line_weight": 1584}})
        assert 'lineWeight="1584"' in _part(tmp_xlsx, "xl/worksheets/sheet1.xml")
        with pytest.raises(xlsxturbo.ConfigurationError, match="'line_weight' must be at most 1584 points"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, sparklines={"E2": {"range": "Sheet1!A2:A2", "line_weight": 1584.5}})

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
        """Excel opens any size there."""
        df = pd.DataFrame({"A": [1.0]})
        for size in (0.5, 500, 1e-300):
            options: dict[str, Any] = {
                "rich_text": {"C1": [("a", {"font_size": size}), "b"]},
                "comments": {"C1": {"text": "a", "font_size": size}},
            }
            for key, value in options.items():
                kwargs: Any = {key: value}
                xlsxturbo.df_to_xlsx(df, tmp_xlsx, **kwargs)
                part = "xl/comments1.xml" if key == "comments" else "xl/sharedStrings.xml"
                sizes = [float(text) for text in re.findall(r'<sz val="([^"]*)"', _part(tmp_xlsx, part))]
                assert size in sizes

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
