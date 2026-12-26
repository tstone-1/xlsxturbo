"""Tests for ``chartsheets``: sheets that hold one chart and no cells.

The workbook-level option of both entry points. The tests read the written parts:
the tab order and the active sheet come from ``xl/workbook.xml``, and the parts of
the sheets are found through its relationships, because their numbers follow the
tab order.
"""

from __future__ import annotations

import re
import zipfile
from collections import UserDict
from typing import TYPE_CHECKING, Any

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import load_workbook

if TYPE_CHECKING:
    from pathlib import Path

    from xlsxturbo.types import ChartsheetOptions

WORKBOOK = "xl/workbook.xml"


def _frame() -> pd.DataFrame:
    return pd.DataFrame({"Month": ["Jan", "Feb", "Mar"], "Sales": [120, 145, 160]})


def _chart(sheet: str = "Data", **extra: Any) -> Any:
    return {
        "type": "column",
        "values_range": f"{sheet}!$B$2:$B$4",
        "categories_range": f"{sheet}!$A$2:$A$4",
        **extra,
    }


def _part(path: Path, part: str) -> str:
    with zipfile.ZipFile(path) as zf:
        return zf.read(part).decode("utf-8")


def _tabs(path: Path) -> list[str]:
    """The sheet names in tab order."""
    return re.findall(r'<sheet name="([^"]*)"', _part(path, WORKBOOK))


def _active(path: Path) -> str:
    """The sheet Excel opens on."""
    match = re.search(r'activeTab="(\d+)"', _part(path, WORKBOOK))
    return _tabs(path)[int(match[1]) if match else 0]


def _sheet_part(path: Path, name: str) -> str:
    """The archive name of the part of one sheet."""
    rel = re.search(rf'<sheet name="{re.escape(name)}"[^>]*r:id="([^"]+)"', _part(path, WORKBOOK))
    assert rel
    tags = re.findall(r"<Relationship [^>]*>", _part(path, "xl/_rels/workbook.xml.rels"))
    target = next(re.search(r'Target="([^"]+)"', tag) for tag in tags if f'Id="{rel[1]}"' in tag)
    assert target
    return "xl/" + target[1]


def _write(path: Path, chartsheets: Any, sheets: list[Any] | None = None, **options: Any) -> None:
    xlsxturbo.dfs_to_xlsx(sheets or [(_frame(), "Data"), (_frame(), "More")], path, chartsheets=chartsheets, **options)


class TestChartsheet:
    """What one entry writes."""

    @pytest.mark.parametrize("constant_memory", [False, True])
    @pytest.mark.parametrize("multi", [False, True])
    def test_the_sheet_holds_the_chart(self, multi: bool, constant_memory: bool, tmp_path: Path) -> None:
        """Both entry points write a chartsheet part with the chart, and the data stays."""
        path = tmp_path / "c.xlsx"
        chartsheets: dict[str, Any] = {"Overview": {"chart": _chart(title="Sales by month")}}
        if multi:
            xlsxturbo.dfs_to_xlsx([(_frame(), "Data")], path, chartsheets=chartsheets, constant_memory=constant_memory)
        else:
            xlsxturbo.df_to_xlsx(
                _frame(), path, sheet_name="Data", chartsheets=chartsheets, constant_memory=constant_memory
            )
        assert _tabs(path) == ["Data", "Overview"]
        assert _active(path) == "Data"
        assert _sheet_part(path, "Overview").startswith("xl/chartsheets/")
        chart = _part(path, "xl/charts/chart1.xml")
        assert "<c:f>Data!$B$2:$B$4</c:f>" in chart
        assert "<a:t>Sales by month</a:t>" in chart
        assert "<xdr:absoluteAnchor>" in _part(path, "xl/drawings/drawing1.xml")
        assert [c.value for c in load_workbook(str(path))["Data"]["B"]] == ["Sales", 120, 145, 160]

    def test_defaults_write_no_setting(self, tmp_path: Path) -> None:
        """Without the optional keys the sheet has no colour, no fitting and is not selected."""
        path = tmp_path / "c.xlsx"
        _write(path, {"Overview": {"chart": _chart()}})
        xml = _part(path, _sheet_part(path, "Overview"))
        assert "tabColor" not in xml
        assert "zoomToFit" not in xml
        assert "tabSelected" not in xml

    def test_tab_color_and_zoom_to_fit(self, tmp_path: Path) -> None:
        """Both settings reach the chartsheet and only the chartsheet."""
        path = tmp_path / "c.xlsx"
        _write(path, {"Overview": {"chart": _chart(), "tab_color": "#1F77B4", "zoom_to_fit": True}})
        xml = _part(path, _sheet_part(path, "Overview"))
        assert '<tabColor rgb="FF1F77B4"/>' in xml
        assert 'zoomToFit="1"' in xml
        assert "tabColor" not in _part(path, _sheet_part(path, "Data"))

    @pytest.mark.parametrize("empty", [None, {}])
    def test_nothing_asked_for_writes_nothing(self, empty: Any, tmp_path: Path) -> None:
        """None and an empty dict add no sheet."""
        path = tmp_path / "c.xlsx"
        _write(path, empty)
        assert _tabs(path) == ["Data", "More"]

    def test_none_keys_mean_not_set(self, tmp_path: Path) -> None:
        """An optional key set to None is left out, in the entry and in its chart."""
        path = tmp_path / "c.xlsx"
        entry = {"chart": _chart(width=None), "position": None, "active": None, "tab_color": None, "zoom_to_fit": None}
        _write(path, {"Overview": entry})
        assert _tabs(path) == ["Data", "More", "Overview"]
        assert _active(path) == "Data"

    def test_any_mapping_is_accepted(self, tmp_path: Path) -> None:
        """A mapping that is no dict works at every level."""
        path = tmp_path / "c.xlsx"
        _write(path, UserDict({"Overview": UserDict({"chart": UserDict(_chart()), "position": "first"})}))
        assert _tabs(path) == ["Overview", "Data", "More"]

    def test_the_shape_type_checks(self, tmp_path: Path) -> None:
        """The published shape describes a dict the runtime takes."""
        sheet: ChartsheetOptions = {
            "chart": {"type": "line", "values_range": "Data!$B$2:$B$4"},
            "position": "first",
            "active": True,
            "tab_color": "red",
            "zoom_to_fit": True,
        }
        path = tmp_path / "c.xlsx"
        _write(path, {"Overview": sheet})
        assert _active(path) == "Overview"

    def test_a_chart_on_a_sheet_beside_it(self, tmp_path: Path) -> None:
        """`charts` and `chartsheets` in one call each keep their own chart."""
        path = tmp_path / "c.xlsx"
        xlsxturbo.df_to_xlsx(
            _frame(),
            path,
            sheet_name="Data",
            charts={"D2": _chart(title="On the sheet")},
            chartsheets={"Overview": {"chart": _chart(title="On its own"), "position": "first"}},
        )
        for name, title in (("Data", "On the sheet"), ("Overview", "On its own")):
            part = _sheet_part(path, name)
            folder, file = part.rsplit("/", 1)
            drawing = re.search(r"drawings/(drawing\d+\.xml)", _part(path, f"{folder}/_rels/{file}.rels"))
            assert drawing
            chart = re.search(r"charts/(chart\d+\.xml)", _part(path, f"xl/drawings/_rels/{drawing[1]}.rels"))
            assert chart
            assert f"<a:t>{title}</a:t>" in _part(path, f"xl/charts/{chart[1]}")


class TestOrder:
    """Where the tabs go, and which sheet Excel opens on."""

    @pytest.mark.parametrize("constant_memory", [False, True])
    def test_first_and_last_keep_dict_order(self, constant_memory: bool, tmp_path: Path) -> None:
        """Each group keeps its dict order, however the two are mixed."""
        path = tmp_path / "c.xlsx"
        entries = {
            "Z1": {"chart": _chart(), "position": "last"},
            "A1st": {"chart": _chart(), "position": "first"},
            "Z2": {"chart": _chart()},
            "A2nd": {"chart": _chart(), "position": "first"},
            "A3rd": {"chart": _chart(), "position": "first"},
        }
        _write(path, entries, constant_memory=constant_memory)
        assert _tabs(path) == ["A1st", "A2nd", "A3rd", "Data", "More", "Z1", "Z2"]
        assert _active(path) == "A1st"
        book = load_workbook(str(path))
        for sheet in ("Data", "More"):
            assert [c.value for c in book[sheet]["A"]] == ["Month", "Jan", "Feb", "Mar"]

    def test_last_goes_behind_a_pivot_sheet(self, tmp_path: Path) -> None:
        """The sheet a pivot table creates is one of the other sheets."""
        path = tmp_path / "c.xlsx"
        xlsxturbo.df_to_xlsx(
            _frame(),
            path,
            sheet_name="Data",
            pivot_tables={"Pivot!A3": {"rows": ["Month"], "values": ["Sales"]}},
            chartsheets={
                "End": {"chart": _chart()},
                "Start": {"chart": _chart(), "position": "first"},
            },
        )
        assert _tabs(path) == ["Start", "Data", "Pivot", "End"]

    def test_an_active_data_sheet_wins_over_the_first_position(self, tmp_path: Path) -> None:
        """The first tab is the active one only when no sheet sets `active`."""
        path = tmp_path / "c.xlsx"
        sheets = [(_frame(), "Data"), (_frame(), "More", {"sheet_view": {"active": True}})]
        _write(path, {"Overview": {"chart": _chart(), "position": "first"}}, sheets)
        assert _active(path) == "More"
        assert "tabSelected" not in _part(path, _sheet_part(path, "Overview"))

    def test_active_in_last_position(self, tmp_path: Path) -> None:
        """Excel opens on a chartsheet behind the data, and no other tab is selected."""
        path = tmp_path / "c.xlsx"
        _write(path, {"Overview": {"chart": _chart(), "active": True}})
        assert _active(path) == "Overview"
        assert 'tabSelected="1"' in _part(path, _sheet_part(path, "Overview"))
        assert "tabSelected" not in _part(path, _sheet_part(path, "Data"))

    def test_the_first_tab_is_counted_with_the_chartsheets(self, tmp_path: Path) -> None:
        """`first_tab` still names its sheet when a chartsheet moved in front of it."""
        path = tmp_path / "c.xlsx"
        sheets = [(_frame(), "Data"), (_frame(), "More", {"sheet_view": {"first_tab": True}})]
        _write(path, {"Overview": {"chart": _chart(), "position": "first"}}, sheets)
        assert 'firstSheet="2"' in _part(path, WORKBOOK)

    @pytest.mark.parametrize("entry", [{"position": "first"}, {"active": True}])
    def test_the_data_sheet_may_be_hidden_behind_an_active_chartsheet(
        self, entry: dict[str, Any], tmp_path: Path
    ) -> None:
        """df_to_xlsx can hide its one sheet when the chartsheet is the active one."""
        chartsheets: Any = {"Overview": {"chart": _chart(), **entry}}
        path = tmp_path / "c.xlsx"
        xlsxturbo.df_to_xlsx(
            _frame(),
            path,
            sheet_name="Data",
            sheet_view={"hidden": True},
            chartsheets=chartsheets,
        )
        assert re.search(r'<sheet name="Data"[^>]*state="hidden"', _part(path, WORKBOOK))
        assert _active(path) == "Overview"

    def test_defined_and_print_names_follow_their_sheet(self, tmp_path: Path) -> None:
        """The index in a sheet-local name counts the chartsheet in front."""
        path = tmp_path / "c.xlsx"
        _write(
            path,
            {"Overview": {"chart": _chart(), "position": "first"}},
            [(_frame(), "Data", {"page_setup": {"print_area": "A1:B2"}})],
            defined_names={"Data!Local": "=Data!$A$1"},
        )
        xml = _part(path, WORKBOOK)
        assert '<definedName name="Local" localSheetId="1">Data!$A$1</definedName>' in xml
        assert '<definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$1:$B$2</definedName>' in xml


class TestRefused:
    """What raises, and what the message names."""

    @pytest.mark.parametrize(
        ("entry", "error", "message"),
        [
            ({}, xlsxturbo.ConfigurationError, "chartsheets['Overview']: missing 'chart' key"),
            ({"chart": None}, xlsxturbo.ConfigurationError, "chartsheets['Overview']: missing 'chart' key"),
            (5, xlsxturbo.ConfigurationTypeError, "chartsheets['Overview']: expected dict, got int"),
            (
                {"chart": 5},
                xlsxturbo.ConfigurationTypeError,
                "chartsheets['Overview']: 'chart': expected dict, got int",
            ),
            ({"chart": {}}, xlsxturbo.ConfigurationError, "chartsheets['Overview']: 'chart': missing 'type' key"),
            (
                {"chart": _chart(), "color": "red"},
                xlsxturbo.ConfigurationError,
                "chartsheets['Overview']: unknown option 'color'. Valid: chart, position, active, tab_color, zoom_to",
            ),
            (
                {"chart": _chart(colour="red")},
                xlsxturbo.ConfigurationError,
                "chartsheets['Overview']: 'chart': unknown option 'colour'",
            ),
            (
                {"chart": _chart(style=99)},
                xlsxturbo.ConfigurationError,
                "chartsheets['Overview']: 'chart': 'style' must be in the range 1-48, got 99",
            ),
            (
                {"chart": _chart(), "position": "front"},
                xlsxturbo.ConfigurationError,
                "chartsheets['Overview']: 'position' must be 'first' or 'last', got 'front'",
            ),
            (
                {"chart": _chart(), "position": 1},
                xlsxturbo.ConfigurationTypeError,
                "chartsheets['Overview']: 'position' must be a string, got int",
            ),
            (
                {"chart": _chart(), "active": 1},
                xlsxturbo.ConfigurationTypeError,
                "chartsheets['Overview']: 'active' must be a bool, got int",
            ),
            (
                {"chart": _chart(), "zoom_to_fit": "yes"},
                xlsxturbo.ConfigurationTypeError,
                "chartsheets['Overview']: 'zoom_to_fit' must be a bool, got str",
            ),
            (
                {"chart": _chart(), "tab_color": "nocolor"},
                xlsxturbo.ConfigurationError,
                "chartsheets['Overview']: 'tab_color': ",
            ),
        ],
    )
    def test_a_bad_entry(self, entry: Any, error: type[Exception], message: str, tmp_path: Path) -> None:
        """Each message names the option, the sheet and the key; no file is left."""
        path = tmp_path / "bad.xlsx"
        with pytest.raises(error) as caught:
            _write(path, {"Overview": entry})
        assert message in str(caught.value)
        assert not path.exists()

    @pytest.mark.parametrize(
        ("key", "value"),
        [
            ("width", 600),
            ("height", 400),
            ("x_offset", 5),
            ("y_offset", 5),
            ("scale_width", 2.0),
            ("scale_height", 2.0),
            ("object_movement", "move_and_size"),
        ],
    )
    def test_keys_that_place_a_chart_over_cells(self, key: str, value: Any, tmp_path: Path) -> None:
        """The chart fills its sheet, so a size or place would have no effect."""
        message = f"chartsheets['Overview']: 'chart': '{key}' cannot be used here"
        with pytest.raises(xlsxturbo.ConfigurationError, match=re.escape(message)):
            _write(tmp_path / "bad.xlsx", {"Overview": {"chart": _chart(**{key: value})}})
        with pytest.raises(xlsxturbo.ConfigurationError, match="unknown option 'colour'") as caught:
            _write(tmp_path / "bad.xlsx", {"Overview": {"chart": _chart(colour="red")}})
        assert f", {key}," not in str(caught.value)
        # The control: the same chart dict is valid on a worksheet.
        xlsxturbo.df_to_xlsx(_frame(), tmp_path / "ok.xlsx", sheet_name="Data", charts={"D2": _chart(**{key: value})})

    @pytest.mark.parametrize(
        ("name", "taken"),
        [("Data", "Data"), ("dAtA", "Data"), ("pivot", "Pivot")],
    )
    def test_a_name_another_sheet_has(self, name: str, taken: str, tmp_path: Path) -> None:
        """The check ignores case, as Excel does, and covers a pivot table's sheet."""
        message = f"chartsheets['{name}']: the workbook already has a sheet named '{taken}'"
        with pytest.raises(xlsxturbo.ConfigurationError, match=re.escape(message)):
            xlsxturbo.df_to_xlsx(
                _frame(),
                tmp_path / "bad.xlsx",
                sheet_name="Data",
                pivot_tables={"Pivot!A3": {"rows": ["Month"], "values": ["Sales"]}},
                chartsheets={name: {"chart": _chart()}},
            )

    @pytest.mark.parametrize("multi", [False, True])
    @pytest.mark.parametrize(
        "names",
        [
            {"My Chart!Local": "=Data!$A$1"},
            {"'My Chart'!Local": "=Data!$A$1"},
            {"Total": "='My Chart'!$A$1"},
            {"Total": "='my chart'!$A$1"},
        ],
    )
    def test_a_defined_name_on_a_chartsheet(self, names: dict[str, str], multi: bool, tmp_path: Path) -> None:
        """Excel does not open a file with one."""
        path = tmp_path / "bad.xlsx"
        options: Any = {"defined_names": names, "chartsheets": {"My Chart": {"chart": _chart()}}}
        write: Any = xlsxturbo.dfs_to_xlsx if multi else xlsxturbo.df_to_xlsx
        first: Any = [(_frame(), "Data")] if multi else _frame()
        with pytest.raises(xlsxturbo.WorkbookValidationError, match="is a chartsheet, which has no cells"):
            write(first, path, **options)
        assert not path.exists()

    def test_two_chartsheets_whose_names_differ_in_case(self, tmp_path: Path) -> None:
        """Python keeps two keys that are one sheet name to Excel."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="already has a sheet named 'Über'"):
            _write(tmp_path / "bad.xlsx", {"Über": {"chart": _chart()}, "ÜBER": {"chart": _chart()}})

    @pytest.mark.parametrize("name", ["", "a/b", "x" * 32])
    def test_a_name_excel_refuses(self, name: str, tmp_path: Path) -> None:
        """An invalid sheet name is a configuration error that names the option."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=re.escape(f"chartsheets['{name}']: ")):
            _write(tmp_path / "bad.xlsx", {name: {"chart": _chart()}})

    @pytest.mark.parametrize(
        ("chartsheets", "views", "message"),
        [
            (
                {"One": {"active": True}, "Two": {"active": True}},
                [None],
                "chartsheets: 'active' is True on sheets 'One' and 'Two'",
            ),
            (
                {"One": {"active": True}},
                [{"active": True}],
                "chartsheets: 'active' is True on sheets 'S0' and 'One'",
            ),
            (
                {"One": {"active": True, "position": "first"}},
                [None, {"active": True}],
                "sheet_view: 'active' is True on sheets 'One' and 'S1'",
            ),
            (
                {"One": {"active": False, "position": "first"}},
                [None],
                "chartsheets: sheet 'One' sets active=False, but with no sheet set active=True the first sheet",
            ),
            ({"One": {}}, [{"hidden": True}], "sheet_view: sheet 'S0' is hidden, and with no sheet set active=True"),
        ],
    )
    def test_one_sheet_is_active(self, chartsheets: Any, views: list[Any], message: str, tmp_path: Path) -> None:
        """The rules for the active sheet count the chartsheets in tab order."""
        path = tmp_path / "bad.xlsx"
        entries = [
            (_frame(), f"S{i}") if view is None else (_frame(), f"S{i}", {"sheet_view": view})
            for i, view in enumerate(views)
        ]
        with pytest.raises(xlsxturbo.WorkbookValidationError, match=re.escape(message)):
            _write(path, {name: {"chart": _chart("S0"), **entry} for name, entry in chartsheets.items()}, entries)
        assert not path.exists()

    def test_df_to_xlsx_checks_the_active_sheet_too(self, tmp_path: Path) -> None:
        """The single-sheet function runs the same check, without a sheet_view."""
        with pytest.raises(xlsxturbo.WorkbookValidationError, match="'active' is True on sheets 'One' and 'Two'"):
            xlsxturbo.df_to_xlsx(
                _frame(),
                tmp_path / "bad.xlsx",
                sheet_name="Data",
                chartsheets={
                    "One": {"chart": _chart(), "active": True},
                    "Two": {"chart": _chart(), "active": True},
                },
            )

    def test_not_a_per_sheet_option(self, tmp_path: Path) -> None:
        """A per-sheet dict refuses it: it belongs to the workbook."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="chartsheets"):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "Data", {"chartsheets": {"Overview": {"chart": _chart()}}})],  # type: ignore[list-item]
                tmp_path / "bad.xlsx",
            )
