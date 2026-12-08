"""Tests for the data validation feature (dropdown lists, numeric ranges, messages)."""

from __future__ import annotations

import datetime as dt
import re
import sys
import zipfile
from typing import Any

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook


class TestValidations:
    """Tests for data validation feature (v0.10.0)."""

    @pytest.mark.parametrize(("field", "attribute"), [("input_title", "promptTitle"), ("error_title", "errorTitle")])
    @pytest.mark.parametrize("with_message", [False, True])
    def test_validation_title_without_message_is_preserved(
        self, tmp_xlsx: str, field: str, attribute: str, with_message: bool,
    ) -> None:
        """Each title is independent of its optional message."""
        config: Any = {"type": "whole_number", "min": 0, "max": 1, field: "Synthetic title"}
        if with_message:
            config[field.replace("title", "message")] = "Synthetic message"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})
        wb = load_workbook(tmp_xlsx)
        validation = active_ws(wb).data_validations.dataValidation[0]
        assert getattr(validation, attribute) == "Synthetic title"
        assert validation.formula1 == "0"
        assert validation.formula2 == "1"
        wb.close()

    @pytest.mark.parametrize("field", ["input_title", "error_title"])
    @pytest.mark.parametrize("with_message", [False, True])
    def test_validation_titles_always_validate_types(self, tmp_xlsx: str, field: str, with_message: bool) -> None:
        """Omitting a message cannot bypass validation of the title."""
        config: Any = {"type": "whole_number", field: 123}
        if with_message:
            config[field.replace("title", "message")] = "Synthetic message"
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"validations\['a'\].*{field}.*string"):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})

    @pytest.mark.parametrize("field", ["min", "max"])
    @pytest.mark.parametrize("value", [float("nan"), float("inf"), float("-inf")])
    def test_decimal_validation_requires_finite_bounds(self, tmp_xlsx: str, field: str, value: float) -> None:
        """Non-finite bounds must not become validation formulas."""
        config: Any = {"type": "decimal", field: value}
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"validations\['a'\].*{field}.*finite"):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})

    @pytest.mark.parametrize("field", ["min", "max"])
    @pytest.mark.parametrize("value", [False, True])
    def test_whole_number_validation_rejects_bool_bounds(self, tmp_xlsx: str, field: str, value: bool) -> None:
        """Booleans do not become zero/one numeric bounds."""
        config: Any = {"type": "whole_number", field: value}
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"validations\['a'\].*{field}.*bool"):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})

    @pytest.mark.parametrize("kind", ["decimal", "whole_number"])
    def test_finite_zero_one_bounds_are_preserved(self, tmp_xlsx: str, kind: str) -> None:
        """The invalid-number screen keeps ordinary finite bounds working."""
        config: Any = {"type": kind, "min": 0, "max": 1}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})
        wb = load_workbook(tmp_xlsx)
        validation = active_ws(wb).data_validations.dataValidation[0]
        assert validation.formula1 == "0"
        assert validation.formula2 == "1"
        wb.close()

    @pytest.mark.parametrize(
        ("kind", "bound"),
        [("whole_number", 7), ("decimal", 0.5), ("text_length", 3)],
    )
    @pytest.mark.parametrize(
        ("field", "operator"),
        [("min", "greaterThanOrEqual"), ("max", "lessThanOrEqual")],
    )
    def test_one_bound_writes_a_one_sided_rule(
        self, tmp_xlsx: str, kind: str, bound: float, field: str, operator: str,
    ) -> None:
        """Only ``min`` or only ``max`` writes one formula, with no stand-in for the other.

        The stand-in for a missing decimal bound was ``f64::MAX``, written as a
        309-digit number above Excel's largest, and Excel refused to open the file.
        """
        config: Any = {"type": kind, field: bound}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})
        wb = load_workbook(tmp_xlsx)
        dv = active_ws(wb).data_validations.dataValidation[0]
        assert dv.operator == operator
        assert dv.formula1 == str(bound)
        assert dv.formula2 is None
        wb.close()

    def test_decimal_without_bounds_is_refused(self, tmp_xlsx: str) -> None:
        """A decimal rule with no bound has no value Excel can open, so it is refused."""
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=r"validations\['a'\]: decimal validation requires 'min', 'max' or both",
        ):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": {"type": "decimal"}})

    @pytest.mark.parametrize(
        ("kind", "low", "high"),
        [("whole_number", "-2147483648", "2147483647"), ("text_length", "0", "4294967295")],
    )
    def test_no_bounds_keeps_the_full_range(self, tmp_xlsx: str, kind: str, low: str, high: str) -> None:
        """Without bounds these two keep their full-range rule, which Excel opens."""
        config: Any = {"type": kind}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})
        wb = load_workbook(tmp_xlsx)
        dv = active_ws(wb).data_validations.dataValidation[0]
        assert (dv.operator, dv.formula1, dv.formula2) == (None, low, high)
        wb.close()

    @pytest.mark.parametrize(("values", "index"), [(["Smith, John", "c"], 0), (["a", "b", "1,5"], 2)])
    def test_list_value_with_a_comma_is_refused(self, tmp_xlsx: str, values: list[str], index: int) -> None:
        """Excel splits an inline list at commas, so the value would become several entries."""
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=rf"validations\['a'\]: 'values' item {index} .* contains a comma",
        ):
            xlsxturbo.df_to_xlsx(
                pd.DataFrame({"a": ["x"]}), tmp_xlsx, validations={"a": {"type": "list", "values": values}},
            )

    def test_list_value_with_a_space_is_written(self, tmp_xlsx: str) -> None:
        """Control for the comma check: other punctuation and spaces pass through."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"a": ["x"]}), tmp_xlsx, validations={"a": {"type": "list", "values": ["a b", "c;d"]}},
        )
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb).data_validations.dataValidation[0].formula1 == '"a b,c;d"'
        wb.close()

    def test_empty_list_is_refused(self, tmp_xlsx: str) -> None:
        """A dropdown with no entries is a rule nothing can satisfy."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"validations\['a'\]: 'values' must not be empty"):
            xlsxturbo.df_to_xlsx(
                pd.DataFrame({"a": ["x"]}), tmp_xlsx, validations={"a": {"type": "list", "values": []}},
            )

    def test_list_validation(self, tmp_xlsx: str) -> None:
        """Verify dropdown list validation."""
        df = pd.DataFrame({"Status": ["Open", "Closed"], "Value": [1, 2]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            validations={"Status": {"type": "list", "values": ["Open", "Closed", "Pending"]}},
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        (dv,) = ws.data_validations.dataValidation
        # The type, every dropdown value in order, and the data rows of Status only.
        assert dv.type == "list"
        assert dv.formula1 == '"Open,Closed,Pending"'
        assert str(dv.sqref) == "A2:A3"
        wb.close()

    def test_number_validation(self, tmp_xlsx: str) -> None:
        """Verify whole number range validation."""
        df = pd.DataFrame({"Score": [85, 90]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            validations={"Score": {"type": "whole_number", "min": 0, "max": 100}},
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        (dv,) = ws.data_validations.dataValidation
        # The type, the min/max bounds as a "between" rule, and the data rows.
        assert dv.type == "whole"
        assert dv.operator is None  # "between", the attribute's default
        assert dv.formula1 == "0"
        assert dv.formula2 == "100"
        assert str(dv.sqref) == "A2:A3"
        wb.close()

    def test_validation_with_messages(self, tmp_xlsx: str) -> None:
        """Verify validation with input and error messages."""
        df = pd.DataFrame({"Value": [50]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            validations={
                "Value": {
                    "type": "decimal",
                    "min": 0,
                    "max": 100,
                    "input_title": "Enter Value",
                    "input_message": "Must be between 0 and 100",
                    "error_title": "Invalid",
                    "error_message": "Value out of range",
                }
            },
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        (dv,) = ws.data_validations.dataValidation
        assert dv.type == "decimal"
        assert (dv.formula1, dv.formula2) == ("0", "100")
        assert dv.promptTitle == "Enter Value"
        assert dv.prompt == "Must be between 0 and 100"
        assert dv.errorTitle == "Invalid"
        assert dv.error == "Value out of range"
        # "stop", the attribute's default, so it is left out of the XML.
        assert dv.errorStyle is None
        assert dv.showInputMessage
        assert dv.showErrorMessage
        wb.close()

    @pytest.mark.parametrize("field", ["input_message", "error_message"])
    def test_each_message_reaches_the_rule_without_its_title(self, tmp_xlsx: str, field: str) -> None:
        """A message on its own is written, and the other message stays absent."""
        config: Any = {"type": "whole_number", "min": 0, "max": 1, field: "Synthetic message"}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})
        wb = load_workbook(tmp_xlsx)
        (dv,) = active_ws(wb).data_validations.dataValidation
        written = {"input_message": dv.prompt, "error_message": dv.error}
        other = "error_message" if field == "input_message" else "input_message"
        assert written[field] == "Synthetic message"
        assert written[other] is None
        assert (dv.promptTitle, dv.errorTitle) == (None, None)
        wb.close()

    @pytest.mark.parametrize(
        ("alias", "config", "written_type"),
        [
            ("whole_number", {"min": 0, "max": 9}, "whole"),
            ("whole", {"min": 0, "max": 9}, "whole"),
            ("integer", {"min": 0, "max": 9}, "whole"),
            ("decimal", {"min": 0, "max": 9}, "decimal"),
            ("number", {"min": 0, "max": 9}, "decimal"),
            ("text_length", {"min": 0, "max": 9}, "textLength"),
            ("textlength", {"min": 0, "max": 9}, "textLength"),
            ("length", {"min": 0, "max": 9}, "textLength"),
            ("list", {"values": ["p", "q"]}, "list"),
            ("WHOLE", {"min": 0, "max": 9}, "whole"),
        ],
    )
    def test_every_documented_type_name_writes_its_rule(
        self, tmp_xlsx: str, alias: str, config: dict[str, Any], written_type: str,
    ) -> None:
        """Each type name and alias in docs/data-validation.md writes its rule type.

        The type name is matched without case, so an upper-case alias is one more case.
        """
        validation: Any = {"type": alias, **config}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": validation})
        wb = load_workbook(tmp_xlsx)
        (dv,) = active_ws(wb).data_validations.dataValidation
        assert dv.type == written_type
        if "max" in config:
            assert (dv.formula1, dv.formula2) == ("0", "9")
        wb.close()

    @pytest.mark.parametrize(
        ("field", "value"),
        [("max", sys.float_info.max), ("max", 1e308), ("min", -1e308), ("min", sys.float_info.max)],
    )
    def test_a_decimal_bound_above_excels_largest_number_is_refused(
        self, tmp_xlsx: str, field: str, value: float,
    ) -> None:
        """A bound beyond 9.99999999999999E+307 gives a file Excel refuses to open.

        Measured in Excel 16.0 for ``max=1e308`` and ``max=sys.float_info.max``: the
        export succeeded and Excel could not open the workbook. Refused under the
        documented-contract bug-fix exception, for the reason the 1.13.1 one-sided
        rule replaced the ``f64::MAX`` stand-in.
        """
        config: Any = {"type": "decimal", field: value}
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=rf"validations\['a'\]: '{field}' is .*beyond Excel's largest number 9\.99999999999999E\+307",
        ):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})

    @pytest.mark.parametrize(("field", "value"), [("max", 9.99999999999999e307), ("min", -9.99999999999999e307)])
    def test_excels_largest_number_is_still_a_decimal_bound(self, tmp_xlsx: str, field: str, value: float) -> None:
        """Control: Excel's largest number itself opens in Excel, and is written."""
        config: Any = {"type": "decimal", field: value}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})
        wb = load_workbook(tmp_xlsx)
        (dv,) = active_ws(wb).data_validations.dataValidation
        assert float(dv.formula1) == value
        assert dv.formula2 is None
        wb.close()

    @pytest.mark.parametrize(
        ("kind", "low", "high"),
        [("whole_number", 10, 0), ("decimal", 1.5, -1.5), ("text_length", 9, 2)],
    )
    def test_min_above_max_is_accepted_deliberately(self, tmp_xlsx: str, kind: str, low: float, high: float) -> None:
        """``min`` above ``max`` is written as given, not refused.

        Excel opens such a file; the rule then rejects every entry. Released versions
        accept the call, so refusing it now would be a breaking change under
        docs/stability.md, not a repair of a file Excel cannot open. This pins that
        choice; change it only together with the conditional-format ``between`` case.
        """
        config: Any = {"type": kind, "min": low, "max": high}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})
        wb = load_workbook(tmp_xlsx)
        (dv,) = active_ws(wb).data_validations.dataValidation
        assert dv.operator is None  # "between"
        assert (dv.formula1, dv.formula2) == (str(low), str(high))
        wb.close()

    def test_whole_number_max_outside_i32_range_raises(self, tmp_xlsx: str) -> None:
        """A whole_number max outside the i32 range raises a clear, actionable error."""
        df = pd.DataFrame({"Score": [85]})
        with pytest.raises(ValueError, match="must be within the i32 range"):
            # Intentionally invalid: 3_000_000_000 exceeds i32::MAX.
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                validations={"Score": {"type": "whole_number", "min": 0, "max": 3_000_000_000}},
            )

    def test_whole_number_max_beyond_i64_raises_i32_range_message(self, tmp_xlsx: str) -> None:
        """A whole_number max too large even for i64 gets the i32-range message.

        Not the misleading generic 'must be an integer' fallback.
        """
        df = pd.DataFrame({"Score": [85]})
        with pytest.raises(ValueError, match="must be within the i32 range"):
            # Intentionally invalid: 2**70 overflows even i64, let alone i32.
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                validations={"Score": {"type": "whole_number", "min": 0, "max": 2**70}},
            )

    def test_validation_pattern_matching(self, tmp_xlsx: str) -> None:
        """Verify validation with column pattern."""
        df = pd.DataFrame({"score_a": [80], "score_b": [90], "name": ["Test"]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, validations={"score_*": {"type": "whole_number", "min": 0, "max": 100}}
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # One validation per score column, none on 'name'.
        assert sorted(str(dv.sqref) for dv in ws.data_validations.dataValidation) == ["A2", "B2"]
        wb.close()

    def test_validation_pattern_must_match(self, tmp_xlsx: str) -> None:
        """Validation patterns that match no columns raise an error."""
        df = pd.DataFrame({"Score": [85]})
        with pytest.raises(ValueError, match=r"validations.*Missing.*matched no columns"):
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                validations={"Missing": {"type": "whole_number", "min": 0, "max": 100}},
            )


class TestEmptyFrame:
    """A frame without data rows still has its validations checked; only the write is skipped."""

    @staticmethod
    def _empty() -> pd.DataFrame:
        return pd.DataFrame({"a": pd.Series([], dtype="int64")})

    def test_an_unknown_type_is_refused(self, tmp_xlsx: str) -> None:
        """A typo fails on the empty day, not first on the day with data."""
        bad: Any = {"type": "bogus"}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"validations\['a'\].*Unknown validation type 'bogus'"):
            xlsxturbo.df_to_xlsx(self._empty(), tmp_xlsx, validations={"a": bad})

    def test_an_unknown_key_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown-key rejection runs without rows."""
        bad: Any = {"type": "whole_number", "min": 0, "zzz": 1}
        with pytest.raises(xlsxturbo.ConfigurationError, match="unknown option 'zzz'"):
            xlsxturbo.df_to_xlsx(self._empty(), tmp_xlsx, validations={"a": bad})

    def test_a_pattern_must_still_match_a_column(self, tmp_xlsx: str) -> None:
        """An empty frame still has columns, so a pattern matching none of them is a typo."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"validations\['nosuch'\]: pattern matched no columns"):
            xlsxturbo.df_to_xlsx(self._empty(), tmp_xlsx, validations={"nosuch": {"type": "whole_number", "min": 0}})

    def test_a_valid_config_writes_nothing(self, tmp_xlsx: str) -> None:
        """A valid config on the empty frame exports, and no validation is written."""
        xlsxturbo.df_to_xlsx(self._empty(), tmp_xlsx, validations={"a": {"type": "whole_number", "min": 0}})
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb).data_validations.dataValidation == []
        wb.close()


def _validation_xml(path: str) -> list[str]:
    """Each ``<dataValidation>`` element of the first sheet, in file order."""
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
    return re.findall(r"<dataValidation[ >].*?(?:</dataValidation>|/>)", xml, re.DOTALL)


def _one_validation(tmp_xlsx: str, config: Any, df: pd.DataFrame | None = None) -> str:
    frame = pd.DataFrame({"a": [1]}) if df is None else df
    xlsxturbo.df_to_xlsx(frame, tmp_xlsx, validations={"a": config})
    elements = _validation_xml(tmp_xlsx)
    assert len(elements) == 1, elements
    return elements[0]


def _refused(tmp_xlsx: str, config: Any, pattern: str) -> None:
    with pytest.raises(xlsxturbo.ConfigurationError, match=rf"validations\['a'\].*{pattern}"):
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, validations={"a": config})


class TestValidationCriteria:
    """`criteria` gives every comparison, not only the min/max range."""

    @pytest.mark.parametrize(("criteria", "operator"), [
        ("equal_to", "equal"),
        ("not_equal_to", "notEqual"),
        ("greater_than", "greaterThan"),
        ("less_than", "lessThan"),
        ("greater_than_or_equal_to", "greaterThanOrEqual"),
        ("less_than_or_equal_to", "lessThanOrEqual"),
        (">", "greaterThan"),
    ])
    def test_a_single_value_criteria_writes_its_operator(self, tmp_xlsx: str, criteria: str, operator: str) -> None:
        """A single value criteria writes its operator."""
        xml = _one_validation(tmp_xlsx, {"type": "whole_number", "criteria": criteria, "value": 5})
        assert f'operator="{operator}"' in xml
        assert "<formula1>5</formula1>" in xml
        assert "formula2" not in xml

    def test_not_between_writes_both_bounds(self, tmp_xlsx: str) -> None:
        """Not between writes both bounds."""
        xml = _one_validation(tmp_xlsx, {"type": "decimal", "criteria": "not_between", "min": 1.5, "max": 2.5})
        assert 'operator="notBetween"' in xml
        assert "<formula1>1.5</formula1><formula2>2.5</formula2>" in xml

    def test_between_is_the_range_written_without_criteria(self, tmp_xlsx_factory: Any) -> None:
        """Between is the range written without criteria."""
        with_criteria = tmp_xlsx_factory("with.xlsx")
        without = tmp_xlsx_factory("without.xlsx")
        a = _one_validation(with_criteria, {"type": "text_length", "criteria": "between", "min": 1, "max": 9})
        b = _one_validation(without, {"type": "text_length", "min": 1, "max": 9})
        assert a == b

    def test_an_unknown_criteria_is_refused(self, tmp_xlsx: str) -> None:
        """An unknown criteria is refused."""
        _refused(tmp_xlsx, {"type": "whole_number", "criteria": "bigger", "value": 1}, "Unknown criteria 'bigger'")

    def test_value_without_criteria_is_refused(self, tmp_xlsx: str) -> None:
        """Value without criteria is refused."""
        _refused(tmp_xlsx, {"type": "whole_number", "value": 1}, "'value' needs 'criteria'")

    def test_a_range_criteria_needs_both_bounds(self, tmp_xlsx: str) -> None:
        """A range criteria needs both bounds."""
        _refused(tmp_xlsx, {"type": "whole_number", "criteria": "between", "min": 1}, "requires both 'min' and 'max'")

    def test_a_single_value_criteria_takes_no_bounds(self, tmp_xlsx: str) -> None:
        """A single value criteria takes no bounds."""
        _refused(tmp_xlsx, {"type": "whole_number", "criteria": "equal_to", "value": 1, "min": 0}, "takes 'value', not")

    def test_a_single_value_criteria_needs_a_value(self, tmp_xlsx: str) -> None:
        """A single value criteria needs a value."""
        _refused(tmp_xlsx, {"type": "whole_number", "criteria": "equal_to"}, "requires 'value'")

    def test_value_is_checked_like_the_bounds(self, tmp_xlsx: str) -> None:
        """Value is checked like the bounds."""
        config = {"type": "decimal", "criteria": "less_than", "value": float("nan")}
        _refused(tmp_xlsx, config, "'value' must be a finite")


class TestValidationFormulaOperands:
    """A bound or value starting with '=' is a formula: a cell reference or an expression."""

    def test_a_formula_bound_is_written_as_the_formula(self, tmp_xlsx: str) -> None:
        """A formula bound is written as the formula."""
        xml = _one_validation(tmp_xlsx, {"type": "decimal", "min": "=$H$1", "max": 10.5})
        assert 'type="decimal"' in xml
        assert "<formula1>$H$1</formula1><formula2>10.5</formula2>" in xml

    def test_a_formula_value(self, tmp_xlsx: str) -> None:
        """A formula value."""
        xml = _one_validation(tmp_xlsx, {"type": "whole_number", "criteria": "less_than", "value": "=MAX($H:$H)"})
        assert "<formula1>MAX($H:$H)</formula1>" in xml

    def test_a_formula_text_length_bound(self, tmp_xlsx: str) -> None:
        """A formula text length bound."""
        xml = _one_validation(tmp_xlsx, {"type": "text_length", "max": "=$H$2"})
        assert 'operator="lessThanOrEqual"' in xml
        assert "<formula1>$H$2</formula1>" in xml

    def test_a_string_without_equals_keeps_its_type_error(self, tmp_xlsx: str) -> None:
        """A string without equals keeps its type error."""
        _refused(tmp_xlsx, {"type": "whole_number", "min": "H1"}, "'min' must be an integer, got str")

    def test_an_empty_formula_is_refused(self, tmp_xlsx: str) -> None:
        """An empty formula is refused."""
        _refused(tmp_xlsx, {"type": "whole_number", "min": "= "}, "'min' is an empty formula")

    def test_an_over_long_formula_is_refused(self, tmp_xlsx: str) -> None:
        """An over long formula is refused."""
        _refused(tmp_xlsx, {"type": "decimal", "max": "=" + "1+" * 130 + "1"}, "Excel allows at most 255")

    def test_the_formula_limit_is_exactly_255_characters(self, tmp_xlsx: str) -> None:
        """A body of 255 characters is written, one of 256 is refused."""
        body = "1+" * 127 + "1"
        assert len(body) == 255
        xml = _one_validation(tmp_xlsx, {"type": "decimal", "max": "=" + body})
        assert f"<formula1>{body}</formula1>" in xml
        _refused(tmp_xlsx, {"type": "decimal", "max": "=" + body + "1"}, "Excel allows at most 255")



class TestArrayConstantsAreRefused:
    """Excel refuses an array constant in any data validation formula.

    Measured in Excel for Mac, 2026-12-08: the file opens only after a repair, wherever
    the constant stands. Braces inside a string literal or a quoted sheet name are text.
    """

    REFUSED = "holds an array constant.*Excel does not allow array constants in a data validation formula"

    @pytest.mark.parametrize("formula", ["=A2={1,2}", "=OR(A2={1,2})", "=SUM({1,2})>A1"])
    def test_a_custom_formula_is_refused(self, tmp_xlsx: str, formula: str) -> None:
        """At the end, in the middle and as a function's first argument."""
        _refused(tmp_xlsx, {"type": "custom", "formula": formula}, "'formula' formula .*" + self.REFUSED)

    @pytest.mark.parametrize(
        ("config", "key"),
        [
            ({"type": "list", "source": "=CHOOSE(1,{1,2})"}, "source"),
            ({"type": "whole_number", "min": "=MIN({1,2})", "max": 9}, "min"),
            ({"type": "decimal", "min": 0, "max": "=MAX({1,2})"}, "max"),
            ({"type": "text_length", "criteria": "less_than", "value": "=SUM({1,2})"}, "value"),
            ({"type": "date", "criteria": "greater_than", "value": "=MIN({1,2})"}, "value"),
            ({"type": "time", "criteria": "less_than", "value": "=MAX({0.5})"}, "value"),
        ],
    )
    def test_every_other_formula_operand_is_refused(self, tmp_xlsx: str, config: dict[str, Any], key: str) -> None:
        """The list source and the formula operands of every typed rule."""
        _refused(tmp_xlsx, config, f"'{key}' formula .*" + self.REFUSED)

    @pytest.mark.parametrize(
        ("formula", "written"),
        [
            ('=A2="a{b}"', 'A2="a{b}"'),
            ("=COUNTA('my{sheet'!A1)>0", "COUNTA('my{sheet'!A1)&gt;0"),
            ("=A2>0", "A2&gt;0"),
        ],
    )
    def test_braces_inside_literals_are_written(self, tmp_xlsx: str, formula: str, written: str) -> None:
        """A brace in a string literal or a quoted sheet name is not an array constant."""
        xml = _one_validation(tmp_xlsx, {"type": "custom", "formula": formula})
        assert f"<formula1>{written}</formula1>" in xml


class TestListSource:
    """`source` takes the dropdown entries from cells or a defined name."""

    def test_source_is_written_as_the_list_formula(self, tmp_xlsx: str) -> None:
        """Source is written as the list formula."""
        xml = _one_validation(tmp_xlsx, {"type": "list", "source": "=$H$1:$H$5"})
        assert 'type="list"' in xml
        assert "<formula1>$H$1:$H$5</formula1>" in xml

    def test_values_none_beside_source_counts_as_absent(self, tmp_xlsx: str) -> None:
        """An explicit None for `values` is the same as leaving it out."""
        xml = _one_validation(tmp_xlsx, {"type": "list", "source": "=$H$1:$H$5", "values": None})
        assert "<formula1>$H$1:$H$5</formula1>" in xml

    def test_source_must_be_a_formula(self, tmp_xlsx: str) -> None:
        """Source must be a formula."""
        _refused(tmp_xlsx, {"type": "list", "source": "a,b"}, "'source' must be a formula starting with '='")

    def test_source_must_be_a_string(self, tmp_xlsx: str) -> None:
        """Source must be a string."""
        _refused(tmp_xlsx, {"type": "list", "source": ["a"]}, "'source' must be a string")

    def test_values_and_source_together_are_refused(self, tmp_xlsx: str) -> None:
        """Values and source together are refused."""
        _refused(tmp_xlsx, {"type": "list", "values": ["a"], "source": "=$H$1"}, "either 'values' or 'source'")


class TestDateAndTimeValidation:
    """`date` and `time` validations take Python date, datetime and time values."""

    def test_date_bounds_are_written_as_serials(self, tmp_xlsx: str) -> None:
        """Date bounds are written as serials."""
        xml = _one_validation(tmp_xlsx, {
            "type": "date", "min": dt.date(2025, 1, 1), "max": dt.datetime(2025, 12, 31, 12, 0),
        })
        assert 'type="date"' in xml
        assert "<formula1>45658</formula1><formula2>46022.5</formula2>" in xml

    def test_a_date_criteria_with_a_formula(self, tmp_xlsx: str) -> None:
        """A date criteria with a formula."""
        xml = _one_validation(tmp_xlsx, {"type": "date", "criteria": "greater_than", "value": "=TODAY()"})
        assert 'operator="greaterThan"' in xml
        assert "<formula1>TODAY()</formula1>" in xml

    def test_time_bounds_are_fractions_of_a_day(self, tmp_xlsx: str) -> None:
        """Time bounds are fractions of a day."""
        xml = _one_validation(tmp_xlsx, {"type": "time", "min": dt.time(6), "max": dt.time(18)})
        assert 'type="time"' in xml
        assert "<formula1>0.25</formula1><formula2>0.75</formula2>" in xml

    @pytest.mark.parametrize("bad", [45658, "2025-01-01", dt.time(6)])
    def test_a_date_bound_must_be_a_date(self, tmp_xlsx: str, bad: object) -> None:
        """A date bound must be a date."""
        _refused(tmp_xlsx, {"type": "date", "min": bad}, "'min' must be a date, a datetime or a formula")

    @pytest.mark.parametrize("bad", [0.25, dt.date(2025, 1, 1)])
    def test_a_time_bound_must_be_a_time(self, tmp_xlsx: str, bad: object) -> None:
        """A time bound must be a time."""
        _refused(tmp_xlsx, {"type": "time", "max": bad}, "'max' must be a time or a formula")

    def test_a_date_before_excels_range_is_refused(self, tmp_xlsx: str) -> None:
        """A date before excels range is refused."""
        _refused(tmp_xlsx, {"type": "date", "min": dt.date(1899, 1, 1)}, "outside Excel's date range")

    def test_a_date_validation_needs_a_rule(self, tmp_xlsx: str) -> None:
        """A date validation needs a rule."""
        _refused(tmp_xlsx, {"type": "date"}, "date validation requires")


class TestCustomAndAnyValidation:
    """`custom` takes a formula; `any` carries only a message."""

    def test_custom_writes_its_formula(self, tmp_xlsx: str) -> None:
        """Custom writes its formula."""
        xml = _one_validation(tmp_xlsx, {"type": "custom", "formula": "=LEN(A2)>2"})
        assert 'type="custom"' in xml
        assert "<formula1>LEN(A2)&gt;2</formula1>" in xml
        assert "operator" not in xml

    def test_custom_needs_a_formula(self, tmp_xlsx: str) -> None:
        """Custom needs a formula."""
        _refused(tmp_xlsx, {"type": "custom"}, "custom validation requires 'formula'")

    def test_custom_formula_must_start_with_equals(self, tmp_xlsx: str) -> None:
        """Custom formula must start with equals."""
        _refused(tmp_xlsx, {"type": "custom", "formula": "A2>1"}, "must be a formula starting with '='")

    def test_any_writes_the_message_without_a_type(self, tmp_xlsx: str) -> None:
        """Any writes the message without a type."""
        xml = _one_validation(tmp_xlsx, {"type": "any", "input_message": "Enter a note"})
        assert 'prompt="Enter a note"' in xml
        assert "type=" not in xml

    def test_any_without_a_message_is_refused(self, tmp_xlsx: str) -> None:
        """Any without a message is refused."""
        _refused(tmp_xlsx, {"type": "any"}, "'any' validation needs an input or error title or message")

    @pytest.mark.parametrize(
        "texts",
        [{"input_title": ""}, {"input_title": "", "error_message": ""}, {"input_message": None}],
    )
    def test_any_with_only_empty_texts_is_refused(self, tmp_xlsx: str, texts: dict[str, str | None]) -> None:
        """An empty title or message would be dropped with the whole rule."""
        _refused(tmp_xlsx, {"type": "any", **texts}, "'any' validation needs an input or error title or message")


class TestValidationSwitches:
    """error_style, ignore_blank and the show_* switches."""

    @pytest.mark.parametrize("style", ["warning", "information"])
    def test_error_style(self, tmp_xlsx: str, style: str) -> None:
        """Error style."""
        xml = _one_validation(tmp_xlsx, {"type": "whole_number", "min": 0, "error_style": style})
        assert f'errorStyle="{style}"' in xml

    def test_error_style_stop_is_the_default(self, tmp_xlsx: str) -> None:
        """Error style stop is the default."""
        xml = _one_validation(tmp_xlsx, {"type": "whole_number", "min": 0, "error_style": "stop"})
        assert "errorStyle" not in xml

    def test_error_style_wins_over_the_error_message_default(self, tmp_xlsx: str) -> None:
        """Error style wins over the error message default."""
        xml = _one_validation(tmp_xlsx, {
            "type": "whole_number", "min": 0, "error_message": "Too small", "error_style": "warning",
        })
        assert 'errorStyle="warning"' in xml

    def test_an_unknown_error_style_is_refused(self, tmp_xlsx: str) -> None:
        """An unknown error style is refused."""
        _refused(tmp_xlsx, {"type": "whole_number", "min": 0, "error_style": "loud"}, "Unknown error style 'loud'")

    @pytest.mark.parametrize(("key", "attribute"), [
        ("ignore_blank", "allowBlank"),
        ("show_input_message", "showInputMessage"),
        ("show_error_message", "showErrorMessage"),
    ])
    def test_a_switch_turned_off_drops_its_attribute(self, tmp_xlsx_factory: Any, key: str, attribute: str) -> None:
        """A switch turned off drops its attribute."""
        on = _one_validation(tmp_xlsx_factory("on.xlsx"), {"type": "whole_number", "min": 0})
        off = _one_validation(tmp_xlsx_factory("off.xlsx"), {"type": "whole_number", "min": 0, key: False})
        assert f'{attribute}="1"' in on
        assert attribute not in off

    def test_show_dropdown_off(self, tmp_xlsx: str) -> None:
        """Show dropdown off."""
        xml = _one_validation(tmp_xlsx, {"type": "list", "values": ["a"], "show_dropdown": False})
        # Excel's attribute is inverted: showDropDown="1" hides the arrow.
        assert 'showDropDown="1"' in xml

    def test_show_dropdown_is_for_lists_only(self, tmp_xlsx: str) -> None:
        """Show dropdown is for lists only."""
        _refused(tmp_xlsx, {"type": "whole_number", "min": 0, "show_dropdown": False}, "unknown option 'show_dropdown'")

    @pytest.mark.parametrize("key", ["ignore_blank", "show_input_message", "show_error_message", "show_dropdown"])
    def test_a_switch_must_be_a_bool(self, tmp_xlsx: str, key: str) -> None:
        """A switch must be a bool."""
        _refused(tmp_xlsx, {"type": "list", "values": ["a"], key: "no"}, f"'{key}' must be a bool")
