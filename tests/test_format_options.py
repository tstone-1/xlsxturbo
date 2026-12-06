"""Format dict keys added to the cell format family.

Each key is checked twice: the written XML carries the setting, and a bad
value is refused with the option and the column (or cell) in the message.
The XML is read straight from ``xl/styles.xml`` (or ``sharedStrings.xml`` for a
rich text run), because openpyxl does not model every attribute checked here.
"""

from __future__ import annotations

import re
import zipfile
from typing import Any

import pandas as pd
import pytest
import xlsxturbo


def _frame() -> pd.DataFrame:
    return pd.DataFrame({"A": [1, 2], "B": ["x", "y"]})


def _styles(path: str) -> str:
    with zipfile.ZipFile(path) as zf:
        return zf.read("xl/styles.xml").decode("utf-8")


def _shared_strings(path: str) -> str:
    with zipfile.ZipFile(path) as zf:
        return zf.read("xl/sharedStrings.xml").decode("utf-8")


def _cell_xfs(path: str) -> str:
    """The ``<cellXfs>`` block, where a cell format's alignment and protection sit."""
    match = re.search(r"<cellXfs.*?</cellXfs>", _styles(path))
    assert match is not None
    return match.group(0)


def _user_fonts(path: str) -> str:
    """Every ``<font>`` after the default one, which never carries a user setting."""
    fonts = re.findall(r"<font>.*?</font>", _styles(path))
    assert len(fonts) >= 2, "expected the user format to add a font"
    return "".join(fonts[1:])


def _column(path: str, fmt: Any) -> None:
    xlsxturbo.df_to_xlsx(_frame(), path, column_formats={"A": fmt})


def _dxfs(path: str) -> str:
    match = re.search(r"<dxfs.*?</dxfs>", _styles(path))
    assert match is not None, "no conditional format style was written"
    return match.group(0)


def _conditional(path: str, fmt: Any) -> None:
    xlsxturbo.df_to_xlsx(
        _frame(),
        path,
        conditional_formats={"A": {"type": "cell", "criteria": "greater_than", "value": 1, "format": fmt}},
    )


class TestStrikethrough:
    """``strikethrough`` writes ``<strike/>`` in a cell font and a rich text run."""

    def test_column_format_writes_strike(self, tmp_xlsx: str) -> None:
        """Column format writes strike."""
        _column(tmp_xlsx, {"strikethrough": True})
        assert "<strike/>" in _user_fonts(tmp_xlsx)

    def test_false_writes_nothing(self, tmp_xlsx: str) -> None:
        """False writes nothing."""
        _column(tmp_xlsx, {"strikethrough": False, "bold": True})
        assert "<strike/>" not in _styles(tmp_xlsx)

    def test_rich_text_run_writes_strike(self, tmp_xlsx: str) -> None:
        """Rich text run writes strike."""
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, rich_text={"D1": [("old", {"strikethrough": True}), " new"]})
        assert re.search(r"<rPr><strike/>.*?</rPr><t>old</t>", _shared_strings(tmp_xlsx))

    def test_conditional_format_writes_strike(self, tmp_xlsx: str) -> None:
        """Conditional format writes strike."""
        _conditional(tmp_xlsx, {"strikethrough": True})
        assert "<strike/>" in _dxfs(tmp_xlsx)

    def test_wrong_type_is_refused(self, tmp_xlsx: str) -> None:
        """Wrong type is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'strikethrough' must be a bool"):
            _column(tmp_xlsx, {"strikethrough": "yes"})


class TestUnderlineStyles:
    """``underline`` keeps its bool form and also takes a style name."""

    @pytest.mark.parametrize(
        ("style", "xml"),
        [
            ("single", "<u/>"),
            ("double", '<u val="double"/>'),
            ("single_accounting", '<u val="singleAccounting"/>'),
            ("double_accounting", '<u val="doubleAccounting"/>'),
            ("DOUBLE", '<u val="double"/>'),
        ],
    )
    def test_style_name_is_written(self, style: str, xml: str, tmp_xlsx: str) -> None:
        """Style name is written."""
        _column(tmp_xlsx, {"underline": style})
        assert xml in _user_fonts(tmp_xlsx)

    def test_true_is_the_same_stylesheet_as_single(self, tmp_xlsx_factory: Any) -> None:
        """The bool form is unchanged: True writes exactly what 'single' writes."""
        as_bool, as_name = tmp_xlsx_factory(".xlsx"), tmp_xlsx_factory(".xlsx")
        xlsxturbo.df_to_xlsx(_frame(), as_bool, header_format={"underline": True})
        xlsxturbo.df_to_xlsx(_frame(), as_name, header_format={"underline": "single"})
        assert "<u/>" in _styles(as_bool)
        assert _styles(as_bool) == _styles(as_name)

    def test_false_writes_no_underline(self, tmp_xlsx: str) -> None:
        """False writes no underline."""
        _column(tmp_xlsx, {"underline": False, "bold": True})
        assert "<u" not in _styles(tmp_xlsx)

    def test_rich_text_run_takes_a_style(self, tmp_xlsx: str) -> None:
        """Rich text run takes a style."""
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, rich_text={"D1": [("a", {"underline": "double"}), "b"]})
        assert '<u val="double"/>' in _shared_strings(tmp_xlsx)

    def test_conditional_format_takes_double(self, tmp_xlsx: str) -> None:
        """Conditional format takes double."""
        _conditional(tmp_xlsx, {"underline": "double"})
        assert '<u val="double"/>' in _dxfs(tmp_xlsx)

    def test_unknown_style_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown style is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'underline': Unknown underline style 'wavy'"):
            _column(tmp_xlsx, {"underline": "wavy"})

    def test_wrong_type_is_refused(self, tmp_xlsx: str) -> None:
        """Wrong type is refused."""
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=r"header_format: 'underline' must be a bool or an underline style name string, got int",
        ):
            xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, header_format={"underline": 2})  # type: ignore[typeddict-item]


class TestFontScript:
    """``font_script`` writes ``<vertAlign>``, mainly for a rich text run."""

    @pytest.mark.parametrize("script", ["superscript", "subscript"])
    def test_rich_text_run(self, script: str, tmp_xlsx: str) -> None:
        """A rich text run carries the script in its ``<rPr>``."""
        # Built from a parameter, so it cannot be a RichTextFormat at type-check time.
        segment_format: Any = {"font_script": script}
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, rich_text={"D1": ["H", ("2", segment_format), "O"]})
        assert re.search(rf'<rPr><vertAlign val="{script}"/>.*?</rPr><t>2</t>', _shared_strings(tmp_xlsx))

    def test_column_format(self, tmp_xlsx: str) -> None:
        """Column format."""
        _column(tmp_xlsx, {"font_script": "superscript"})
        assert '<vertAlign val="superscript"/>' in _user_fonts(tmp_xlsx)

    def test_unknown_value_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown value is refused."""
        with pytest.raises(ValueError, match=r"rich_text\['D1'\]: 'font_script': Unknown font script 'super'"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, rich_text={"D1": [("2", {"font_script": "super"})]})  # type: ignore[typeddict-item]


class TestBorderSideColors:
    """``border_<side>_color`` colours one side and overrides ``border_color``."""

    @pytest.mark.parametrize("side", ["left", "right", "top", "bottom"])
    def test_side_colour_is_written(self, side: str, tmp_xlsx: str) -> None:
        """Side colour is written."""
        _column(tmp_xlsx, {"border": "thin", f"border_{side}_color": "#FF0000"})
        styles = _styles(tmp_xlsx)
        assert f'<{side} style="thin"><color rgb="FFFF0000"/></{side}>' in styles
        others = {"left", "right", "top", "bottom"} - {side}
        for other in others:
            assert f'<{other} style="thin"><color auto="1"/></{other}>' in styles

    def test_side_colour_overrides_border_color(self, tmp_xlsx: str) -> None:
        """Side colour overrides border color."""
        _column(tmp_xlsx, {"border": "thin", "border_color": "blue", "border_top_color": "red"})
        styles = _styles(tmp_xlsx)
        assert '<top style="thin"><color rgb="FFFF0000"/></top>' in styles
        assert '<left style="thin"><color rgb="FF0000FF"/></left>' in styles

    def test_side_style_alone_is_enough(self, tmp_xlsx: str) -> None:
        """Side style alone is enough."""
        _column(tmp_xlsx, {"border_left": "thick", "border_left_color": "#008000"})
        assert '<left style="thick"><color rgb="FF008000"/></left>' in _styles(tmp_xlsx)

    def test_conditional_format_writes_the_side_colour(self, tmp_xlsx: str) -> None:
        """Conditional format writes the side colour."""
        _conditional(tmp_xlsx, {"border": "thin", "border_bottom_color": "#FF0000"})
        assert '<bottom style="thin"><color rgb="FFFF0000"/></bottom>' in _dxfs(tmp_xlsx)

    def test_colour_without_a_border_on_that_side_is_refused(self, tmp_xlsx: str) -> None:
        """Colour without a border on that side is refused."""
        with pytest.raises(
            ValueError,
            match=r"column_formats\['A'\]: 'border_right_color' needs a border on that side",
        ):
            _column(tmp_xlsx, {"border_left": "thin", "border_right_color": "red"})

    def test_bad_colour_is_refused(self, tmp_xlsx: str) -> None:
        """Bad colour is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'border_top_color'"):
            _column(tmp_xlsx, {"border": True, "border_top_color": "#12"})


class TestDiagonalBorder:
    """``border_diagonal`` with ``border_diagonal_type`` and an optional colour."""

    @pytest.mark.parametrize(
        ("kind", "attrs"),
        [
            ("up", 'diagonalUp="1"'),
            ("down", 'diagonalDown="1"'),
            ("up_down", 'diagonalUp="1" diagonalDown="1"'),
        ],
    )
    def test_diagonal_is_written(self, kind: str, attrs: str, tmp_xlsx: str) -> None:
        """Diagonal is written."""
        _column(tmp_xlsx, {"border_diagonal": True, "border_diagonal_type": kind})
        styles = _styles(tmp_xlsx)
        assert f"<border {attrs}>" in styles
        assert '<diagonal style="thin"><color auto="1"/></diagonal>' in styles

    def test_style_and_colour(self, tmp_xlsx: str) -> None:
        """Style and colour."""
        _column(
            tmp_xlsx,
            {"border_diagonal": "dashed", "border_diagonal_type": "up", "border_diagonal_color": "#00FF00"},
        )
        assert '<diagonal style="dashed"><color rgb="FF00FF00"/></diagonal>' in _styles(tmp_xlsx)

    def test_merged_range_takes_a_diagonal(self, tmp_xlsx: str) -> None:
        """Merged range takes a diagonal."""
        xlsxturbo.df_to_xlsx(
            _frame(),
            tmp_xlsx,
            merged_ranges=[("D1:E2", "x", {"border_diagonal": True, "border_diagonal_type": "down"})],
        )
        assert '<border diagonalDown="1">' in _styles(tmp_xlsx)

    def test_diagonal_without_type_is_refused(self, tmp_xlsx: str) -> None:
        """Diagonal without type is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'border_diagonal' needs 'border_diagonal_type'"):
            _column(tmp_xlsx, {"border_diagonal": True})

    def test_type_without_diagonal_is_refused(self, tmp_xlsx: str) -> None:
        """Type without diagonal is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'border_diagonal_type' needs 'border_diagonal'"):
            _column(tmp_xlsx, {"border_diagonal_type": "up"})

    def test_colour_without_diagonal_is_refused(self, tmp_xlsx: str) -> None:
        """Colour without diagonal is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'border_diagonal_color' needs 'border_diagonal'"):
            _column(tmp_xlsx, {"border_diagonal_color": "red"})

    def test_unknown_type_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown type is refused."""
        with pytest.raises(ValueError, match=r"'border_diagonal_type': Unknown diagonal border type 'cross'"):
            _column(tmp_xlsx, {"border_diagonal": True, "border_diagonal_type": "cross"})

    def test_unknown_style_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown style is refused."""
        with pytest.raises(ValueError, match=r"'border_diagonal': Unknown border style 'heavy'"):
            _column(tmp_xlsx, {"border_diagonal": "heavy", "border_diagonal_type": "up"})


class TestPatternFill:
    """``pattern`` and ``fg_color`` write a patterned fill; ``bg_color`` is the background."""

    def test_pattern_with_both_colours(self, tmp_xlsx: str) -> None:
        """Pattern with both colours."""
        _column(tmp_xlsx, {"pattern": "dark_vertical", "fg_color": "#0000FF", "bg_color": "yellow"})
        assert (
            '<patternFill patternType="darkVertical"><fgColor rgb="FF0000FF"/><bgColor rgb="FFFFFF00"/></patternFill>'
            in _styles(tmp_xlsx)
        )

    def test_pattern_alone_uses_excels_default_colours(self, tmp_xlsx: str) -> None:
        """Pattern alone uses excels default colours."""
        _column(tmp_xlsx, {"pattern": "gray0625"})
        assert '<fill><patternFill patternType="gray0625"/></fill>' in _styles(tmp_xlsx)

    def test_solid_pattern_with_bg_color_matches_bg_color_alone(self, tmp_xlsx_factory: Any) -> None:
        """A solid pattern is what bg_color already writes, so the files agree."""
        explicit, implicit = tmp_xlsx_factory(".xlsx"), tmp_xlsx_factory(".xlsx")
        _column(explicit, {"pattern": "solid", "bg_color": "#E8F5E9"})
        _column(implicit, {"bg_color": "#E8F5E9"})
        assert _styles(explicit) == _styles(implicit)

    def test_conditional_format_writes_the_pattern(self, tmp_xlsx: str) -> None:
        """Conditional format writes the pattern."""
        _conditional(tmp_xlsx, {"pattern": "light_grid", "fg_color": "red"})
        assert '<patternFill patternType="lightGrid"><fgColor rgb="FFFF0000"/></patternFill>' in _dxfs(tmp_xlsx)

    def test_fg_color_without_pattern_is_refused(self, tmp_xlsx: str) -> None:
        """Without a pattern, fg_color next to bg_color would write an invisible fill."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'fg_color' is the colour of a fill pattern"):
            _column(tmp_xlsx, {"fg_color": "red", "bg_color": "blue"})

    def test_unknown_pattern_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown pattern is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'pattern': Unknown fill pattern 'stripes'"):
            _column(tmp_xlsx, {"pattern": "stripes"})

    def test_bad_fg_color_is_refused(self, tmp_xlsx: str) -> None:
        """Bad fg color is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'fg_color'"):
            _column(tmp_xlsx, {"pattern": "light_grid", "fg_color": "nocolour"})

    def test_fg_color_on_a_solid_pattern_is_refused(self, tmp_xlsx: str) -> None:
        """A solid fill has one colour, bg_color; fg_color beside it would not be shown."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'fg_color' has no effect on a 'solid' pattern"):
            _column(tmp_xlsx, {"pattern": "solid", "fg_color": "#FF0000", "bg_color": "#0000FF"})


class TestRotation:
    """``rotation`` writes ``textRotation`` in Excel's 0-180 / 255 encoding."""

    @pytest.mark.parametrize(("angle", "stored"), [(45, "45"), (90, "90"), (-45, "135"), (-90, "180"), (270, "255")])
    def test_angle_is_written(self, angle: int, stored: str, tmp_xlsx: str) -> None:
        """Angle is written."""
        _column(tmp_xlsx, {"rotation": angle})
        assert f'textRotation="{stored}"' in _cell_xfs(tmp_xlsx)

    def test_header_format_takes_rotation(self, tmp_xlsx: str) -> None:
        """Header format takes rotation."""
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, header_format={"rotation": 90, "bold": True})
        assert 'textRotation="90"' in _cell_xfs(tmp_xlsx)

    @pytest.mark.parametrize("angle", [91, -91, 180, 360])
    def test_out_of_range_is_refused(self, angle: int, tmp_xlsx: str) -> None:
        """Out of range is refused."""
        message = rf"column_formats\['A'\]: 'rotation' must be between -90 and 90, or 270.*got {angle}"
        with pytest.raises(ValueError, match=message):
            _column(tmp_xlsx, {"rotation": angle})

    @pytest.mark.parametrize("value", [45.5, True, "45"])
    def test_non_integer_is_refused(self, value: object, tmp_xlsx: str) -> None:
        """Non integer is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'rotation' must be an integer"):
            _column(tmp_xlsx, {"rotation": value})


class TestIndent:
    """``indent`` writes ``indent`` and a horizontal alignment that honours it."""

    def test_indent_alone_aligns_left(self, tmp_xlsx: str) -> None:
        """Indent alone aligns left."""
        _column(tmp_xlsx, {"indent": 2})
        assert '<alignment horizontal="left" indent="2"/>' in _cell_xfs(tmp_xlsx)

    def test_indent_keeps_a_right_alignment(self, tmp_xlsx: str) -> None:
        """Indent keeps a right alignment."""
        _column(tmp_xlsx, {"indent": 3, "align_horizontal": "right"})
        assert '<alignment horizontal="right" indent="3"/>' in _cell_xfs(tmp_xlsx)

    def test_indent_with_top_alignment_still_aligns_left(self, tmp_xlsx: str) -> None:
        """Indent with top alignment still aligns left."""
        _column(tmp_xlsx, {"indent": 1, "align_vertical": "top"})
        assert 'horizontal="left"' in _cell_xfs(tmp_xlsx)
        assert 'indent="1"' in _cell_xfs(tmp_xlsx)

    def test_zero_writes_nothing(self, tmp_xlsx: str) -> None:
        """Zero writes nothing."""
        _column(tmp_xlsx, {"indent": 0, "bold": True})
        assert "<alignment" not in _cell_xfs(tmp_xlsx)

    @pytest.mark.parametrize("align", ["center", "fill", "justify", "center_across"])
    def test_indent_with_an_alignment_that_ignores_it_is_refused(self, align: str, tmp_xlsx: str) -> None:
        """Indent with an alignment that ignores it is refused."""
        message = rf"column_formats\['A'\]: 'indent' needs align_horizontal .*got '{align}'"
        with pytest.raises(ValueError, match=message):
            _column(tmp_xlsx, {"indent": 1, "align_horizontal": align})

    @pytest.mark.parametrize("value", [-1, 251])
    def test_out_of_range_is_refused(self, value: int, tmp_xlsx: str) -> None:
        """Out of range is refused."""
        message = rf"column_formats\['A'\]: 'indent' must be between 0 and 250, got {value}"
        with pytest.raises(ValueError, match=message):
            _column(tmp_xlsx, {"indent": value})

    def test_float_is_refused(self, tmp_xlsx: str) -> None:
        """Float is refused."""
        with pytest.raises(ValueError, match=r"'indent' must be an integer, got float"):
            _column(tmp_xlsx, {"indent": 1.5})


class TestShrink:
    """``shrink`` writes ``shrinkToFit``; the combinations Excel ignores are refused."""

    def test_shrink_is_written(self, tmp_xlsx: str) -> None:
        """Shrink is written."""
        _column(tmp_xlsx, {"shrink": True})
        assert 'shrinkToFit="1"' in _cell_xfs(tmp_xlsx)

    def test_false_writes_nothing(self, tmp_xlsx: str) -> None:
        """False writes nothing."""
        _column(tmp_xlsx, {"shrink": False, "bold": True})
        assert "shrinkToFit" not in _cell_xfs(tmp_xlsx)

    def test_with_wrap_text_is_refused(self, tmp_xlsx: str) -> None:
        """With wrap text is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'shrink' cannot be combined with 'wrap_text'"):
            _column(tmp_xlsx, {"shrink": True, "wrap_text": True})

    @pytest.mark.parametrize("align", ["fill", "justify", "distributed"])
    def test_with_a_filling_alignment_is_refused(self, align: str, tmp_xlsx: str) -> None:
        """With a filling alignment is refused."""
        with pytest.raises(ValueError, match=rf"'shrink' cannot be combined with align_horizontal '{align}'"):
            _column(tmp_xlsx, {"shrink": True, "align_horizontal": align})

    def test_wrong_type_is_refused(self, tmp_xlsx: str) -> None:
        """Wrong type is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'shrink' must be a bool"):
            _column(tmp_xlsx, {"shrink": 1})


class TestReadingOrder:
    """``reading_order`` writes ``readingOrder``; 'context' is Excel's default."""

    @pytest.mark.parametrize(("order", "stored"), [("left_to_right", "1"), ("right_to_left", "2")])
    def test_order_is_written(self, order: str, stored: str, tmp_xlsx: str) -> None:
        """Order is written."""
        _column(tmp_xlsx, {"reading_order": order})
        assert f'readingOrder="{stored}"' in _cell_xfs(tmp_xlsx)

    def test_context_writes_nothing(self, tmp_xlsx: str) -> None:
        """Context writes nothing."""
        _column(tmp_xlsx, {"reading_order": "context", "bold": True})
        assert "readingOrder" not in _cell_xfs(tmp_xlsx)

    def test_unknown_value_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown value is refused."""
        with pytest.raises(ValueError, match=r"column_formats\['A'\]: 'reading_order': Unknown reading order 'rtl'"):
            _column(tmp_xlsx, {"reading_order": "rtl"})


class TestProtectionFlags:
    """``locked`` and ``hidden`` write ``<protection>``; they act once a sheet is protected."""

    def test_unlocked(self, tmp_xlsx: str) -> None:
        """Unlocked."""
        _column(tmp_xlsx, {"locked": False})
        assert '<protection locked="0"/>' in _cell_xfs(tmp_xlsx)

    def test_hidden(self, tmp_xlsx: str) -> None:
        """Hidden."""
        _column(tmp_xlsx, {"hidden": True})
        assert '<protection hidden="1"/>' in _cell_xfs(tmp_xlsx)

    def test_locked_true_is_the_default_and_writes_nothing(self, tmp_xlsx: str) -> None:
        """Locked true is the default and writes nothing."""
        _column(tmp_xlsx, {"locked": True, "hidden": False, "bold": True})
        assert "<protection" not in _cell_xfs(tmp_xlsx)

    def test_cells_option_takes_the_flags(self, tmp_xlsx: str) -> None:
        """Cells option takes the flags."""
        xlsxturbo.df_to_xlsx(
            _frame(), tmp_xlsx, cells={"D1": {"value": 5, "format": {"locked": False, "hidden": True}}}
        )
        assert '<protection locked="0" hidden="1"/>' in _cell_xfs(tmp_xlsx)

    @pytest.mark.parametrize("key", ["locked", "hidden"])
    def test_wrong_type_is_refused(self, key: str, tmp_xlsx: str) -> None:
        """Wrong type is refused."""
        with pytest.raises(ValueError, match=rf"column_formats\['A'\]: '{key}' must be a bool"):
            _column(tmp_xlsx, {key: "no"})


class TestScopes:
    """Which format dicts take which of the new keys."""

    @pytest.mark.parametrize(
        ("key", "value"),
        [
            ("border_left_color", "red"),
            ("border_diagonal", True),
            ("border_diagonal_type", "up"),
            ("border_diagonal_color", "red"),
            ("pattern", "solid"),
            ("fg_color", "red"),
            ("rotation", 45),
            ("indent", 1),
            ("shrink", True),
            ("reading_order", "left_to_right"),
            ("locked", False),
            ("hidden", True),
        ],
    )
    def test_rich_text_refuses_cell_level_keys(self, key: str, value: object, tmp_xlsx: str) -> None:
        """A run inside one cell has no fill, border, orientation or protection."""
        segment_format: Any = {key: value}
        with pytest.raises(ValueError, match=rf"rich_text\['D1'\]: unknown option '{key}'"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, rich_text={"D1": [("t", segment_format)]})

    def test_header_format_takes_every_new_cell_key(self, tmp_xlsx: str) -> None:
        """Header format takes every new cell key."""
        xlsxturbo.df_to_xlsx(
            _frame(),
            tmp_xlsx,
            header_format={
                "strikethrough": True,
                "font_script": "superscript",
                "underline": "double",
                "border": "thin",
                "border_left_color": "red",
                "border_diagonal": True,
                "border_diagonal_type": "up",
                "pattern": "light_up",
                "fg_color": "blue",
                "rotation": 30,
                "indent": 1,
                "shrink": True,
                "reading_order": "left_to_right",
                "locked": False,
                "hidden": True,
            },
        )
        xfs = _cell_xfs(tmp_xlsx)
        assert 'textRotation="30"' in xfs
        assert '<protection locked="0" hidden="1"/>' in xfs
        assert 'patternType="lightUp"' in _styles(tmp_xlsx)

    def test_unknown_key_listing_names_the_new_keys(self, tmp_xlsx: str) -> None:
        """Unknown key listing names the new keys."""
        with pytest.raises(ValueError, match=r"unknown option 'strike'.*strikethrough.*font_script"):
            _column(tmp_xlsx, {"strike": True})



class TestConditionalFormatRefusesWhatADxfDrops:
    """A conditional style refuses the new keys its ``<dxf>`` cannot carry."""

    @pytest.mark.parametrize(
        ("key", "value"),
        [
            ("font_script", "superscript"),
            ("rotation", 45),
            ("indent", 1),
            ("shrink", True),
            ("reading_order", "right_to_left"),
            ("locked", False),
            ("hidden", True),
            ("border_diagonal", True),
            ("border_diagonal_color", "red"),
            ("border_diagonal_type", "up"),
        ],
    )
    def test_key_is_refused(self, key: str, value: object, tmp_xlsx: str) -> None:
        """Key is refused."""
        with pytest.raises(ValueError, match=rf"'{key}' is not supported in conditional formats"):
            _conditional(tmp_xlsx, {"bold": True, key: value})

    @pytest.mark.parametrize("style", ["single_accounting", "double_accounting"])
    def test_accounting_underline_is_refused(self, style: str, tmp_xlsx: str) -> None:
        """Accounting underline is refused."""
        with pytest.raises(ValueError, match=r"'underline' accounting styles are not supported in conditional formats"):
            _conditional(tmp_xlsx, {"underline": style})

    def test_none_counts_as_absent(self, tmp_xlsx: str) -> None:
        """None counts as absent."""
        _conditional(tmp_xlsx, {"bold": True, "rotation": None, "locked": None})
        assert "<b/>" in _dxfs(tmp_xlsx)
