"""Tests for ``protection``: worksheet protection and the ranges users may still edit.

Every accepted key is checked in the written sheet XML, against a control
written by the same call without ``protection``, which must not carry the
fragment. Protection is the ``<sheetProtection>`` element of the worksheet, the
ranges are its ``<protectedRanges>``.
"""

from __future__ import annotations

import dataclasses
import re
import warnings
import zipfile
from collections import UserList
from pathlib import Path
from types import MappingProxyType
from typing import Any

import pandas as pd
import pytest
import xlsxturbo
from xlsxturbo import ExportOptions
from xlsxturbo.types import ProtectionOptions, SheetOptions, UnprotectedRange

SHEET = "xl/worksheets/sheet1.xml"
# What Excel's defaults write: the sheet, objects and scenarios are protected.
DEFAULT = '<sheetProtection sheet="1" objects="1" scenarios="1"/>'


def _untyped(value: Any) -> Any:
    """A deliberately ill-typed argument, passed past the type checker."""
    return value


def _frame() -> pd.DataFrame:
    """Two columns, five rows."""
    return pd.DataFrame({"Name": list("abcde"), "Score": [1, 0, 3, 4, 5]})


def _part(path: str | Path, part: str) -> str:
    """One part of the written package, as text."""
    with zipfile.ZipFile(path) as package:
        return package.read(part).decode("utf-8")


def _sheet(path: str | Path, n: int = 1) -> str:
    """The n-th worksheet part, counted from 1."""
    return _part(path, f"xl/worksheets/sheet{n}.xml")


def _protection(path: str | Path, n: int = 1) -> str | None:
    """The ``<sheetProtection>`` element of a sheet, or None."""
    match = re.search(r"<sheetProtection [^>]*/>", _sheet(path, n))
    return match.group(0) if match else None


def _ranges(path: str | Path, n: int = 1) -> list[str]:
    """The ``<protectedRange>`` elements of a sheet."""
    return re.findall(r"<protectedRange [^>]*/>", _sheet(path, n))


# (key, value, attribute the key must write into <sheetProtection>)
PERMISSIONS: list[tuple[str, bool, str]] = [
    ("objects", True, "SKIP-objects"),  # Allowing objects drops objects="1"; see below.
    ("scenarios", True, "SKIP-scenarios"),
    ("format_cells", True, 'formatCells="0"'),
    ("format_columns", True, 'formatColumns="0"'),
    ("format_rows", True, 'formatRows="0"'),
    ("insert_columns", True, 'insertColumns="0"'),
    ("insert_rows", True, 'insertRows="0"'),
    ("insert_hyperlinks", True, 'insertHyperlinks="0"'),
    ("delete_columns", True, 'deleteColumns="0"'),
    ("delete_rows", True, 'deleteRows="0"'),
    ("sort", True, 'sort="0"'),
    ("autofilter", True, 'autoFilter="0"'),
    ("pivot_tables", True, 'pivotTables="0"'),
]


class TestEachKey:
    """Each key reaches the sheet, and the control without it does not."""

    @pytest.mark.parametrize(
        ("key", "value", "fragment"),
        [p for p in PERMISSIONS if not p[2].startswith("SKIP")],
        ids=[p[0] for p in PERMISSIONS if not p[2].startswith("SKIP")],
    )
    def test_permission_is_written(self, key: str, value: bool, fragment: str, tmp_path: Path) -> None:
        """Allowing an action writes its attribute; the default protection does not."""
        path = tmp_path / "with.xlsx"
        control = tmp_path / "control.xlsx"
        protection: Any = {key: value}
        xlsxturbo.df_to_xlsx(_frame(), path, protection=protection)
        xlsxturbo.df_to_xlsx(_frame(), control, protection=True)
        element = _protection(path)
        assert element is not None
        assert fragment in element
        assert fragment not in (_protection(control) or "")

    @pytest.mark.parametrize(("key", "attribute"), [("objects", 'objects="1"'), ("scenarios", 'scenarios="1"')])
    def test_objects_and_scenarios(self, key: str, attribute: str, tmp_path: Path) -> None:
        """Excel protects objects and scenarios by default; allowing them drops the attribute."""
        path = tmp_path / "with.xlsx"
        protection: Any = {key: True}
        xlsxturbo.df_to_xlsx(_frame(), path, protection=protection)
        element = _protection(path)
        assert element is not None
        assert attribute not in element
        assert attribute in DEFAULT

    @pytest.mark.parametrize(
        ("protection", "attributes"),
        [
            ({"select_locked_cells": False}, ['selectLockedCells="1"']),
            (
                {"select_locked_cells": False, "select_unlocked_cells": False},
                ['selectLockedCells="1"', 'selectUnlockedCells="1"'],
            ),
        ],
    )
    def test_selection_keys(self, protection: Any, attributes: list[str], tmp_path: Path) -> None:
        """Forbidding the selection writes its attribute; the default allows both."""
        path = tmp_path / "with.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, protection=protection)
        element = _protection(path)
        assert element is not None
        for attribute in attributes:
            assert attribute in element
            assert attribute not in DEFAULT

    def test_password_hash(self, tmp_path: Path) -> None:
        """The password is stored as Excel's 16-bit hash: 'password' is 83AF."""
        path = tmp_path / "pw.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, protection={"password": "password"})
        assert _protection(path) == '<sheetProtection password="83AF" sheet="1" objects="1" scenarios="1"/>'
        assert "password=" not in DEFAULT

    def test_longest_password(self, tmp_path: Path) -> None:
        """255 printable ASCII characters, spaces and punctuation included, are accepted."""
        path = tmp_path / "pw.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, protection={"password": ("Az 9~!" * 43)[:255]})
        element = _protection(path)
        assert element is not None
        assert re.search(r'password="[0-9A-F]{4}"', element)

    def test_every_key_is_covered(self) -> None:
        """Every key of ProtectionOptions has a test that it is written."""
        elsewhere = {"password", "select_locked_cells", "select_unlocked_cells", "unprotected_ranges"}
        keys = set(ProtectionOptions.__annotations__)
        assert keys == {key for key, *_rest in PERMISSIONS} | elsewhere

    def test_every_permission_together(self, tmp_path: Path) -> None:
        """Every permission switched at once, the way Excel writes them."""
        path = tmp_path / "all.xlsx"
        protection: Any = {key: True for key, *_rest in PERMISSIONS}
        protection.update({"select_locked_cells": False, "select_unlocked_cells": False, "password": "x"})
        xlsxturbo.df_to_xlsx(_frame(), path, protection=protection)
        assert _protection(path) == (
            '<sheetProtection password="CEBA" sheet="1" formatCells="0" formatColumns="0" '
            'formatRows="0" insertColumns="0" insertRows="0" insertHyperlinks="0" deleteColumns="0" '
            'deleteRows="0" selectLockedCells="1" sort="0" autoFilter="0" pivotTables="0" '
            'selectUnlockedCells="1"/>'
        )


class TestOnAndOff:
    """True protects with the defaults; False, {} and None protect nothing."""

    def test_true_protects_with_the_defaults(self, tmp_path: Path) -> None:
        """protection=True is Excel's default protection."""
        path = tmp_path / "true.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, protection=True)
        assert _protection(path) == DEFAULT
        assert "<protectedRanges>" not in _sheet(path)

    def test_default_values_protect_with_the_defaults(self, tmp_path: Path) -> None:
        """A dict that sets every permission to its default writes what True writes."""
        path = tmp_path / "defaults.xlsx"
        protection: Any = {key: False for key, *_rest in PERMISSIONS}
        protection.update(select_locked_cells=True, select_unlocked_cells=True)
        xlsxturbo.df_to_xlsx(_frame(), path, protection=protection)
        assert _protection(path) == DEFAULT

    @pytest.mark.parametrize(
        "protection", [None, False, {}, {"password": None, "sort": None}], ids=["none", "false", "empty", "none-keys"]
    )
    def test_nothing_is_protected(self, protection: Any, tmp_path: Path) -> None:
        """The sheet is written as without the option."""
        path = tmp_path / "off.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, protection=protection)
        xlsxturbo.df_to_xlsx(_frame(), control)
        assert _sheet(path) == _sheet(control)
        assert "sheetProtection" not in _sheet(path)

    def test_empty_range_list_protects(self, tmp_path: Path) -> None:
        """A key that is set protects the sheet, even an empty list of ranges."""
        path = tmp_path / "ranges.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, protection={"unprotected_ranges": []})
        assert _protection(path) == DEFAULT
        assert "<protectedRanges>" not in _sheet(path)

    def test_any_mapping(self, tmp_path: Path) -> None:
        """Both protection and a range entry take any mapping."""
        path = tmp_path / "proxy.xlsx"
        protection: Any = MappingProxyType(
            {"sort": True, "unprotected_ranges": (MappingProxyType({"range": "B2", "name": "One"}),)}
        )
        xlsxturbo.df_to_xlsx(_frame(), path, protection=protection)
        assert 'sort="0"' in (_protection(path) or "")
        assert _ranges(path) == ['<protectedRange sqref="B2" name="One"/>']


class TestUnprotectedRanges:
    """Ranges users may edit on the protected sheet."""

    def test_strings_and_dicts(self, tmp_path: Path) -> None:
        """Strings get the writer's default titles by position; dicts take a name and a password."""
        path = tmp_path / "ranges.xlsx"
        control = tmp_path / "control.xlsx"
        ranges: list[str | UnprotectedRange] = [
            "b2:b6",
            {"range": "D1", "name": "Notes", "password": "password"},
            "C3",
            {"range": "E1:F2"},
        ]
        xlsxturbo.df_to_xlsx(_frame(), path, protection={"unprotected_ranges": ranges})
        xlsxturbo.df_to_xlsx(_frame(), control, protection=True)
        assert _ranges(path) == [
            '<protectedRange sqref="B2:B6" name="Range1"/>',
            '<protectedRange password="83AF" sqref="D1" name="Notes"/>',
            '<protectedRange sqref="C3" name="Range3"/>',
            '<protectedRange sqref="E1:F2" name="Range4"/>',
        ]
        assert _protection(path) == DEFAULT
        assert _ranges(control) == []
        # The ranges follow the protection element, as Excel orders them.
        xml = _sheet(path)
        assert xml.index("<sheetProtection") < xml.index("<protectedRanges>")

    def test_last_cell(self, tmp_path: Path) -> None:
        """A range may reach Excel's last cell."""
        path = tmp_path / "last.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, protection={"unprotected_ranges": ["XFD1048576", "A1:XFD1048576"]})
        assert _ranges(path) == [
            '<protectedRange sqref="XFD1048576" name="Range1"/>',
            '<protectedRange sqref="A1:XFD1048576" name="Range2"/>',
        ]

    @pytest.mark.parametrize(
        ("entry", "error", "message"),
        [
            (
                "$B$2",
                xlsxturbo.ConfigurationError,
                r"'unprotected_ranges\[0\]' '\$B\$2' contains '\$' signs, which protection does not take",
            ),
            (
                "Sheet1!B2",
                xlsxturbo.ConfigurationError,
                r"names a sheet, and protection always refers to its own sheet",
            ),
            (" B2", xlsxturbo.ConfigurationError, r"contains a space"),
            ("B2 : C3", xlsxturbo.ConfigurationError, r"contains a space"),
            ("B:B", xlsxturbo.ConfigurationError, r"is a whole column, which protection does not accept"),
            ("2:3", xlsxturbo.ConfigurationError, r"is a whole row, which protection does not accept"),
            ("A01", xlsxturbo.ConfigurationError, r"has a leading zero in a row number: write 'A1' instead of 'A01'"),
            ("C3:B2", xlsxturbo.ConfigurationError, r"first cell must precede the last cell"),
            ("A1048577", xlsxturbo.ConfigurationError, r"goes past Excel's last row, 1048576"),
            ("XFE1", xlsxturbo.ConfigurationError, r"protection: 'unprotected_ranges\[0\]'"),
            ("", xlsxturbo.ConfigurationError, r"protection: 'unprotected_ranges\[0\]'"),
            (5, xlsxturbo.ConfigurationTypeError, r"unprotected_ranges\[0\] must be a range string or a dict, got int"),
            ({"name": "X"}, xlsxturbo.ConfigurationError, r"unprotected_ranges\[0\]: missing required 'range' key"),
            (
                {"range": "B2", "title": "X"},
                xlsxturbo.ConfigurationError,
                r"unprotected_ranges\[0\]: unknown option 'title'\. Valid: range, name, password",
            ),
            (
                {"range": 5},
                xlsxturbo.ConfigurationTypeError,
                r"'unprotected_ranges\[0\]\['range'\]' must be a string, got int",
            ),
            (
                {"range": "$B$2"},
                xlsxturbo.ConfigurationError,
                r"'unprotected_ranges\[0\]\['range'\]' '\$B\$2' contains '\$' signs",
            ),
            (
                {"range": "B2", "name": "My range"},
                xlsxturbo.ConfigurationError,
                r"\['name'\] 'My range' is not a valid range title",
            ),
            ({"range": "B2", "name": "1st"}, xlsxturbo.ConfigurationError, r"'1st' is not a valid range title"),
            ({"range": "B2", "name": ""}, xlsxturbo.ConfigurationError, r"'' is not a valid range title"),
            ({"range": "B2", "name": "Bereich_ä"}, xlsxturbo.ConfigurationError, r"is not a valid range title"),
            (
                {"range": "B2", "name": "AB12"},
                xlsxturbo.ConfigurationError,
                r"'AB12' is a cell reference and cannot be a range title",
            ),
            ({"range": "B2", "name": "R1C1"}, xlsxturbo.ConfigurationError, r"is a cell reference"),
            (
                {"range": "B2", "name": "n" * 256},
                xlsxturbo.ConfigurationError,
                r"is 256 characters long, and Excel takes at most 255",
            ),
            ({"range": "B2", "name": 5}, xlsxturbo.ConfigurationTypeError, r"\['name'\] must be a string, got int"),
            ({"range": "B2", "password": ""}, xlsxturbo.ConfigurationError, r"\['password'\] is an empty string"),
            (
                {"range": "B2", "password": "geheimä"},
                xlsxturbo.ConfigurationError,
                r"\['password'\] holds a character that is not printable ASCII",
            ),
            ({"range": "B2", "name": "R\ud800"}, xlsxturbo.ConfigurationError, r"\['name'\] holds a lone surrogate"),
            ({"range": "B2\ud800"}, xlsxturbo.ConfigurationError, r"\['range'\]' holds a lone surrogate"),
            ("B2\ud800", xlsxturbo.ConfigurationError, r"'unprotected_ranges\[0\]' holds a lone surrogate"),
        ],
        ids=lambda v: repr(v)[:30],
    )
    def test_bad_entry_is_refused(self, entry: Any, error: type[Exception], message: str, tmp_path: Path) -> None:
        """Each bad entry is refused before the workbook is written."""
        target = tmp_path / "x.xlsx"
        with pytest.raises(error, match=message):
            xlsxturbo.df_to_xlsx(_frame(), target, protection={"unprotected_ranges": [entry]})
        assert not target.exists()

    def test_longest_title(self, tmp_path: Path) -> None:
        """A title of 255 characters is accepted."""
        path = tmp_path / "title.xlsx"
        name = "_" + "a" * 254
        xlsxturbo.df_to_xlsx(_frame(), path, protection={"unprotected_ranges": [{"range": "B2", "name": name}]})
        assert _ranges(path) == [f'<protectedRange sqref="B2" name="{name}"/>']

    @pytest.mark.parametrize(
        ("ranges", "message"),
        [
            (
                [{"range": "B2", "name": "Inputs"}, {"range": "C2", "name": "INPUTS"}],
                r"unprotected_ranges\[0\] and unprotected_ranges\[1\] are both titled 'INPUTS'",
            ),
            (
                [{"range": "B2", "name": "Range2"}, "C2"],
                r"are both titled 'Range2' \(a range without a name is titled Range1, Range2",
            ),
        ],
        ids=["explicit", "default"],
    )
    def test_duplicate_titles_are_refused(self, ranges: Any, message: str, tmp_path: Path) -> None:
        """Two ranges with one title, explicit or the writer's default, are refused."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=message):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", protection={"unprotected_ranges": ranges})

    @pytest.mark.parametrize("value", ["B2:C3", {"range": "B2"}, 5])
    def test_ranges_must_be_a_list(self, value: Any, tmp_path: Path) -> None:
        """A string is not a list of ranges, though it is a sequence."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=r"'unprotected_ranges' must be a list of ranges"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", protection={"unprotected_ranges": value})


class TestRefused:
    """Bad values are refused with the option and the key named."""

    @pytest.mark.parametrize(
        ("protection", "error", "message"),
        [
            (
                {"pasword": "x"},
                xlsxturbo.ConfigurationError,
                r"protection: unknown option 'pasword'\. Valid: password, objects, ",
            ),
            ({"content": True}, xlsxturbo.ConfigurationError, r"unknown option 'content'"),
            ({"insert_links": True}, xlsxturbo.ConfigurationError, r"unknown option 'insert_links'"),
            ({1: True}, xlsxturbo.ConfigurationTypeError, r"protection: keys must be strings, got int"),
            ({"sort": "yes"}, xlsxturbo.ConfigurationTypeError, r"protection: 'sort' must be a bool, got str"),
            ({"sort": 1}, xlsxturbo.ConfigurationTypeError, r"protection: 'sort' must be a bool, got int"),
            ({"password": 1234}, xlsxturbo.ConfigurationTypeError, r"protection: 'password' must be a string, got int"),
            (
                {"password": ""},
                xlsxturbo.ConfigurationError,
                r"protection: 'password' is an empty string, which sets no password",
            ),
            (
                {"password": "pässword"},
                xlsxturbo.ConfigurationError,
                r"'password' holds a character that is not printable ASCII, and a password may hold only "
                r"printable ASCII",
            ),
            ({"password": "密码"}, xlsxturbo.ConfigurationError, r"may hold only printable ASCII"),
            ({"password": "a\tb"}, xlsxturbo.ConfigurationError, r"holds a character that is not printable ASCII"),
            ({"password": "a\x7fb"}, xlsxturbo.ConfigurationError, r"holds a character that is not printable ASCII"),
            ({"password": "a\ud800"}, xlsxturbo.ConfigurationError, r"'password' holds a lone surrogate"),
            (
                {"password": "x" * 256},
                xlsxturbo.ConfigurationError,
                r"'password' is longer than 255 characters, the most Excel takes$",
            ),
            (
                {"select_unlocked_cells": False},
                xlsxturbo.ConfigurationError,
                r"'select_unlocked_cells' is False while 'select_locked_cells' is left at its default, True",
            ),
            (
                {"select_unlocked_cells": False, "select_locked_cells": True},
                xlsxturbo.ConfigurationError,
                r"'select_unlocked_cells' is False while 'select_locked_cells' is True",
            ),
            ("yes", xlsxturbo.ConfigurationTypeError, r"protection must be True, False or a dict, got str"),
            (1, xlsxturbo.ConfigurationTypeError, r"protection must be True, False or a dict, got int"),
            (["sort"], xlsxturbo.ConfigurationTypeError, r"protection must be True, False or a dict, got list"),
        ],
        ids=lambda v: repr(v)[:30],
    )
    def test_bad_value_is_refused(self, protection: Any, error: type[Exception], message: str, tmp_path: Path) -> None:
        """Refused before the workbook is written; df_to_xlsx names the sheet."""
        target = tmp_path / "x.xlsx"
        with pytest.raises(error, match=r"^sheet 'Sheet1': protection") as info:
            xlsxturbo.df_to_xlsx(_frame(), target, protection=protection)
        assert re.search(message, str(info.value))
        assert not target.exists()

    def test_unknown_key_lists_every_key(self, tmp_path: Path) -> None:
        """The message lists the valid keys in full."""
        with pytest.raises(xlsxturbo.ConfigurationError) as info:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", protection=_untyped({"nope": 1}))
        assert str(info.value).endswith(", ".join(ProtectionOptions.__annotations__))


PW = "Qz7^Jw"  # Shares no three characters with any message.
# (password, what the refusal says) for every way a password is refused.
PASSWORD_REFUSALS: list[tuple[object, str]] = [
    ("", "is an empty string"),
    (PW * 50, "is longer than 255 characters"),
    (PW + "ß" + PW, "not printable ASCII"),
    (PW + "密码" + PW, "not printable ASCII"),
    (PW + "\x01" + PW, "not printable ASCII"),
    (PW + "\t" + PW, "not printable ASCII"),
    (PW + "\x7f" + PW, "not printable ASCII"),
    (PW + "\ud800" + PW, "holds a lone surrogate"),
    (PW.encode(), "must be a string, got bytes"),
    ([PW], "must be a string, got list"),
    (7357, "must be a string, got int"),
]


class TestPasswordNeverInMessages:
    """No refusal quotes a password, a part of it, or any character of it."""

    @pytest.mark.parametrize("where", ["sheet", "range"])
    @pytest.mark.parametrize(("password", "says"), PASSWORD_REFUSALS, ids=lambda v: repr(v)[:20])
    def test_refusal_does_not_quote_it(self, password: object, says: str, where: str, tmp_path: Path) -> None:
        """Neither three characters in a row nor any character outside printable ASCII reach the message."""
        protection: Any = (
            {"password": password}
            if where == "sheet"
            else {"unprotected_ranges": [{"range": "B2", "password": password}]}
        )
        with pytest.raises(xlsxturbo.OptionError) as info:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", protection=protection)
        message = str(info.value)
        assert says in message
        assert ("['password']" in message) is (where == "range")
        text = password.decode() if isinstance(password, bytes) else str(password)
        if isinstance(password, list):
            text = PW
        leaked = {text[i : i + 3] for i in range(len(text) - 2)} & {
            message[i : i + 3] for i in range(len(message) - 2)
        }
        assert leaked == set(), leaked
        assert [c for c in text if not " " <= c <= "~" and c in message] == []
        assert [c for c in text if not " " <= c <= "~" and c in repr(info.value)] == []
        # A chained exception would carry the text into a traceback.
        assert info.value.__cause__ is None
        assert info.value.__context__ is None

    def test_the_check_can_fail(self) -> None:
        """The overlap test above finds a password quoted in part."""
        message = f"'password' contains {PW[2:5]!r}"
        overlap = {PW[i : i + 3] for i in range(len(PW) - 2)} & {message[i : i + 3] for i in range(len(message) - 2)}
        assert overlap == {PW[2:5]}


class TestNumpyBool:
    """``numpy.bool_`` is taken wherever a bool is, as the other options take it."""

    def test_switch_and_permission(self, tmp_path: Path) -> None:
        """protection=np.bool_(True) protects; a numpy bool permission is written as a bool."""
        import numpy as np

        on = tmp_path / "on.xlsx"
        off = tmp_path / "off.xlsx"
        perm = tmp_path / "perm.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), on, protection=_untyped(np.bool_(True)))
        xlsxturbo.df_to_xlsx(_frame(), off, protection=_untyped(np.bool_(False)))
        xlsxturbo.df_to_xlsx(_frame(), perm, protection=_untyped({"sort": np.bool_(True)}))
        assert _protection(on) == DEFAULT
        assert _protection(off) is None
        assert _protection(perm) == '<sheetProtection sheet="1" objects="1" scenarios="1" sort="0"/>'


class TestWithOtherOptions:
    """Protection beside a table, a filter, locked formats and constant memory."""

    def test_table_and_autofilter(self, tmp_path: Path) -> None:
        """A protected sheet keeps its table and its filter; autofilter lets users filter."""
        table = tmp_path / "table.xlsx"
        plain = tmp_path / "plain.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), table, table_style="Medium9", protection={"autofilter": True, "sort": True})
        xlsxturbo.df_to_xlsx(_frame(), plain, autofilter=True, protection={"autofilter": True})
        assert 'autoFilter="0"' in (_protection(table) or "")
        assert "<tableParts" in _sheet(table)
        assert 'autoFilter="0"' in (_protection(plain) or "")
        assert '<autoFilter ref="A1:B6"/>' in _sheet(plain)

    def test_unlocked_column(self, tmp_path: Path) -> None:
        """A column format with locked=False writes an unlocked cell style next to the protection."""
        path = tmp_path / "unlocked.xlsx"
        xlsxturbo.df_to_xlsx(
            _frame(), path, column_formats={"Score": {"locked": False}}, protection={"password": "password"}
        )
        assert '<protection locked="0"/>' in _part(path, "xl/styles.xml")
        assert _protection(path) == '<sheetProtection password="83AF" sheet="1" objects="1" scenarios="1"/>'

    def test_constant_memory(self, tmp_path: Path) -> None:
        """Set after the rows, the protection and its ranges reach a streamed sheet, without a warning."""
        protection: ProtectionOptions = {
            "password": "password",
            "sort": True,
            "unprotected_ranges": ["B2:B6", {"range": "D1", "name": "Notes", "password": "x"}],
        }
        path = tmp_path / "cm.xlsx"
        control = tmp_path / "plain.xlsx"
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.df_to_xlsx(_frame(), path, protection=protection, autofilter=True, constant_memory=True)
            xlsxturbo.dfs_to_xlsx([(_frame(), "A")], tmp_path / "cm2.xlsx", protection=True, constant_memory=True)
        xlsxturbo.df_to_xlsx(_frame(), control, protection=protection, autofilter=True)
        streamed = _sheet(path)
        assert _protection(path) == _protection(control)
        assert _protection(path) == '<sheetProtection password="83AF" sheet="1" objects="1" scenarios="1" sort="0"/>'
        assert _ranges(path) == _ranges(control) == [
            '<protectedRange sqref="B2:B6" name="Range1"/>',
            '<protectedRange password="CEBA" sqref="D1" name="Notes"/>',
        ]
        assert streamed.index("</sheetData>") < streamed.index("<sheetProtection")
        assert _protection(tmp_path / "cm2.xlsx") == DEFAULT


class TestEntryPoints:
    """dfs_to_xlsx takes it workbook-wide and per sheet."""

    def test_the_keyword_applies_to_every_sheet(self, tmp_path: Path) -> None:
        """The workbook-wide default reaches each sheet."""
        path = tmp_path / "wb.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], path, protection={"sort": True})
        for n in (1, 2):
            assert _protection(path, n) == '<sheetProtection sheet="1" objects="1" scenarios="1" sort="0"/>'

    def test_a_per_sheet_value_replaces_the_keyword(self, tmp_path: Path) -> None:
        """Override, the two off switches, None inheriting and True, side by side."""
        path = tmp_path / "wb.xlsx"
        sheets: list[tuple[pd.DataFrame, str, SheetOptions]] = [
            (_frame(), "Over", {"protection": {"format_cells": True}}),
            (_frame(), "OffDict", {"protection": {}}),
            (_frame(), "OffFalse", {"protection": False}),
            (_frame(), "Inherit", {"protection": None}),
            (_frame(), "Defaults", {"protection": True}),
            (_frame(), "Absent", {}),
        ]
        xlsxturbo.dfs_to_xlsx(sheets, path, protection={"sort": True, "unprotected_ranges": ["B2"]})
        over, off_dict, off_false, inherit, defaults, absent = (_protection(path, n) for n in range(1, 7))
        assert over == '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0"/>'
        assert _ranges(path, 1) == []
        assert off_dict is None
        assert off_false is None
        assert _ranges(path, 2) == _ranges(path, 3) == []
        sorted_ = '<sheetProtection sheet="1" objects="1" scenarios="1" sort="0"/>'
        assert inherit == sorted_
        assert _ranges(path, 4) == ['<protectedRange sqref="B2" name="Range1"/>']
        assert defaults == DEFAULT
        assert absent == sorted_

    def test_a_per_sheet_value_without_the_keyword(self, tmp_path: Path) -> None:
        """Only the sheet that asks is protected."""
        path = tmp_path / "wb.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A", {"protection": True}), (_frame(), "B")], path)
        assert _protection(path, 1) == DEFAULT
        assert _protection(path, 2) is None

    def test_per_sheet_context(self, tmp_path: Path) -> None:
        """A per-sheet mistake names the entry and the sheet."""
        target = tmp_path / "x.xlsx"
        bad_sort: Any = [(_frame(), "A"), (_frame(), "B", {"protection": {"sort": "x"}})]
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=r"^sheets\[1\] \('B'\): protection: 'sort' must be"):
            xlsxturbo.dfs_to_xlsx(bad_sort, target)
        bad_key: Any = {"x": 1}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"^protection: unknown option 'x'"):
            xlsxturbo.dfs_to_xlsx([(_frame(), "A")], target, protection=bad_key)
        bad_type: Any = [(_frame(), "A", {"protection": "on"})]
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=r"^sheets\[0\] \('A'\): protection must be True"):
            xlsxturbo.dfs_to_xlsx(bad_type, target)

    def test_a_pivot_tables_sheet_does_not_take_it(self, tmp_path: Path) -> None:
        """The keyword reaches every sheet of the call, not the sheet pivot_tables adds."""
        path = tmp_path / "pivot.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "Data", {"pivot_tables": {"Pivot!A3": {"rows": ["Name"]}}})], path, protection=True
        )
        assert _protection(path, 1) == DEFAULT
        assert _protection(path, 2) is None


class TestSeveralFrames:
    """On a sheet with several frames protection describes the sheet: the first entry decides."""

    def test_the_keyword_is_applied_once(self, tmp_path: Path) -> None:
        """Two frames on one sheet get one protection and one copy of each range."""
        path = tmp_path / "s.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "S"), (_frame(), "S", {"startrow": 8})],
            path,
            protection={"unprotected_ranges": ["B2", {"range": "C2", "name": "Two"}]},
        )
        assert _sheet(path).count("<sheetProtection") == 1
        assert _ranges(path) == [
            '<protectedRange sqref="B2" name="Range1"/>',
            '<protectedRange sqref="C2" name="Two"/>',
        ]

    def test_the_first_entrys_value_wins_over_the_keyword(self, tmp_path: Path) -> None:
        """The first entry's dict reaches the sheet; a later entry inherits nothing of its own."""
        path = tmp_path / "s.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "S", {"protection": {"sort": True}}), (_frame(), "S", {"startrow": 8})],
            path,
            protection={"format_cells": True},
        )
        assert _protection(path) == '<sheetProtection sheet="1" objects="1" scenarios="1" sort="0"/>'

    @pytest.mark.parametrize("value", [True, False, {}, {"sort": True}])
    def test_a_later_entry_may_not_set_it(self, value: Any, tmp_path: Path) -> None:
        """Refused by name, like every whole-sheet option, even as an off switch."""
        pattern = r"sheets\[1\] \('S'\): 'protection' describes the whole sheet"
        with pytest.raises(xlsxturbo.ConfigurationError, match=pattern):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "S"), (_frame(), "S", {"startrow": 8, "protection": value})],
                tmp_path / "s.xlsx",
            )


class TestExportOptions:
    """The bundle carries protection to both lowerings."""

    def test_both_lowerings_carry_it(self, tmp_path: Path) -> None:
        """As a keyword and as a per-sheet option, True as well as a dict."""
        cases: list[tuple[ProtectionOptions | bool, str]] = [(True, DEFAULT), ({"sort": True}, 'sort="0"')]
        for protection, expected in cases:
            bundle = ExportOptions(protection=protection)
            assert bundle.as_sheet_options() == {"protection": protection}
            a = tmp_path / "a.xlsx"
            b = tmp_path / "b.xlsx"
            xlsxturbo.df_to_xlsx(_frame(), a, **bundle.as_kwargs())
            xlsxturbo.dfs_to_xlsx([(_frame(), "Sheet1", bundle.as_sheet_options())], b)
            for path in (a, b):
                assert expected in (_protection(path) or "")

    @staticmethod
    def _dataclass_repr(bundle: ExportOptions) -> str:
        """What ``@dataclass`` itself prints for these field values."""
        reference = dataclasses.make_dataclass(
            "ExportOptions",
            [(f.name, Any, dataclasses.field(default=f.default)) for f in dataclasses.fields(ExportOptions)],
            frozen=True,
        )
        return repr(reference(**{f.name: getattr(bundle, f.name) for f in dataclasses.fields(bundle)}))

    def test_repr_hides_the_passwords(self) -> None:
        """The sheet password and every range password are shown as '***'."""
        protection: ProtectionOptions = {
            "password": "s3cret-sheet",
            "sort": True,
            "unprotected_ranges": ["B2", {"range": "C2", "name": "One", "password": "s3cret-range"}, {"range": "D2"}],
        }
        bundle = ExportOptions(protection=protection, table_style="Medium9")
        shown = repr(bundle)
        assert "s3cret" not in shown
        assert "s3cret" not in str(bundle)
        assert (
            "protection={'password': '***', 'sort': True, 'unprotected_ranges': "
            "['B2', {'range': 'C2', 'name': 'One', 'password': '***'}, {'range': 'D2'}]}"
        ) in shown
        # Every other field is printed as the dataclass prints it.
        assert shown == self._dataclass_repr(bundle).replace("'s3cret-sheet'", "'***'").replace(
            "'s3cret-range'", "'***'"
        )
        tuple_ranges = ExportOptions(protection={"unprotected_ranges": ({"range": "B2", "password": "s3cret"},)})
        assert "'unprotected_ranges': ({'range': 'B2', 'password': '***'},)" in repr(tuple_ranges)
        proxy = ExportOptions(protection=_untyped(MappingProxyType({"password": "s3cret"})))
        assert "s3cret" not in repr(proxy)

    def test_password_in_a_non_list_sequence_is_masked(self, tmp_path: Path) -> None:
        """A supported range sequence is safe to log and retains its password for export."""
        marker = "synthetic-range-password"
        entry: UnprotectedRange = {"range": "B2", "password": marker}
        ranges: UserList[str | UnprotectedRange] = UserList([entry])
        options = ExportOptions(protection={"unprotected_ranges": ranges})
        for shown in (repr(options), str(options)):
            assert "'password': '***'" in shown
            assert marker not in shown
        assert entry["password"] == marker
        path = tmp_path / "protected.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, **options.as_kwargs())
        xlsxturbo.df_to_xlsx(_frame(), control, protection={"unprotected_ranges": [entry]})
        assert _ranges(path) == _ranges(control)
        assert 'password="' in _ranges(path)[0]

    @pytest.mark.parametrize(
        "kwargs",
        [
            {},
            {"protection": True},
            {"protection": {"sort": True, "unprotected_ranges": ["B2", {"range": "C2", "name": "X"}]}},
            {"protection": {"password": None, "unprotected_ranges": [{"range": "C2", "password": None}]}},
            {"protection": MappingProxyType({"sort": True}), "table_style": "Medium9", "autofit": True},
            {"protection": {"unprotected_ranges": UserList(["B2"])}},
        ],
        ids=["empty", "true", "no-password", "password-none", "mapping", "sequence"],
    )
    def test_repr_without_a_password_is_the_dataclass_repr(self, kwargs: dict[str, Any]) -> None:
        """Without a password the repr is byte-identical to what @dataclass prints."""
        bundle = ExportOptions(**kwargs)
        assert repr(bundle) == self._dataclass_repr(bundle)

    def test_every_sample_value_reprs_as_the_dataclass(self) -> None:
        """A bundle with every field set, no password among them, prints as the dataclass does."""
        from tests.test_options import SAMPLE_VALUES

        bundle = ExportOptions(**SAMPLE_VALUES)
        assert repr(bundle) == self._dataclass_repr(bundle)

    def test_the_real_password_still_reaches_the_workbook(self, tmp_path: Path) -> None:
        """Masking changes the repr only: equality, hashing, replace, asdict and the lowerings keep it."""
        protection: ProtectionOptions = {
            "password": "password",
            "unprotected_ranges": [{"range": "D1", "name": "Notes", "password": "x"}],
        }
        bundle = ExportOptions(protection=protection)
        assert bundle == ExportOptions(protection=protection)
        assert bundle != ExportOptions(protection={**protection, "password": "other"})
        with pytest.raises(TypeError, match=r"unhashable type: 'dict'"):
            hash(bundle)
        assert hash(ExportOptions(protection=True)) == hash(ExportOptions(protection=True))
        assert dataclasses.replace(bundle, table_style="Medium9").protection is protection
        assert dataclasses.asdict(bundle)["protection"] == protection
        assert bundle.as_kwargs() == {"protection": protection}
        assert bundle.as_sheet_options() == {"protection": protection}
        a = tmp_path / "a.xlsx"
        b = tmp_path / "b.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), a, **bundle.as_kwargs())
        xlsxturbo.dfs_to_xlsx([(_frame(), "Sheet1", bundle.as_sheet_options())], b)
        for path in (a, b):
            assert _protection(path) == '<sheetProtection password="83AF" sheet="1" objects="1" scenarios="1"/>'
            assert _ranges(path) == ['<protectedRange password="CEBA" sqref="D1" name="Notes"/>']
