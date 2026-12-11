"""Compare xlsxturbo's output with workbooks Microsoft Excel wrote itself.

``tests/excel_native/`` holds one small workbook per edge case, saved by Excel
(``scripts/make_excel_native_fixtures.ps1``); ``cases.json`` beside them records
the Excel version, the steps, the cells and the behaviour expected of xlsxturbo.
Each test here writes the same values with xlsxturbo and compares the XML of
the cells with what Excel stored: where the two agree it asserts that, and
where they differ on purpose it pins both sides, so a change on either side
fails here and has to be decided.

What Excel *makes* of xlsxturbo's XML (a recalculated formula, a cell it counts
as blank) only Excel can tell. ``TestReadInExcel`` asks it through
``scripts/excel_read_cells.ps1`` and runs only with ``XLSXTURBO_EXCEL=1`` on
Windows with Excel installed.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import REPO_ROOT, repo_checkout_available

NATIVE = Path(__file__).resolve().parent / "excel_native"
CASES: dict[str, Any] = json.loads((NATIVE / "cases.json").read_text(encoding="utf-8"))

# The typed date entries of dates_1900.xlsx and dates_1904.xlsx, rows 2 to 9.
TYPED_DATES = [
    "1900-01-01", "1900-02-28", "1900-02-29", "1900-03-01", "1904-01-01",
    "2024-01-15 13:45:30", "9999-12-31", "1899-12-31",
]
# The same as Python values; Python has no 1900-02-29.
PY_DATES: list[object] = [
    dt.date(1900, 1, 1), dt.date(1900, 2, 28), None, dt.date(1900, 3, 1), dt.date(1904, 1, 1),
    dt.datetime(2024, 1, 15, 13, 45, 30), dt.date(9999, 12, 31), dt.date(1899, 12, 31),
]
EPOCH_1904_OFFSET = 1462  # days from 1900-system serial 0 to 1904-01-01
FORMULAS = {"f": "=A{row}*2", "s": '="x"&A{row}', "b": "=A{row}>1", "e": "=1/0", "z": '=""'}
LOOKALIKES = ["=1+1", "001", "TRUE", "  pad  ", "_x0041_", "a\x01b"]
BIG_INTEGERS = [9007199254740993, 12345678901234567890, 123456789012345, 9007199254740992]


@dataclass(frozen=True)
class Cell:
    """One ``<c>`` element: its type, style, formula, value and shared string."""

    t: str | None
    s: int
    f: str | None
    v: str | None
    si: str | None  # the raw <si> XML of a shared string

    @property
    def text(self) -> str | None:
        """The shared string's text with the XML entities and ``_xHHHH_`` escapes undone."""
        if self.si is None:
            return None
        raw = "".join(re.findall(r"<t[^>]*>([^<]*)</t>", self.si))
        raw = raw.replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
        return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), raw)


@dataclass(frozen=True)
class Book:
    """The parts of a workbook these tests compare."""

    cells: dict[str, Cell]
    workbook_xml: str
    quote_prefix_styles: frozenset[int]


def read_book(path: Path) -> Book:
    """Parse the first sheet's cells, shared strings and styles of ``path``."""
    with zipfile.ZipFile(path) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
        names = z.namelist()
        sst = z.read("xl/sharedStrings.xml").decode("utf-8") if "xl/sharedStrings.xml" in names else ""
        styles = z.read("xl/styles.xml").decode("utf-8")
        workbook_xml = z.read("xl/workbook.xml").decode("utf-8")
    strings = re.findall(r"<si>.*?</si>", sst, flags=re.S)
    xfs_block = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", styles, flags=re.S)
    assert xfs_block is not None
    xfs = re.findall(r"<xf [^>]*>", xfs_block.group(1))
    quote = frozenset(i for i, xf in enumerate(xfs) if 'quotePrefix="1"' in xf)
    cells: dict[str, Cell] = {}
    for m in re.finditer(r"<c ([^>]*?)(?:/>|>(.*?)</c>)", sheet, flags=re.S):
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
        body = m.group(2) or ""
        f = re.search(r"<f[^>]*>(.*?)</f>|<f[^>]*/>", body, flags=re.S)
        v = re.search(r"<v>(.*?)</v>|<v/>", body, flags=re.S)
        value = None if v is None else (v.group(1) or "")
        t = attrs.get("t")
        cells[attrs["r"]] = Cell(
            t=t,
            s=int(attrs.get("s", "0")),
            f=None if f is None else (f.group(1) or ""),
            v=value,
            si=strings[int(value)] if t == "s" and value is not None else None,
        )
    return Book(cells, workbook_xml, quote)


def native(name: str) -> Book:
    """Read one of the Excel-written fixtures."""
    return read_book(NATIVE / name)


def turbo(tmp_path: Path, df: pd.DataFrame, **kwargs: Any) -> Book:
    """Write ``df`` with ``df_to_xlsx`` and read the result."""
    out = tmp_path / "turbo.xlsx"
    xlsxturbo.df_to_xlsx(df, str(out), **kwargs)
    return read_book(out)


def turbo_csv(tmp_path: Path, header: str, rows: list[str]) -> Book:
    """Write a one-column CSV with ``csv_to_xlsx`` and read the result."""
    csv_path = tmp_path / "typed.csv"
    csv_path.write_bytes(("\n".join([header, *rows]) + "\n").encode("utf-8"))
    out = tmp_path / "csv.xlsx"
    xlsxturbo.csv_to_xlsx(str(csv_path), str(out))
    return read_book(out)


def number(cell: Cell) -> float:
    """The value of an untyped numeric cell."""
    assert cell.t is None
    assert cell.v is not None
    return float(cell.v)


class TestFixtures:
    """The originals are unchanged, fully described and name nobody."""

    def test_every_file_is_listed_with_its_digest(self) -> None:
        """A fixture that was opened and re-saved, added or lost fails here."""
        listed = {entry["file"]: entry["sha256"] for entry in CASES["files"]}
        on_disk = {p.name for p in NATIVE.glob("*.xlsx")}
        assert on_disk == set(listed)
        assert len(listed) == 9  # emptiness control: a lost glob would compare two empty sets
        for name, digest in listed.items():
            assert hashlib.sha256((NATIVE / name).read_bytes()).hexdigest() == digest, (
                f"{name} changed: it is an Excel original, regenerate it with "
                "scripts/make_excel_native_fixtures.ps1 instead of editing it"
            )

    def test_every_case_records_steps_and_cells(self) -> None:
        """Version, steps, cells and expected behaviour are recorded for every file."""
        for key in ("product", "version", "locale", "created"):
            assert CASES["excel"][key]
        for entry in CASES["files"]:
            assert entry["steps"], entry["file"]
            assert entry["cells"], entry["file"]
            for cell in entry["cells"].values():
                assert cell["excel"], entry["file"]
                assert cell["xlsxturbo"], entry["file"]

    @pytest.mark.parametrize("name", sorted(p.name for p in NATIVE.glob("*.xlsx")))
    def test_no_fixture_names_a_person_or_a_folder(self, name: str) -> None:
        """Excel records the Office user name and the save folder unless told not to."""
        with zipfile.ZipFile(NATIVE / name) as z:
            core = z.read("docProps/core.xml").decode("utf-8")
            workbook_xml = z.read("xl/workbook.xml").decode("utf-8")
        for tag in ("dc:creator", "cp:lastModifiedBy"):
            m = re.search(rf"<{tag}>([^<]*)</{tag}>|<{tag}/>", core)
            assert m is None or not m.group(1), f"{name}: {tag} is {m.group(1)!r}"
        assert "absPath" not in workbook_xml

    def test_the_fixtures_really_come_from_excel(self) -> None:
        """Each file names Excel and the recorded version as the application that saved it."""
        for name in (p.name for p in NATIVE.glob("*.xlsx")):
            with zipfile.ZipFile(NATIVE / name) as z:
                app = z.read("docProps/app.xml").decode("utf-8")
            assert "<Application>Microsoft Excel</Application>" in app, name
            assert f"<AppVersion>{CASES['excel']['app_version_in_file']}</AppVersion>" in app, name


class TestBlankAndEmptyString:
    """Excel tells a blank cell, an empty string and a formula giving "" apart."""

    def test_excel_side(self) -> None:
        """A2 has no element, A3 is empty text, A4 a formula, A5 a styled blank."""
        cells = native("blank_and_empty_string.xlsx").cells
        assert "A2" not in cells
        assert cells["A3"].t == "s"
        assert cells["A3"].text == ""
        assert cells["A4"] == Cell(t="str", s=0, f='""', v="", si=None)
        assert cells["A5"].v is None
        assert cells["A5"].s != 0
        assert [cells[f"B{r}"].v for r in range(2, 6)] == ["1", "0", "0", "1"]  # ISBLANK

    def test_none_and_empty_string_are_both_a_blank_cell(self, tmp_path: Path) -> None:
        """'' is written like Excel's untouched A2, never like its empty text A3."""
        book = turbo(tmp_path, pd.DataFrame({"value": [None, "", "x"]}))
        assert "A2" not in book.cells
        assert "A3" not in book.cells
        assert book.cells["A4"].text == "x"  # control: the column itself was written

    def test_formula_giving_empty_string(self, tmp_path: Path) -> None:
        """Same formula as Excel's A4; the cached result is 0 instead of ''."""
        excel = native("blank_and_empty_string.xlsx").cells["A4"]
        book = turbo(tmp_path, pd.DataFrame({"n": [1]}), formula_columns={"z": '=""'})
        assert book.cells["B2"].f == excel.f
        assert (book.cells["B2"].t, book.cells["B2"].v) == (None, "0")
        assert (excel.t, excel.v) == ("str", "")

    def test_formatted_blank(self, tmp_path: Path) -> None:
        """A missing value in a formatted column is a styled cell without a value, as in Excel."""
        excel = native("blank_and_empty_string.xlsx").cells["A5"]
        book = turbo(tmp_path, pd.DataFrame({"value": [None, 1.5]}),
                     column_formats={"value": {"num_format": "0.00"}})
        cell = book.cells["A2"]
        assert (cell.t, cell.f, cell.v) == (excel.t, excel.f, excel.v) == (None, None, None)
        assert cell.s != 0
        assert book.cells["A3"].v == "1.5"


class TestDates1900:
    """Serial numbers in the 1900 date system, the system xlsxturbo always writes."""

    EQUAL_ROWS = (5, 6, 7, 8)  # 1900-03-01, 1904-01-01, the datetime, 9999-12-31

    def test_excel_side(self) -> None:
        """Excel stores serials 1-59 before its phantom 60 and text before 1900."""
        cells = native("dates_1900.xlsx").cells
        assert [cells[f"A{r}"].v for r in range(2, 9)] == [
            "1", "59", "60", "61", "1462", "45306.573263888888", "2958465"]
        assert cells["A9"].text == "1899-12-31"

    @staticmethod
    def check(book: Book) -> None:
        """Equal serials from 1900-03-01 on, text before, as pinned in cases.json."""
        excel = native("dates_1900.xlsx").cells
        for r in TestDates1900.EQUAL_ROWS:
            assert number(book.cells[f"A{r}"]) == number(excel[f"A{r}"]), f"A{r}"
        # Before 1900-03-01 Excel stores serials 1-59, xlsxturbo writes the date as text.
        assert book.cells["A2"].text == "1900-01-01"
        assert excel["A2"].v == "1"
        assert book.cells["A3"].text == "1900-02-28"
        assert excel["A3"].v == "59"
        assert book.cells["A9"].text == excel["A9"].text == "1899-12-31"

    def test_python_dates(self, tmp_path: Path) -> None:
        """Python dates and a datetime in a frame."""
        book = turbo(tmp_path, pd.DataFrame({"date": pd.Series(PY_DATES, dtype=object)}))
        self.check(book)
        assert "A4" not in book.cells  # None where Excel has its phantom 1900-02-29

    def test_csv_texts_typed_into_excel(self, tmp_path: Path) -> None:
        """The very texts typed into Excel, converted from a CSV."""
        book = turbo_csv(tmp_path, "date", TYPED_DATES)
        self.check(book)
        assert book.cells["A4"].text == "1900-02-29"
        assert native("dates_1900.xlsx").cells["A4"].v == "60"


class TestDates1904:
    """xlsxturbo has no 1904 mode; its serials are the 1904 ones plus 1462."""

    def test_excel_side(self) -> None:
        """The 1904 workbook is flagged, and dates before 1904 are text in it."""
        book = native("dates_1904.xlsx")
        assert re.search(r'<workbookPr [^>]*date1904="1"', book.workbook_xml)
        assert [book.cells[f"A{r}"].text for r in range(2, 6)] == TYPED_DATES[:4]
        assert [book.cells[f"A{r}"].v for r in (6, 7, 8)] == ["0", "43844.573263888888", "2957003"]

    def test_serials_are_1900_based(self, tmp_path: Path) -> None:
        """No date1904 flag, and each serial is Excel's 1904 serial plus 1462."""
        excel = native("dates_1904.xlsx").cells
        book = turbo(tmp_path, pd.DataFrame({"date": pd.Series(PY_DATES, dtype=object)}))
        assert "date1904" not in book.workbook_xml
        for r in (6, 7, 8):
            assert number(book.cells[f"A{r}"]) == number(excel[f"A{r}"]) + EPOCH_1904_OFFSET, f"A{r}"


class TestFormulaCachedResults:
    """Same formula text as Excel; the cached result is 0 and Excel recalculates on open."""

    def test_excel_side(self) -> None:
        """Excel caches a number, text, a Boolean, an error and empty text, each typed."""
        cells = native("formula_cached_results.xlsx").cells
        assert [(cells[f"{c}2"].t, cells[f"{c}2"].v) for c in "BCDEF"] == [
            (None, "2"), ("str", "x1"), ("b", "0"), ("e", "#DIV/0!"), ("str", "")]
        assert [cells[f"{c}3"].v for c in "BCD"] == ["4", "x2", "1"]

    def test_formula_text_matches_and_result_is_zero(self, tmp_path: Path) -> None:
        """Every <f> equals Excel's; every cached value is an untyped 0; full calc on load."""
        excel = native("formula_cached_results.xlsx")
        book = turbo(tmp_path, pd.DataFrame({"n": [1, 2]}), formula_columns=FORMULAS)
        compared = 0
        for col in "BCDEF":
            for row in (2, 3):
                ours, theirs = book.cells[f"{col}{row}"], excel.cells[f"{col}{row}"]
                assert ours.f == theirs.f, f"{col}{row}"
                assert (ours.t, ours.v) == (None, "0"), f"{col}{row}"
                compared += 1
        assert compared == 10
        assert re.search(r'<calcPr [^>]*fullCalcOnLoad="1"', book.workbook_xml)
        assert "fullCalcOnLoad" not in excel.workbook_xml


class TestTextLookalikes:
    """Strings Excel would read as something else, and strings that need escaping."""

    def test_excel_side(self) -> None:
        """The apostrophe-typed cells carry quotePrefix; the others do not."""
        book = native("text_lookalikes.xlsx")
        assert [book.cells[f"A{r}"].text for r in range(2, 8)] == LOOKALIKES
        assert [book.cells[f"A{r}"].s in book.quote_prefix_styles for r in range(2, 8)] == [
            True, True, True, False, False, False]

    def test_same_strings_without_quote_prefix(self, tmp_path: Path) -> None:
        """Byte-identical shared strings, escapes included, but no quote marker by default."""
        excel = native("text_lookalikes.xlsx")
        book = turbo(tmp_path, pd.DataFrame({"text": LOOKALIKES}))
        for r in range(2, 8):
            ours, theirs = book.cells[f"A{r}"], excel.cells[f"A{r}"]
            assert ours.t == theirs.t == "s", f"A{r}"
            assert ours.si == theirs.si, f"A{r}"
        assert book.quote_prefix_styles == frozenset()

    def test_quote_prefix_option_writes_excels_marker(self, tmp_path: Path) -> None:
        """quote_prefix=True gives the cells the marker Excel's apostrophe gives."""
        excel = native("text_lookalikes.xlsx")
        book = turbo(tmp_path, pd.DataFrame({"text": LOOKALIKES[:3]}),
                     column_formats={"text": {"quote_prefix": True}})
        for r in (2, 3, 4):
            ours, theirs = book.cells[f"A{r}"], excel.cells[f"A{r}"]
            assert ours.si == theirs.si, f"A{r}"
            assert ours.s in book.quote_prefix_styles, f"A{r}"
            assert theirs.s in excel.quote_prefix_styles, f"A{r}"


class TestLargeIntegers:
    """Excel cuts typed numbers to 15 digits; xlsxturbo keeps every digit."""

    def test_excel_side(self) -> None:
        """Excel stores the typed integers cut to 15 significant digits."""
        cells = native("large_integers.xlsx").cells
        assert [cells[f"A{r}"].v for r in range(2, 6)] == [
            "9007199254740990", "1.23456789012345E+19", "123456789012345", "9007199254740990"]

    def test_digits_are_kept(self, tmp_path: Path) -> None:
        """Past 2**53 an int is text; up to it, an exact number."""
        book = turbo(tmp_path, pd.DataFrame({"big": pd.Series(BIG_INTEGERS, dtype=object)}))
        assert book.cells["A2"].text == "9007199254740993"
        assert book.cells["A3"].text == "12345678901234567890"
        assert (book.cells["A4"].t, book.cells["A4"].v) == (None, "123456789012345")
        assert (book.cells["A5"].t, book.cells["A5"].v) == (None, "9007199254740992")


# ---------------------------------------------------------------------------
# What Excel reads: opt-in, Windows with Excel only.

PWSH = shutil.which("pwsh")
EXCEL_WANTED = os.environ.get("XLSXTURBO_EXCEL") == "1"


def excel_read(path: Path, cells: list[str]) -> dict[str, Any]:
    """Ask Excel what it reads from ``cells`` of the first sheet of ``path``."""
    assert PWSH is not None
    run = subprocess.run(  # noqa: S603 - fixed repository script and resolved interpreter
        [PWSH, "-NoProfile", "-File", str(REPO_ROOT / "scripts" / "excel_read_cells.ps1"),
         "-Path", str(path), "-Cells", ",".join(cells)],
        capture_output=True, text=True, encoding="utf-8", timeout=180, check=False,
    )
    assert run.returncode == 0, run.stdout + run.stderr
    result: dict[str, Any] = json.loads(run.stdout.strip().splitlines()[-1])
    return result


def seen(cell: dict[str, Any]) -> tuple[Any, ...]:
    """The value, its type and ISBLANK, as Excel reports them."""
    return (cell["value"], cell["type"], cell["isblank"])


@pytest.mark.skipif(
    not (EXCEL_WANTED and sys.platform == "win32" and PWSH and repo_checkout_available()),
    reason="reads cells in Excel: set XLSXTURBO_EXCEL=1 on Windows with Excel",
)
class TestReadInExcel:
    """Excel's reading of xlsxturbo's cells against its reading of its own."""

    def test_formulas_recalculate_to_excels_results(self, tmp_path: Path) -> None:
        """On open Excel computes exactly the results it cached in its own file."""
        cells = [f"{c}{r}" for c in "BCDEF" for r in (2, 3)]
        theirs = excel_read(NATIVE / "formula_cached_results.xlsx", cells)["cells"]
        out = tmp_path / "turbo.xlsx"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"n": [1, 2]}), str(out), formula_columns=FORMULAS)
        ours = excel_read(out, cells)["cells"]
        for cell in cells:
            assert seen(ours[cell]) == seen(theirs[cell]), cell
            assert ours[cell]["text"] == theirs[cell]["text"], cell

    def test_blank_and_empty_string(self, tmp_path: Path) -> None:
        """Excel reads both of xlsxturbo's cells as blank, and its own empty text as not."""
        theirs = excel_read(NATIVE / "blank_and_empty_string.xlsx", ["A2", "A3"])["cells"]
        out = tmp_path / "turbo.xlsx"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"value": [None, ""]}), str(out))
        ours = excel_read(out, ["A2", "A3"])["cells"]
        assert seen(ours["A2"]) == seen(theirs["A2"]) == (None, "null", True)
        assert seen(ours["A3"]) == (None, "null", True)
        assert seen(theirs["A3"]) == ("", "String", False)

    def test_dates_and_numbers(self, tmp_path: Path) -> None:
        """Equal date values in the 1900 system; Excel keeps xlsxturbo's 2**53 exactly."""
        out = tmp_path / "turbo.xlsx"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"date": pd.Series(PY_DATES, dtype=object)}), str(out))
        cells = [f"A{r}" for r in TestDates1900.EQUAL_ROWS] + ["A9"]
        ours = excel_read(out, cells)
        theirs = excel_read(NATIVE / "dates_1900.xlsx", cells)
        assert ours["date1904"] is False
        for cell in cells:
            assert seen(ours["cells"][cell]) == seen(theirs["cells"][cell]), cell
        big = tmp_path / "big.xlsx"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"big": pd.Series(BIG_INTEGERS, dtype=object)}), str(big))
        read = excel_read(big, ["A2", "A5"])["cells"]
        assert (read["A2"]["value"], read["A2"]["type"]) == ("9007199254740993", "String")
        assert (read["A5"]["value"], read["A5"]["type"]) == (9007199254740992.0, "Double")

    def test_quote_prefix(self, tmp_path: Path) -> None:
        """No apostrophe marker by default; quote_prefix=True gives Excel's marker."""
        theirs = excel_read(NATIVE / "text_lookalikes.xlsx", ["A2", "A3", "A4"])["cells"]
        out = tmp_path / "turbo.xlsx"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"text": LOOKALIKES[:3]}), str(out))
        ours = excel_read(out, ["A2", "A3", "A4"])["cells"]
        marked = tmp_path / "marked.xlsx"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"text": LOOKALIKES[:3]}), str(marked),
                             column_formats={"text": {"quote_prefix": True}})
        with_marker = excel_read(marked, ["A2", "A3", "A4"])["cells"]
        for cell in ("A2", "A3", "A4"):
            assert theirs[cell]["prefix"] == with_marker[cell]["prefix"] == "'"
            assert ours[cell]["prefix"] == ""
            assert (ours[cell]["value"], ours[cell]["type"]) == (theirs[cell]["value"], "String")
