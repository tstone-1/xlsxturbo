"""The ``xlsxturbo`` console script installed by the wheel.

``python/xlsxturbo/cli.py`` wraps ``csv_to_xlsx``. The Rust binary in
``src/main.rs`` does the same for source builds, and the two must accept the same
options and exit with the same codes. Both test suites check the documented command.
"""

from __future__ import annotations

import datetime as dt
import os
import re
import subprocess
import sys
import zipfile
from importlib.metadata import entry_points
from pathlib import Path

import pytest
import xlsxturbo
from xlsxturbo import cli

from tests.helpers import REPO_ROOT, active_ws, load_workbook, repo_checkout_available


@pytest.fixture
def csv_file(tmp_path: Path) -> Path:
    """A small CSV whose date is ambiguous between US and European order.

    Args:
        tmp_path: pytest's per-test directory.

    Returns:
        The CSV path.
    """
    path = tmp_path / "in.csv"
    path.write_text("id,day\n1,01-02-2024\n")
    return path


class TestConversion:
    """What the command does when asked correctly."""

    def test_streaming(self, csv_file: Path, tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
        """Check the actual worksheet so dropping the flag at dispatch fails."""
        target = tmp_path / "out.xlsx"
        assert cli.main([str(csv_file), str(target), "--streaming", "--parallel"]) == 0
        assert capsys.readouterr().out.strip() == "OK 2 2"
        with zipfile.ZipFile(target) as book:
            assert b'inlineStr' in book.read("xl/worksheets/sheet1.xml")

    def test_success_prints_ok_and_writes_the_file(
        self, csv_file: Path, tmp_path: Path, capsys: pytest.CaptureFixture[str]
    ) -> None:
        """Exit 0, ``OK <rows> <cols>`` on stdout, and a readable workbook."""
        target = tmp_path / "out.xlsx"

        assert cli.main([str(csv_file), str(target), "--sheet-name", "Data"]) == 0

        assert capsys.readouterr().out == "OK 2 2\n"
        assert load_workbook(target).sheetnames == ["Data"]

    @pytest.mark.parametrize(("order", "expected"), [("US", dt.datetime(2024, 1, 2)), ("eu", dt.datetime(2024, 2, 1))])
    def test_date_order_reaches_the_conversion(
        self, csv_file: Path, tmp_path: Path, order: str, expected: dt.datetime
    ) -> None:
        """``--date-order`` is honoured, in any case."""
        target = tmp_path / "out.xlsx"

        assert cli.main([str(csv_file), str(target), "-d", order]) == 0

        assert active_ws(load_workbook(target))["B2"].value == expected

    def test_verbose_reports_on_stderr_only(
        self, csv_file: Path, tmp_path: Path, capsys: pytest.CaptureFixture[str]
    ) -> None:
        """``-v`` never adds to stdout, which scripts parse."""
        assert cli.main([str(csv_file), str(tmp_path / "out.xlsx"), "-v", "-p"]) == 0

        captured = capsys.readouterr()
        assert captured.out == "OK 2 2\n"
        assert "Converted 2 rows x 2 cols" in captured.err
        assert "Parallel: True" in captured.err


class TestExitCodes:
    """1 means the conversion failed; 2 means the command line was wrong."""

    def test_failed_conversion_exits_1(self, tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
        """A missing input is a failed conversion, reported on stderr."""
        assert cli.main([str(tmp_path / "missing.csv"), str(tmp_path / "out.xlsx")]) == cli.EXIT_FAILURE

        captured = capsys.readouterr()
        assert captured.out == ""
        assert captured.err.startswith("Error: Failed to open input file")

    def test_invalid_date_order_exits_2(self, csv_file: Path, tmp_path: Path) -> None:
        """An invalid date order is a usage error, as in the Rust binary."""
        with pytest.raises(SystemExit) as exc:
            cli.main([str(csv_file), str(tmp_path / "out.xlsx"), "--date-order", "ymd"])
        assert exc.value.code == cli.EXIT_USAGE

    def test_missing_argument_exits_2(self) -> None:
        """The usage errors argparse catches itself use the same code."""
        with pytest.raises(SystemExit) as exc:
            cli.main(["only-one.csv"])
        assert exc.value.code == cli.EXIT_USAGE

    def test_every_accepted_date_order_is_accepted_by_csv_to_xlsx(self, csv_file: Path, tmp_path: Path) -> None:
        """The CLI's list comes from ``types.DateOrder``; the extension must agree with it.

        Agreeing means taking the value *and* reading the date that way: the
        fixture's ``01-02-2024`` is 2 January read month first and 1 February
        read day first. ``auto`` tries day first before month first, as
        ``docs/csv-conversion.md`` says.
        """
        month_first, day_first = dt.datetime(2024, 1, 2), dt.datetime(2024, 2, 1)
        expected = {
            "auto": day_first,
            "mdy": month_first,
            "us": month_first,
            "dmy": day_first,
            "eu": day_first,
            "european": day_first,
        }
        assert set(expected) == set(cli.DATE_ORDERS)
        for order in cli.DATE_ORDERS:
            out = tmp_path / f"{order}.xlsx"
            xlsxturbo.csv_to_xlsx(csv_file, out, date_order=order)
            assert active_ws(load_workbook(out))["B2"].value == expected[order], order


class TestInstallation:
    """The command is reachable the ways the docs say."""

    def test_console_script_is_registered(self) -> None:
        """The installed distribution declares ``xlsxturbo = xlsxturbo.cli:main``."""
        scripts = entry_points(group="console_scripts", name="xlsxturbo")
        assert [ep.value for ep in scripts] == ["xlsxturbo.cli:main"]

    def test_python_dash_m(self) -> None:
        """``python -m xlsxturbo`` runs the same command."""
        result = subprocess.run(
            [sys.executable, "-m", "xlsxturbo", "--version"],
            capture_output=True,
            text=True,
            check=False,
        )
        assert result.returncode == 0
        assert result.stdout.strip() == f"xlsxturbo {xlsxturbo.__version__}"


class TestDocumentedCommand:
    """The Rust and Python CLI tests independently check the same public option list."""

    @pytest.mark.skipif(not repo_checkout_available(), reason="reads the published CLI reference")
    def test_published_flags_match_the_installed_command(self) -> None:
        """Read flags from the real help output so parser implementation details are irrelevant."""
        docs = (REPO_ROOT / "docs/csv-conversion.md").read_text(encoding="utf-8")
        options = docs.split("### Options\n", 1)[1].split("\n### ", 1)[0]
        declarations = re.findall(r"^- `([^`]+)`:", options, flags=re.MULTILINE)
        result = subprocess.run(
            [sys.executable, "-m", "xlsxturbo", "--help"], capture_output=True, text=True, check=True,
            env={**os.environ, "PYTHON_COLORS": "0", "NO_COLOR": "1"},
        )
        lines = [line.strip().split("  ", 1)[0] for line in result.stdout.splitlines()
                 if line.lstrip().startswith("-")]

        def flags(rows: list[str]) -> set[str]:
            return {flag for row in rows for flag in re.findall(r"(?<!\S)--?[\w-]+", row)}

        assert "--compression-level" in flags(declarations)
        assert flags(lines) == flags(declarations)

    def test_extra_positional_is_a_usage_error(self, csv_file: Path, tmp_path: Path) -> None:
        """A third path exceeds the two documented positional arguments."""
        result = subprocess.run(  # noqa: S603 - fixed CLI, synthetic fixture paths
            [sys.executable, "-m", "xlsxturbo", str(csv_file), str(tmp_path / "out.xlsx"), "extra"],
            capture_output=True, check=False,
        )
        assert result.returncode == 2

    @pytest.mark.parametrize("level", ["+2", "002", "\N{FULLWIDTH DIGIT TWO}"])
    def test_positive_compression_spellings(self, csv_file: Path, tmp_path: Path, level: str) -> None:
        """Accept the binary's ASCII spellings and retain Python's decimal digits."""
        target = tmp_path / "out.xlsx"
        result = subprocess.run(  # noqa: S603 - fixed CLI, synthetic fixture paths
            [sys.executable, "-m", "xlsxturbo", str(csv_file), str(target), "-c", level, "-v"],
            capture_output=True, text=True, check=True,
        )
        assert "Compression: 2" in result.stderr.splitlines()
        assert result.stdout.strip() == "OK 2 2"
        assert active_ws(load_workbook(target))["A2"].value == 1
