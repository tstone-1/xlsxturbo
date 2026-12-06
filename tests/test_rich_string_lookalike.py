"""Cell text that looks like rich-string XML is written as text.

Up to rust_xlsxwriter 0.104.0 the crate told a rich string from a plain one by its text:
anything starting with ``<r>`` and ending with ``</r>`` was copied into
``sharedStrings.xml`` unescaped. A DataFrame or CSV value ``<r>abc</r>`` therefore read
back as an empty string and ``<r><t>x</t></r>`` as ``x``; upstream reports corrupt files
for such values (XlsxWriter issue #1233). rust_xlsxwriter 0.105.0 keeps rich strings in a
table of their own, so plain text is always escaped. xlsxturbo had no guard; these tests
pin the fixed behaviour on every path that writes cell text. The constant-memory path writes
inline strings, not shared ones, and was never affected; it is covered so it stays that way.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook

LOOKALIKES = ["<r>abc</r>", "<r><t>x</t></r>", "<r>unclosed<t></r>"]


def _column(path: str, column: str = "A") -> list[object]:
    """The values below the header in one column."""
    return [c.value for c in active_ws(load_workbook(path))[column][1:]]


class TestRichStringLookalike:
    """Each value reads back unchanged, and no part holds a raw ``<r>`` run for it."""

    @pytest.mark.parametrize("constant_memory", [False, True])
    def test_dataframe(self, tmp_xlsx: str, constant_memory: bool) -> None:
        """A DataFrame column, on the shared-string and the constant-memory path."""
        xlsxturbo.df_to_xlsx(pd.DataFrame({"s": LOOKALIKES}), tmp_xlsx, constant_memory=constant_memory)
        assert _column(tmp_xlsx) == LOOKALIKES
        with zipfile.ZipFile(tmp_xlsx) as package:
            text = "".join(package.read(n).decode("utf-8") for n in package.namelist() if n.endswith(".xml"))
        assert "<r>" not in text

    def test_csv(self, tmp_xlsx: str, tmp_path: Path) -> None:
        """A CSV value."""
        source = tmp_path / "in.csv"
        source.write_text("s\n" + "\n".join(LOOKALIKES) + "\n", encoding="utf-8")
        xlsxturbo.csv_to_xlsx(str(source), tmp_xlsx)
        assert _column(tmp_xlsx) == LOOKALIKES

    def test_header(self, tmp_xlsx: str) -> None:
        """A column name written as the header cell."""
        xlsxturbo.df_to_xlsx(pd.DataFrame({LOOKALIKES[0]: [1]}), tmp_xlsx)
        assert active_ws(load_workbook(tmp_xlsx))["A1"].value == LOOKALIKES[0]

    def test_beside_real_rich_text(self, tmp_xlsx: str) -> None:
        """A real rich-text cell keeps its runs; the look-alike stays plain text."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"s": [LOOKALIKES[0]]}),
            tmp_xlsx,
            rich_text={"B2": ["plain ", ("bold", {"bold": True})]},
        )
        ws = active_ws(load_workbook(tmp_xlsx))
        assert ws["A2"].value == LOOKALIKES[0]
        assert ws["B2"].value == "plain bold"
        with zipfile.ZipFile(tmp_xlsx) as package:
            shared = package.read("xl/sharedStrings.xml").decode("utf-8")
        assert shared.count("<r>") == 2
        assert shared.count("<b/>") == 1
