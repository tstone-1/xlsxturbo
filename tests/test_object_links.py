"""The links of images and textboxes, as the drawing's relationships store them."""

from __future__ import annotations

import base64
import io
import re
import zipfile
from typing import Any

import pandas as pd
import pytest
import xlsxturbo

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg=="
)


def _links(option: str, urls: list[str]) -> list[str]:
    """The target of each object's link, in the order of ``urls``."""
    entry: dict[str, Any] = {"text": "t"} if option == "textboxes" else {"data": PNG}
    objects = {f"D{1 + 10 * i}": {**entry, "url": url} for i, url in enumerate(urls)}
    out = io.BytesIO()
    options: dict[str, Any] = {option: objects}
    xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), out, **options)
    with zipfile.ZipFile(out) as package:
        rels = package.read("xl/drawings/_rels/drawing1.xml.rels").decode()
        drawing = package.read("xl/drawings/drawing1.xml").decode()
    targets = dict(re.findall(r'Id="(\w+)"[^>]*?/hyperlink" Target="([^"]*)"', rels))
    return [targets[used] for used in re.findall(r'<a:hlinkClick[^>]*r:id="(\w+)"', drawing)]


@pytest.mark.parametrize("option", ["images", "textboxes"])
def test_each_object_keeps_the_place_in_the_page(option: str) -> None:
    """Up to rust_xlsxwriter 0.107.0 a textbox lost it, and images of one page shared the first."""
    urls = ["https://example.com/a#top", "https://example.com/a#end", "https://example.com/a", "internal:Sheet1!A2"]
    assert _links(option, urls) == [*urls[:3], "#Sheet1!A2"]


@pytest.mark.parametrize("option", ["images", "textboxes"])
def test_a_relative_path_keeps_the_place_in_the_workbook(option: str) -> None:
    """Up to rust_xlsxwriter 0.107.0 the place was lost (#262)."""
    assert _links(option, ["file:///other.xlsx#Sheet1!A3"]) == ["other.xlsx#Sheet1!A3"]


@pytest.mark.parametrize("option", ["images", "textboxes"])
@pytest.mark.parametrize("path", ["file:///C:/a dir/other.xlsx", "file:///C:\\data\\other.xlsx"])
def test_an_absolute_path_keeps_the_place_in_the_workbook(option: str, path: str) -> None:
    """Excel looks for a file named ``other.xlsx%23Sheet1!A3`` when the ``#`` is escaped."""
    with_place, without = _links(option, [f"{path}#Sheet1!A3", path])
    assert with_place == path.replace(" ", "%20") + "#Sheet1!A3"
    assert without == path.replace(" ", "%20")


@pytest.mark.parametrize("option", ["images", "textboxes"])
@pytest.mark.parametrize("path", ["file:///other.xlsx", "file:///C:/data/other.xlsx"])
@pytest.mark.parametrize("sheet", ["My Sheet", "A#B", "50% off", "A%20B", "It''s", "Zo\u00eb"])
def test_the_place_is_stored_as_it_is_written(option: str, path: str, sheet: str) -> None:
    """Excel opens the first sheet when a space in the sheet name is stored as ``%20`` (#262)."""
    stored = path if ":/" in path.removeprefix("file:///") else path.removeprefix("file:///")
    assert _links(option, [f"{path}#'{sheet}'!C7"]) == [f"{stored}#'{sheet}'!C7"]


@pytest.mark.parametrize("option", ["images", "textboxes"])
def test_four_slashes_make_a_posix_path_absolute(option: str) -> None:
    """With three, ``Users/me/other.xlsx`` is a path relative to the workbook."""
    urls = ["file:////Users/me/other.xlsx#Sheet1!A3", "file:///Users/me/other.xlsx#Sheet1!A3"]
    assert _links(option, urls) == ["/Users/me/other.xlsx#Sheet1!A3", "Users/me/other.xlsx#Sheet1!A3"]


@pytest.mark.parametrize("option", ["images", "textboxes"])
def test_the_same_link_is_stored_once(option: str) -> None:
    """Two objects with one link share its relationship."""
    assert _links(option, ["https://example.com/a#top"] * 2) == ["https://example.com/a#top"] * 2


@pytest.mark.parametrize("prefix", ["", "file:///C:/data/"])
def test_hash_in_workbook_name_is_escaped_once(prefix: str) -> None:
    """The encoded hash belongs to the filename, the literal hash to the place."""
    target = prefix + "a%23b.xlsx"
    url = (prefix or "file:///") + "a%23b.xlsx#Second!C7"
    out = io.BytesIO()
    xlsxturbo.df_to_xlsx(
        pd.DataFrame({"a": [1]}),
        out,
        hyperlinks=[("A2", url, "go")],
        images={"D3": {"data": PNG, "url": url}},
    )
    with zipfile.ZipFile(out) as package:
        cells = package.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
        sheet = package.read("xl/worksheets/sheet1.xml").decode()
        images = package.read("xl/drawings/_rels/drawing1.xml.rels").decode()
    assert f'Target="{target}"' in cells
    assert 'location="Second!C7"' in sheet
    assert f'Target="{target}#Second!C7"' in images
