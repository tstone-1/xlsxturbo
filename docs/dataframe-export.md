# DataFrame export

`df_to_xlsx` writes a single pandas or polars DataFrame to one worksheet. It is the
main entry point, and every formatting, table, chart, and validation option in the rest
of these pages is a keyword argument to it.

## DataFrame Export (pandas/polars)

```python
import xlsxturbo
import pandas as pd

# Create a DataFrame
df = pd.DataFrame({
    'name': ['Alice', 'Bob'],
    'age': [30, 25],
    'salary': [50000.50, 60000.75],
    'active': [True, False]
})

# Export to XLSX (preserves types: int, float, bool, date, datetime)
rows, cols = xlsxturbo.df_to_xlsx(df, "output.xlsx")
print(f"Wrote {rows} rows and {cols} columns")

# Works with polars too!
import polars as pl
df_polars = pl.DataFrame({'x': [1, 2, 3], 'y': [4.0, 5.0, 6.0]})
xlsxturbo.df_to_xlsx(df_polars, "polars_output.xlsx", sheet_name="Data")
```

## Leaving rows above the data

`startrow` is the zero-based row of the header, as in pandas' `to_excel`; the data starts
on the row below it. The rows above are free for a title or notes:

```python
xlsxturbo.df_to_xlsx(
    df,
    "report.xlsx",
    startrow=2,
    table_style="Medium2",
    merged_ranges=[("A1:D1", "Q3 report", {"bold": True, "font_size": 14})],
    cells={"A2": "Revenue by region, in EUR"},
)
```

- **Moves with the frame:** the header, the data, the Excel table, `freeze_panes` (the
  rows above freeze too), `formula_columns` (their `{row}` is the real sheet row),
  `conditional_formats` and `validations`.
- **Stays where you put it:** every cell reference, in `cells`, `merged_ranges`,
  `rich_text`, `hyperlinks`, `comments`, `images`, `charts` and `sparklines`, and the
  row indexes in `row_heights`. A chart over the data therefore names the moved rows,
  e.g. `Sheet1!$B$4:$B$10` for `startrow=2`.
- **The returned row count** is the rows written, header included, without the offset.
- A frame that does not fit below the offset (Excel has 1,048,576 rows) is refused
  before anything is written. With `header=False` the first data row is `startrow`.

In `dfs_to_xlsx`, `startrow` is a workbook default that each sheet can override in its
options dict. It also works with `constant_memory=True`.

## Freezing rows and columns

`freeze_panes=True` freezes the header row. To keep a key column in view as well, or to
freeze at another row, pass `(row, col)`: the zero-based cell that becomes the top-left
corner of the scrolling area, as in XlsxWriter's `freeze_panes(row, col)`.

```python
# The header row and the first column stay in view
xlsxturbo.df_to_xlsx(df, "wide.xlsx", freeze_panes=(1, 1))

# Three title rows, the header below them, and the first column
xlsxturbo.df_to_xlsx(df, "matrix.xlsx", startrow=3, freeze_panes=(4, 1))
```

`True` follows `startrow` and does nothing with `header=False`. A tuple is taken as
given, so it does not move with `startrow`. `(0, 0)` freezes nothing.

## Filter buttons without a table

`autofilter=True` puts filter buttons on the header row and leaves the range a plain
range. Use it when the sheet must not contain an Excel table: a title in merged cells
above the header, a reader that does not accept tables, or a table name that is already
taken.

```python
xlsxturbo.df_to_xlsx(df, "list.xlsx", autofilter=True)
```

- The filter covers the header row and the data rows, `formula_columns` included, and it
  follows `startrow`. A frame without rows gets the buttons on the header row alone.
- Only the buttons are added. To set conditions as well, use [`filters`](#filter-conditions).
- `autofilter=True` with a `table_style` raises `ConfigurationError`, because a table
  has its own filter. So does `autofilter=True` with `header=False`: the first data row
  would carry the buttons and drop out of the filter.

For filter buttons with banded rows and a named range, use an [Excel table](tables.md).

## Filter conditions

`filters` sets conditions on the filter buttons, and the rows they exclude are hidden when
the file opens. It needs `autofilter=True`. The keys are exact column names:

```python
import pandas as pd
import xlsxturbo

orders = pd.DataFrame({
    "Region": ["East", "West", None, "East"],
    "Item": ["Desk", "Lamp", "Desk pad", "Chair"],
    "Sales": [1200, 3000, 50, 10],
})

xlsxturbo.df_to_xlsx(
    orders,
    "orders.xlsx",
    autofilter=True,
    filters={
        "Region": ["East", None],                         # one of these values; None: blanks
        "Item": {"criteria": "begins_with", "value": "desk"},
        "Sales": {"and": [
            {"criteria": ">=", "value": 50},
            {"criteria": "<", "value": 2000},
        ]},
    },
)
```

A row has to pass the condition of every column named. A column takes one of these:

- a list of values to show, as ticked in Excel's filter menu. `None` and `NaN` stand for
  blanks;
- one condition, `{"criteria": ..., "value": ...}`;
- two conditions under `"and"` or `"or"`. Excel joins no more than two.

| `criteria` | Compares |
|---|---|
| `equal_to` or `==` | The text the cell shows, as a list does |
| `not_equal_to` or `!=` | The value. Cells of another kind and blanks are shown |
| `greater_than`, `less_than`, `greater_than_or_equal_to`, `less_than_or_equal_to`, or `>`, `<`, `>=`, `<=` | Numbers and dates. Text never matches, not even `"5"` |
| `containing`, `begins_with`, `ends_with`, and each with `not_` in front | Text. A number contains nothing, so the `not_` forms show it |
| `blanks`, `no_blanks` | Without a `value`. A text of spaces counts as blank |

Upper and lower case are the same, and spaces around the text of a cell do not count. `*`, `?`
and `~` in a value stand for themselves.

- A list and `==` go by the text a cell shows, so `5` also finds the text `"5"`. In a column
  with a `num_format` that text is not known here, and a number or date there raises
  `ConfigurationError`. Compare with `>=` and `<=` under `"and"` instead.
- Do the same for a number with decimals if the file goes to readers whose Excel shows a
  decimal comma. The file opens correctly for them, but a list with `7.5` finds no `7,5` when
  they apply the filter again.
- The filter is decided from the frame. A column from `formula_columns` cannot be filtered,
  and an option that writes into a filtered cell, such as `cells`, raises
  `ConfigurationError`.
- A row you hide in another way, such as a collapsed row group, is shown again when Excel
  applies the filter and the row passes.
- An Excel chart leaves out hidden rows. Set `show_hidden_data` on the chart to keep them.
- `filters` also works with `constant_memory=True`. In `dfs_to_xlsx` it belongs to the frame,
  and `{}` switches a workbook-wide one off for one sheet.

## Sheet tab colour

`tab_color` colours the sheet tab. It takes `'#RRGGBB'` or one of the colour names the
format options take, such as `'red'`.

```python
xlsxturbo.df_to_xlsx(df, "out.xlsx", tab_color="#4472C4")
```

To colour tabs by group, set it per sheet: see
[Multi-sheet workbooks](multi-sheet-workbooks.md#sheet-tab-colours).

`freeze_panes`, `autofilter` and `tab_color` are properties of the sheet and not cell
writes, so these three also work with `constant_memory=True`.

## Writing to memory instead of a file

`output_path` also accepts a binary file-like object: `io.BytesIO`, a file opened with
`"wb"`, or anything else with a `write(bytes)` method. This is the shape for a web
download or an object-storage upload, where a temporary file is only plumbing.
`dfs_to_xlsx` and `csv_to_xlsx` accept the same targets.

```python
import io

buffer = io.BytesIO()
xlsxturbo.df_to_xlsx(df, buffer, autofit=True)
data = buffer.getvalue()  # the complete .xlsx file
```

In a FastAPI endpoint:

```python
from fastapi import Response

@app.get("/report.xlsx")
def report() -> Response:
    buffer = io.BytesIO()
    xlsxturbo.df_to_xlsx(load_report(), buffer, table_style="Medium9")
    return Response(
        content=buffer.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="report.xlsx"'},
    )
```

What to expect:

- **The whole file is held in memory** before it is written, compressed. With
  `constant_memory=True` the worksheet data is still staged on disk while rows are
  written, but the finished archive is not. With
  [`streaming=True`](constant-memory.md#streaming) neither is: the object gets the archive in
  blocks while the rows are read.
- **Conversion and workbook-save failures write nothing** into the object, except with
  `streaming=True`, where they leave the part already sent.
  A failure while delivering the finished archive can leave partial bytes in the
  object; unlike a path export, an arbitrary writer cannot be rolled back.
- **The object stays open, at its new position.** Call `buffer.getvalue()`, or
  `buffer.seek(0)` before handing it to something that reads it.
- **A text stream is refused** with a `ConfigurationTypeError`. An `.xlsx` file is
  binary, so open files with `"wb"`, not `"w"`.
- A `write()` that returns fewer bytes than it was given is called again with the rest;
  one that returns `None` (Django's `HttpResponse`, for example) is taken to have
  accepted everything, except for `io.RawIOBase` streams. Their `None` means the
  stream would block, and raises `FileError` with `errno.EAGAIN`.

## Type Detection Examples

| CSV Value | Excel Type | Notes |
|-----------|------------|-------|
| `123` | Number | Integer |
| `3.14159` | Number | Float |
| `true` / `FALSE` | Boolean | Case insensitive |
| `2024-01-15` | Date | Formatted as date |
| `2024-01-15T10:30:00` | DateTime | ISO 8601 format |
| `NaN` / `inf` / `Infinity` | Empty | Any spelling of a non-finite number — see below |
| `1899-12-30` … `1900-02-28` | Text | Excel numbers these a day out — see below |
| `hello world` | Text | Default |

Supported date formats: `YYYY-MM-DD`, `YYYY/MM/DD`, `DD-MM-YYYY`, `DD/MM/YYYY`, `MM-DD-YYYY`, `MM/DD/YYYY`

### Non-finite numbers, and a trap in text columns

Excel has no NaN or infinity, so a CSV field holding one becomes an empty cell. That covers
**every spelling the number parser accepts**, in any case and with an optional sign: `nan`,
`NaN`, `+nan`, `inf`, `-Inf`, `infinity`, `INFINITY`.

The trap is that some of those are also ordinary words. A text column whose values include
`NAN`, `Inf` or `Infinity` loses them to empty cells, because nothing distinguishes the word
from the number at that point. A spelling the parser does not accept, such as `Inf.`, stays
text. `csv_to_xlsx` takes no `column_formats`, so if a column is meant to be text, read the
CSV into a DataFrame with that column as strings (for pandas, `dtype=str,
keep_default_na=False`) and export it with `df_to_xlsx`, or check for the spellings above
before exporting.

### Dates before 1900-03-01

Excel's serial numbering assumes a 1900-02-29 that never existed, so every date before
1900-03-01 is numbered one day later than the real calendar. Rather than write a date that
renders on the wrong day, xlsxturbo writes those as text, exactly as they appeared in the
input. The last day Excel can display is 9999-12-31. A date past that day, or a time
that rounds into the year 10000 (including Python's `datetime.max`), is also written
as text.

### Very large integers

An integer whose magnitude exceeds 2^53 (9,007,199,254,740,992) cannot be stored as an Excel
number without changing value, because Excel stores every number as a double. Those are
written as text so no digits are lost. Anything at or below that magnitude is a normal
number.

### Numbers Excel cannot open

xlsxturbo writes every digit of a number, `1e300` as a 1 with 300 zeros. Excel does not open a
file with a number of more than 254 characters, so such a number raises `ConfigurationError` and
no file is written. The limit lies near `1e253` and `1e-252`, and near `1e-236` for a number with
17 digits. Very small p-values are the usual case:

```python
import pandas as pd
import xlsxturbo

df = pd.DataFrame({"gene": ["A", "B"], "p": [0.03, 1e-300]})
xlsxturbo.df_to_xlsx(df, "out.xlsx")
# ConfigurationError: cell B3: the number 1e-300 takes 302 characters written out, ...
```

Round the column to 0 for such values (`df["p"].round(200)`) or write it as text
(`df["p"].astype(str)`).

### Complex numbers

A complex value in a pandas DataFrame is written as text, such as `(1+2j)`.
Adjacent columns of real numbers retain their numeric values.

### Durations

DataFrame columns follow the same mapping, with one addition worth knowing: **durations
are not written as Excel durations**, and what is written depends on how the column
reaches the writer. For a duration of one day:

| Column | Written |
|--------|---------|
| pandas, every column of the frame a timedelta, unit seconds to microseconds | Text in the column's unit: `86400 seconds`, `86400000 milliseconds`, `86400000000 microseconds` |
| pandas, every column of the frame a timedelta, unit nanoseconds (the pandas 2 default) | The number of nanoseconds, `86400000000000` |
| pandas timedelta column in a frame with any other column type | Text, `1 days 00:00:00` |
| polars `Duration`, or `datetime.timedelta` objects | Text, `1 day, 0:00:00` |

A missing duration (`NaT`, `None`, a polars null) is an empty cell in every case. Excel
has no duration type: it shows a number of days as a duration. So convert first, with
`df["elapsed"] / pd.Timedelta(days=1)` (pandas) or
`pl.col("elapsed").dt.total_microseconds() / 86_400_000_000` (polars), and apply a
`num_format` such as `[h]:mm:ss`. For a plain number in another unit,
`df["elapsed"].dt.total_seconds()` gives seconds.
