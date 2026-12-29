# Constant memory and streaming

Two options write each row once and do not keep it, which bounds memory use for very large
exports. Set one of them; both together raise `ConfigurationError`.

| | `constant_memory=True` | `streaming=True` |
|---|---|---|
| Rows go to | A temporary file, then into the workbook | Straight into the workbook |
| Peak memory | Low | The same |
| Temporary disk space | The uncompressed rows, often several times the size of the workbook | None |
| A file-like target gets its first bytes | After the last row | With the first rows |
| A failed export to a path | Keeps the old file | Keeps the old file |
| A failed export to a file-like target | Writes nothing | **Leaves the part already sent** |
| Options that need a second pass over the rows | Skipped with a `RuntimeWarning` | Refused with a `ConfigurationError` |

The options that need a second pass are the same for both. They are listed below, and the
[capability matrix](capability-matrix.md) shows every option. The workbooks are the same too,
except that `streaming` counts blank cells at the edge of the data as part of the used range.

## Constant Memory Mode (Large Files)

For very large files (millions of rows), use `constant_memory=True` to minimize RAM usage:

```python
import xlsxturbo
import polars as pl

# Generate a large DataFrame
large_df = pl.DataFrame({
    'id': range(1_000_000),
    'value': [i * 1.5 for i in range(1_000_000)]
})

# Use constant_memory mode for large files
xlsxturbo.df_to_xlsx(large_df, "big_file.xlsx", constant_memory=True)

# Also works with dfs_to_xlsx
xlsxturbo.dfs_to_xlsx([
    (large_df, "Data")
], "multi_sheet.xlsx", constant_memory=True)
```

**Note:** Constant memory mode emits a `RuntimeWarning` and disables some features that require random access:
- `table_style` (Excel tables), and `table_options` with them
- `row_heights`
- `autofit`
- `conditional_formats`
- `formula_columns`
- `array_formulas`
- `merged_ranges`
- `hyperlinks`
- `comments`
- `validations`
- `rich_text`
- `images`
- `checkboxes`
- `textboxes`
- `charts`
- `sparklines`
- `cells`

Plain `column_widths`, `header_format`, `header_formats`, `column_formats` and `pivot_tables` remain supported. So do
`freeze_panes`, `autofilter`, `filters`, `tab_color`, `page_setup`, `sheet_view`, `protection`, `row_groups`, `column_groups`, `ignore_errors` and `startrow`, which are properties of the sheet
and need no second pass over the rows. `compression_level`, `properties`, `read_only_recommended`,
`calculation_mode`, `tab_ratio` and [`chartsheets`](charts-and-media.md#chartsheets) apply too:
they are set when the file is saved. So do
[`theme` and `default_font`](formatting.md#theme-and-default-font), which are set before the first row.

[Several frames on one sheet](multi-sheet-workbooks.md#several-frames-on-one-sheet) work as
well, when they are listed from top to bottom.

## Streaming

`streaming=True` compresses the rows into the workbook while the frame is read. Use it when the
disk is small or slow, when a file-like target should get data early, or when several threads
export at the same time. It is a little faster too: a polars frame of 200,000 rows and 8 columns
went to a file-like target in 0.71 s instead of 0.84 s, with the first bytes after 0.02 s and
without 71 MB of temporary files. (xlsxturbo 1.20.0 plus this option, AMD Ryzen 9, Windows 11,
Python 3.14.10, median of 5 runs.)

```python
import xlsxturbo
import polars as pl

large_df = pl.DataFrame({"id": range(100_000), "value": [i * 1.5 for i in range(100_000)]})

# To a path: no temporary file besides the workbook itself.
xlsxturbo.df_to_xlsx(large_df, "big_file.xlsx", streaming=True)

# To anything with a write() method: it is called with blocks of about 256 KB.
with open("copy.xlsx", "wb") as target:
    xlsxturbo.dfs_to_xlsx([(large_df, "Data")], target, streaming=True)
```

An option that needs a second pass over the rows is an error, not a warning:

```python
xlsxturbo.df_to_xlsx(large_df, "big_file.xlsx", streaming=True, autofit=True)
# ConfigurationError: streaming=True cannot apply these options: autofit. ...
```

`column_widths` sets the widths instead.

### When a streamed export fails

A path is safe: the workbook is written beside the target and renamed when it is complete, so an
old file stays as it was.

A file-like target is not. What it has received cannot be taken back, and it is **not a readable
workbook**. Catch the exception and discard the target: delete the object, abort the upload, or
close the connection without ending the response normally. A `with` block that completes an
upload when it is left would publish the broken file.

All options are checked before the first byte is sent, so a wrong option leaves the target empty.
What can still fail later:

- a value in the data, such as [a number Excel cannot open](dataframe-export.md#numbers-excel-cannot-open);
- the target. An exception raised by its `write()` reaches you unchanged and is not wrapped in
  `FileError`, and `write()` is not called again.

### Threads

The rows are compressed without holding Python's global interpreter lock (GIL), so exports in
several threads run side by side, better than in the other modes. The opposite case costs time:
a thread that computes in Python all the time makes a streamed export wait for the lock at every
block of rows and every `write()`. In a test that doubled the time of one export. Prefer
`constant_memory` there.

A web framework that asks for the next piece of a response, such as a generator, needs a thread
and a queue between itself and the export, because the export calls `write()` and does not wait
to be asked.

`csv_to_xlsx` has neither option.
