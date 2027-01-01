# Backlog

Planned work that is not scheduled for a release yet. `ROADMAP.md` is the user-facing list of
feature gaps and milestones; this file holds the follow-ups behind them. The upstream issue
numbers refer to jmcnamara/rust_xlsxwriter, and the full account of each is in
`dev-docs/upstream-rust-xlsxwriter.md`.

## With rust_xlsxwriter 0.110.0

- [ ] Accept literal `_xHHHH_` in `alt_text`, `alt_text_title` and `total_label` of
  `table_options` (#266). Remove the `holds_excel_escape` check from `table_text()` and correct
  its comment, turn the two refusal cases in `tests/test_table_options.py` into tests that read
  the escaped XML back, add one for `total_label`, and update `docs/tables.md`. Repeat the Excel
  check on files written by `df_to_xlsx`. Keep refusing `total_label` together with
  `total_function`: the crate now drops the formula without an error.

## Features not exposed yet

- [ ] Not possible today: workbook structure protection (the crate writes no
  `<workbookProtection>`).

## Decisions for 2.0, since they narrow released behaviour

- [ ] Decide whether to set `quote_prefix=True` by default for strings starting with
  `=`. Excel can turn them into formulas on F2 + Enter. The 1.x default stays unchanged.
- [ ] Dates from 1900-01-01 to 1900-02-28 are written as text, while Excel stores them as
  serials 1-59 (`tests/excel_native/dates_1900.xlsx`). Writing serials would show them as
  dates but with Excel's wrong weekdays and differences across 1900-02-29. Changing it
  changes 1.x output, so it is a 2.0 question, if at all.
- [ ] Image `scale_width` / `scale_height` and the pixel offsets and sizes of images, textboxes
  and charts have no upper bound in keys that 1.14.2 already had. A huge scale is very slow and
  an object can be anchored past the last column. The new keys are capped at
  `MAX_OBJECT_PIXELS`.
- [ ] Image and textbox `alt_text` over 255 UTF-16 units is left out with a `RuntimeWarning`.
  Comments, charts and tables refuse it; do the same here.
- [ ] `FrameOverlapError` still has `FileError` as a parent for compatibility.
