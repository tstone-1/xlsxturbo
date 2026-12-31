# Backlog

Planned work that is not scheduled for a release yet. `ROADMAP.md` is the user-facing list of
feature gaps and milestones; this file holds the follow-ups behind them. The upstream issue
numbers refer to jmcnamara/rust_xlsxwriter, and the full account of each is in
`dev-docs/upstream-rust-xlsxwriter.md`.

## Streaming for CSV

- [ ] `streaming=True` for `csv_to_xlsx` and both command lines. Left out when the option came to
  the DataFrame exports (2026-12-29), because `csv_to_xlsx` has no `constant_memory` to compare
  with and shares none of that code. It would gain the most memory: the conversion keeps every
  cell until the save, 261 MB for 200,000 rows x 8 columns and a 10 MB workbook, where the
  DataFrame modes that keep no rows need 40 MB. To settle first: the used range is not known
  before the last row, so `<dimension>` is missing or needs a counting pass; text moves from the
  shared table into the cells; `parallel=True` reads the whole file anyway and would have to be
  refused; and a malformed line in the middle of the file breaks off a file-like target.

## When rust_xlsxwriter 0.108.0 is released

- [ ] Rebase `rust-xlsxwriter-0.108`, replace the pin to cc505e5 with the release, run
  `cargo update`, regenerate `THIRD-PARTY-LICENSES.md` and repeat all gates and Excel checks.
  Keep `src/apply/filters.rs` for the remaining differences from Excel (#259). Check the wider
  default columns, typed formula results (#256), relative and absolute cell and image links
  to `a%23b.xlsx#Second!C7` (#262), and the three font cases (#263-#265). See
  `dev-docs/upstream-rust-xlsxwriter.md`, "The check of #249-#254" and "Font fixes at cc505e5".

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

## Housekeeping

- [ ] File the upstream findings that have no visible fault yet, once one is shown: the two
  silent sheet-state fixes, the unescaped alt texts of a table, a total label written beside a
  total function.
