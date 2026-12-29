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

- [ ] Take it and remove the workarounds for #249, #250, #251 and #254, and the number check for
  cells (#253). Done on the branch `rust-xlsxwriter-0.108`, which pins the crate to a
  commit: rebase it, replace the pin with the release, run `cargo update`, regenerate
  `THIRD-PARTY-LICENSES.md` and run every gate and the Excel checks again. Keep `src/apply/filters.rs` and the number check for charts, margins and font sizes.
  Measured in `dev-docs/upstream-rust-xlsxwriter.md`, "The check of #249-#254".
  Take the default column widths of 88, 128 and 136 px as well: the change to `src/look.rs` is
  in its subsection "Later commits", and it narrows the limit named in `docs/formatting.md`.
  The branch is on 4c7656e since 2026-12-29 and stores a text such as `007` as a formula result
  (#256). Read "Typed results, object links and rich text names" there before the release.
- [ ] Filed upstream as [#262](https://github.com/jmcnamara/rust_xlsxwriter/issues/262): a link from an image or a textbox to a place in another workbook. With an
  absolute path the `#` is stored as `%23` and Excel reads `other.xlsx#Sheet1!A3` as the file
  name; with a relative path the place is lost. In 1.20.0 a textbox link still points at the file,
  unless an image on the sheet has the same link, so 0.108.0 as it stands on 4c7656e makes that
  case worse. If it is not fixed by then, refuse such a link or leave out the place.
- [ ] When [#260](https://github.com/jmcnamara/rust_xlsxwriter/issues/260) is fixed, remove `reject_long_number` for charts and margins, and measure
  font sizes separately. [#259](https://github.com/jmcnamara/rust_xlsxwriter/issues/259) will be fixed only in part: the
  maintainer calls his filter a simulation and advises own row filtering beyond it (2026-12-28), so
  `src/apply/filters.rs` stays.
- [ ] File upstream, measured with 0.107.0 and untouched on `main` since: the font of a trendline
  label that shows R-squared alone, the total row that ignores the default font, and the first
  rich text run that loses a font equal to `Format::default()`.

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
