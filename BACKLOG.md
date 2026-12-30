# Backlog

Planned work that is not scheduled for a release yet. `ROADMAP.md` is the user-facing list of
feature gaps and milestones; this file holds the follow-ups behind them. The upstream issue
numbers refer to jmcnamara/rust_xlsxwriter, and the full account of each is in
`dev-docs/upstream-rust-xlsxwriter.md`.

## When rust_xlsxwriter 0.108.0 is released

- [ ] Take it and remove the workarounds for #249, #250, #251 and #254, and the number check
  (#253, #260). Done on the branch `rust-xlsxwriter-0.108`, which pins the crate to 8aab3c8 since
  2026-12-30: rebase it, replace the pin with the release, run `cargo update`, regenerate
  `THIRD-PARTY-LICENSES.md` and run every gate and the Excel checks again. Keep
  `src/apply/filters.rs`: #259 is closed, and the crate documents list filters on dates and
  formatted numbers, and error values, as differences from Excel that stay.
  Measured in `dev-docs/upstream-rust-xlsxwriter.md`, "The check of #249-#254" and its
  subsections, the last one "Object links at 8aab3c8".
- [ ] File upstream: a link to a workbook with a `#` in its name cannot be written, because `%23` is
  stored as `%2523` (`Url::is_escaped` does not list it). Measured at 8aab3c8 in "Object links at
  8aab3c8". Low priority: a rare file name.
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
