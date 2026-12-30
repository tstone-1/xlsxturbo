//! Core conversion functions for CSV and DataFrame to XLSX

use crate::apply::{
    add_chartsheets, apply_array_formulas, apply_autofit, apply_cells, apply_charts,
    apply_checkboxes, apply_column_groups, apply_column_total, apply_column_widths,
    apply_column_widths_with_autofit_cap, apply_comments, apply_conditional_formats,
    apply_formula_columns, apply_hyperlinks, apply_ignore_errors, apply_images,
    apply_merged_ranges, apply_page_setup, apply_protection, apply_rich_text, apply_row_groups,
    apply_sheet_view, apply_sparklines, apply_table_options, apply_textboxes, apply_validations,
    cell_writes, format_only_cells, plan_pivot_tables, reject_total_row_writes, row_formula,
    table_headers, CellWriteSpan, FormatBases, FrameArea, FrameFilters, InCellImages, PivotRequest,
};
use crate::errors::FileFailure;
use crate::extract::same_row_columns;
use crate::look::WorkbookLook;
use crate::parse::{
    build_column_formats, build_header_formats, first_matching_format, matches_pattern,
    merge_format_dicts, parse_table_style, parse_value, sanitize_table_name, MAX_COLUMN_1BASED,
    MAX_ROW_1BASED,
};
use crate::types::{
    extract_columns, is_polars_dataframe, CellValue, ChartsheetConfig, ComplexOptionValue,
    DateOrder, DocumentProperties, EffectiveOpts, ExtractedOptions, FormulaColumn,
    PivotTableConfig, TableColumnTotal, TableOptions, TotalFunction, WriteConfig,
};
use crate::workbook::{apply_defined_names, apply_properties, save_to, Destination};
use crate::write::{
    read_cell_value, write_cell, write_content, write_error, write_py_value_with_format,
    CellContent, CellFormat, WrittenAs, DATETIME_NUM_FORMAT, DATE_NUM_FORMAT,
};
use csv::ReaderBuilder;
use indexmap::IndexMap;
use pyo3::prelude::*;
use rayon::prelude::*;
use rust_xlsxwriter::{CalculationMode, Color, Format, Table, TableColumn, Workbook, Worksheet};
use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap};
use std::fs::File;

/// A conversion failure, tagged with whether it came from the filesystem.
///
/// Two variants rather than one per failure mode, and that is the whole design. The
/// public exception hierarchy needs exactly one distinction that classifying by call
/// site cannot make: `save_workbook` is called from *inside* this pipeline, so a
/// permissions failure otherwise arrives at the same boundary `map_err` in `lib.rs` as a
/// misspelled option, and `FileError` would be unraisable. Everything else the hierarchy
/// distinguishes is already visible at the boundary.
///
/// Every construction site names its variant. There is no `From<String>`, so a failure
/// site added later does not compile until it chooses one, rather than defaulting to
/// [`ConvertError::Config`] and blaming the caller's options for a filesystem problem.
/// The comment below the `Error` impl records why that default was removed; see
/// `docs/roadmap-1.0.md` decision D6.
#[derive(Debug)]
pub enum ConvertError {
    /// Traceable to an option, a value, or the data. Becomes `ConfigurationError`.
    Config(String),
    /// A filesystem read or write failed. Becomes `FileError`.
    File(crate::errors::FileFailure),
}

impl std::fmt::Display for ConvertError {
    /// Writes the message alone; the variant is routing information, not user-facing.
    ///
    /// This is the only way to read the message out of a `ConvertError`, on purpose:
    /// `ConvertError` has to be `pub` because it appears in `convert_csv_to_xlsx`'s
    /// signature, and a `pub fn message()` alongside it would have been public API with
    /// no caller outside this impl.
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Config(message) => f.write_str(message),
            Self::File(failure) => f.write_str(&failure.message),
        }
    }
}

impl std::error::Error for ConvertError {}

// There is deliberately no `From<String>` for `ConvertError`.
//
// It used to exist, mapping every untagged failure to `Config`, and it made `?`
// on a `Result<_, String>` compile everywhere. The cost was invisible and
// one-directional: a filesystem call added later defaulted to `Config`, so the
// library blamed the caller's options for something that was not their doing,
// and nothing failed. Two such misclassifications were found and written down
// before the conversion was removed.
//
// Without it, a new failure site does not compile until it says which kind of
// failure it is. That is the strongest form of the fix -- an omission is a build
// error rather than a wrong exception in production -- and it is why this is not
// the `Internal` fallback variant the review proposed: a fallback that still
// exists is still a default, and a default is what caused this.

/// Open a CSV file with the reader settings both conversion paths depend on.
///
/// `has_headers(false)` makes the first line data like any other (the header
/// row is written to the sheet, not consumed) and `flexible(true)` accepts
/// ragged rows, since a worksheet has no fixed width to violate. Buffering is
/// `csv::ReaderBuilder`'s own.
fn open_csv_reader(input_path: &str) -> Result<csv::Reader<File>, ConvertError> {
    // The path goes in the message for the same reason `save_workbook` puts it
    // in every one of its own: a bare "No such file or directory" leaves a
    // caller who built the path from several parts with nothing to compare
    // against what they meant.
    let file = File::open(input_path).map_err(|e| {
        ConvertError::File(FileFailure::from_io(
            format!("Failed to open input file '{}'", input_path),
            &e,
        ))
    })?;
    Ok(ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .buffer_capacity(1024 * 1024)
        .from_reader(file))
}

fn convert_csv(
    input_path: &str,
    output: Destination<'_>,
    sheet_name: &str,
    date_order: DateOrder,
    compression_level: Option<u8>,
    parallel: bool,
) -> Result<(u32, u16), ConvertError> {
    let mut reader = open_csv_reader(input_path)?;
    let mut workbook = Workbook::new();
    set_compression_level(&mut workbook, compression_level);
    let worksheet = workbook.add_worksheet();
    worksheet
        .set_name(sheet_name)
        .map_err(|e| ConvertError::Config(format!("Failed to set sheet name: {}", e)))?;
    let counts = write_csv_rows(worksheet, &mut reader, input_path, date_order, parallel)?;
    save_to(&mut workbook, output).map_err(ConvertError::File)?;
    Ok(counts)
}

/// Both workbook modes use the same type detection, row limits and chunk size.
fn write_csv_rows(
    worksheet: &mut Worksheet,
    csv_reader: &mut csv::Reader<File>,
    input_path: &str,
    date_order: DateOrder,
    parallel: bool,
) -> Result<(u32, u16), ConvertError> {
    let date_format = &Format::new().set_num_format(DATE_NUM_FORMAT);
    let datetime_format = &Format::new().set_num_format(DATETIME_NUM_FORMAT);
    let mut row_count: u32 = 0;
    let mut col_count: u16 = 0;
    let mut chunk = Vec::new();
    for (index, result) in csv_reader.records().enumerate() {
        let (record, num_cols) = checked_csv_record(result, index + 1, input_path)?;
        col_count = col_count.max(num_cols);
        if parallel {
            chunk.push(record.iter().map(str::to_owned).collect());
            if chunk.len() == PARALLEL_CHUNK_ROWS {
                flush_parallel_chunk(
                    worksheet,
                    &mut chunk,
                    &mut row_count,
                    date_order,
                    date_format,
                    datetime_format,
                )?;
            }
        } else {
            for (col, value) in record.iter().enumerate() {
                write_cell(
                    worksheet,
                    row_count,
                    col as u16,
                    parse_value(value, date_order),
                    date_format,
                    datetime_format,
                )?;
            }
            // checked_csv_record bounds both dimensions before the casts and increment.
            row_count += 1;
        }
    }
    if !chunk.is_empty() {
        flush_parallel_chunk(
            worksheet,
            &mut chunk,
            &mut row_count,
            date_order,
            date_format,
            datetime_format,
        )?;
    }
    Ok((row_count, col_count))
}

/// Write a CSV to a staged path without retaining the worksheet in memory.
/// Keep the standalone command independent of the Python output adapter.
pub fn stream_csv_to_path(
    input_path: &str,
    output_path: &str,
    sheet_name: &str,
    date_order: DateOrder,
    compression_level: Option<u8>,
    parallel: bool,
) -> Result<(u32, u16), ConvertError> {
    use crate::workbook::{save_context, save_failure, StagedFile};
    let staged = StagedFile::beside(output_path).map_err(ConvertError::File)?;
    let context = save_context(output_path);
    let mut workbook = Workbook::new();
    set_compression_level(&mut workbook, compression_level);
    workbook
        .save_to_writer_start(staged.second_handle().map_err(ConvertError::File)?)
        .map_err(|e| ConvertError::File(save_failure(&context, &e)))?;
    let counts = stream_csv_rows(&mut workbook, input_path, sheet_name, date_order, parallel)?;
    workbook
        .save_to_writer_finish()
        .map_err(|e| ConvertError::File(save_failure(&context, &e)))?;
    drop(workbook);
    staged.persist().map_err(ConvertError::File)?;
    Ok(counts)
}

/// The sheet header precedes its rows. Count parsed records (including quoted
/// newlines and ragged rows) on the same handle before sending any cells.
pub(crate) fn stream_csv_rows(
    workbook: &mut Workbook,
    input_path: &str,
    sheet_name: &str,
    date_order: DateOrder,
    parallel: bool,
) -> Result<(u32, u16), ConvertError> {
    let mut reader = open_csv_reader(input_path)?;
    let worksheet = add_streaming_worksheet(workbook, sheet_name)?;
    let mut rows = 0u32;
    let mut cols = 0u16;
    for (index, result) in reader.records().enumerate() {
        let (_, width) = checked_csv_record(result, index + 1, input_path)?;
        rows += 1;
        cols = cols.max(width);
    }
    reader
        .seek(csv::Position::new())
        .map_err(|e| match e.kind() {
            csv::ErrorKind::Io(io) => ConvertError::File(FileFailure::from_io(
                format!("Failed to rewind input file '{input_path}'"),
                io,
            )),
            _ => ConvertError::Config(e.to_string()),
        })?;
    worksheet
        .set_used_range(0, 0, rows.saturating_sub(1), cols.saturating_sub(1))
        .map_err(|e| write_error("Failed to set CSV range".into(), e))?;
    let counts = write_csv_rows(worksheet, &mut reader, input_path, date_order, parallel)?;
    if counts != (rows, cols) {
        return Err(ConvertError::Config(format!(
            "CSV dimensions changed while reading '{input_path}'"
        )));
    }
    Ok(counts)
}

/// Unwrap one `records()` item and validate the record's width.
///
/// Both CSV paths call this, so the parse-error message is written once — and
/// so is the fact that its row number is **1-based**. Both paths used to report
/// a 0-based index, from two different expressions (`row_count` here,
/// `row_count + chunk.len()` there) that happened to agree and were coupled by
/// nothing. 1-based means "row 3" is the third record and its worksheet row.
/// A quoted field may span physical lines, so this is not a text-editor line number.
fn checked_csv_record(
    result: Result<csv::StringRecord, csv::Error>,
    row_number: usize,
    input_path: &str,
) -> Result<(csv::StringRecord, u16), ConvertError> {
    let record = result.map_err(|e| match e.kind() {
        // Opening succeeds before the reader performs any I/O. A later read
        // failure must retain its errno, just like a failure to open the file.
        csv::ErrorKind::Io(io) => ConvertError::File(FileFailure::from_io(
            format!(
                "Failed to read input file '{}' at row {}",
                input_path, row_number
            ),
            io,
        )),
        _ => ConvertError::Config(format!("CSV parse error at row {}: {}", row_number, e)),
    })?;
    if row_number > MAX_ROW_1BASED as usize {
        return Err(ConvertError::Config(format!(
            "CSV row {} exceeds Excel's limit of {} rows",
            row_number, MAX_ROW_1BASED
        )));
    }
    let num_cols = excel_column_count(record.len()).map_err(ConvertError::Config)?;
    Ok((record, num_cols))
}

fn excel_column_count(count: usize) -> Result<u16, String> {
    if count > MAX_COLUMN_1BASED as usize {
        return Err(format!(
            "Column count {} exceeds Excel's limit of {} columns",
            count, MAX_COLUMN_1BASED
        ));
    }
    Ok(count as u16)
}

/// Convert a CSV file to XLSX format with automatic type detection.
///
/// # Arguments
/// * `input_path` - Path to the input CSV file
/// * `output` - Where the XLSX file goes
/// * `sheet_name` - Name of the worksheet (default: "Sheet1")
/// * `date_order` - Date parsing order for ambiguous dates (default: Auto)
///
/// # Returns
/// * `Ok((rows, cols))` - Number of rows and columns written
/// * `Err(error)` - What went wrong, tagged as filesystem or not
pub fn convert_csv_to_xlsx(
    input_path: &str,
    output: Destination<'_>,
    sheet_name: &str,
    date_order: DateOrder,
    compression_level: Option<u8>,
) -> Result<(u32, u16), ConvertError> {
    convert_csv(
        input_path,
        output,
        sheet_name,
        date_order,
        compression_level,
        false,
    )
}

/// Rows per chunk for parallel CSV processing. Picked so a parsed chunk's
/// peak memory stays bounded regardless of total file size.
const PARALLEL_CHUNK_ROWS: usize = 10_000;

/// Convert a CSV file to XLSX format using parallel processing.
///
/// Reads the CSV in chunks of `PARALLEL_CHUNK_ROWS` rows, parses each chunk in
/// parallel across rayon's thread pool, then writes the parsed chunk before
/// reading the next one. Only the parsing buffers are bounded by the chunk.
/// The worksheet retains its populated cells until the workbook is saved.
pub fn convert_csv_to_xlsx_parallel(
    input_path: &str,
    output: Destination<'_>,
    sheet_name: &str,
    date_order: DateOrder,
    compression_level: Option<u8>,
) -> Result<(u32, u16), ConvertError> {
    convert_csv(
        input_path,
        output,
        sheet_name,
        date_order,
        compression_level,
        true,
    )
}

/// Parse the chunk in parallel, write it sequentially, clear it, and advance `row_count`.
fn flush_parallel_chunk(
    worksheet: &mut Worksheet,
    chunk: &mut Vec<Vec<String>>,
    row_count: &mut u32,
    date_order: DateOrder,
    date_format: &Format,
    datetime_format: &Format,
) -> Result<(), ConvertError> {
    let parsed_rows: Vec<Vec<CellValue>> = chunk
        .par_iter()
        .map(|row| {
            row.iter()
                .map(|value| parse_value(value, date_order))
                .collect()
        })
        .collect();

    for (offset, parsed_row) in parsed_rows.into_iter().enumerate() {
        let row_u32 = *row_count + offset as u32;
        for (col_idx, cell_value) in parsed_row.into_iter().enumerate() {
            let col_u16 = col_idx as u16; // checked_csv_record bounds the row width
            write_cell(
                worksheet,
                row_u32,
                col_u16,
                cell_value,
                date_format,
                datetime_format,
            )?;
        }
    }
    *row_count += chunk.len() as u32;
    chunk.clear();
    Ok(())
}

// ============================================================================
// DataFrame support
// ============================================================================

/// Write a single cell value, tracking its content width when requested.
///
/// Shared per-cell body used by both the polars and pandas row-writing loops in
/// `write_frame`: the only difference between those two engines is how a row's
/// values are obtained, not how each cell is written.
#[allow(clippy::too_many_arguments)]
fn write_row_cell(
    worksheet: &mut Worksheet,
    row_idx: u32,
    col_idx: usize,
    value: &Bound<'_, PyAny>,
    date_format: &Format,
    datetime_format: &Format,
    col_formats: &[Option<CellFormat>],
    track_widths: bool,
    max_lens: &mut [usize],
) -> Result<CellContent, ConvertError> {
    if track_widths {
        // Char count, not byte count: width is a visual estimate.
        let len = value
            .str()
            .map(|s| s.to_string_lossy().chars().count())
            .unwrap_or(0);
        if len > max_lens[col_idx] {
            max_lens[col_idx] = len;
        }
    }
    let col = col_idx as u16; // the frame width was checked against Excel's grid
    write_py_value_with_format(
        worksheet,
        row_idx,
        col,
        value,
        date_format,
        datetime_format,
        col_formats.get(col_idx).and_then(|f| f.as_ref()),
    )
}

/// Hide a row that the autofilter's conditions exclude.
fn hide_filtered_row(worksheet: &mut Worksheet, row: u32) -> Result<(), ConvertError> {
    worksheet
        .set_row_hidden(row)
        .map(|_| ())
        .map_err(|e| write_error("Failed to hide a filtered row".into(), e))
}

/// Rows of a streamed frame, read with the GIL and written without it.
///
/// Streaming compresses while it writes, which is most of the work of an
/// export. Doing that cell by cell in the loop that reads the frame would keep
/// every other Python thread waiting, parallel exports included.
#[derive(Default)]
struct RowBatch {
    contents: Vec<CellContent>,
    /// Per row its index, and whether the autofilter's conditions show it.
    rows: Vec<(u32, bool)>,
    text_bytes: usize,
}

impl RowBatch {
    /// A batch ends after the row that reaches one of these. Taking the GIL
    /// back can cost many milliseconds when another thread is busy, and a much
    /// larger batch makes parallel exports wait for each other: the sizes
    /// measured are in `dev-docs/benchmarks.md`.
    const MAX_CELLS: usize = 65_536;
    const MAX_TEXT_BYTES: usize = 2 * 1024 * 1024;

    fn read(
        &mut self,
        value: &Bound<'_, PyAny>,
        row: u32,
        col: u16,
    ) -> Result<&CellContent, ConvertError> {
        let content = read_cell_value(value, row, col)?;
        if let CellContent::Text(text) = &content {
            self.text_bytes += text.len();
        }
        self.contents.push(content);
        Ok(&self.contents[self.contents.len() - 1])
    }

    fn end_row(&mut self, row: u32, shown: bool) {
        self.rows.push((row, shown));
    }

    fn is_full(&self) -> bool {
        self.contents.len() >= Self::MAX_CELLS || self.text_bytes >= Self::MAX_TEXT_BYTES
    }

    /// Write the rows and empty the batch.
    fn write(
        &mut self,
        py: Python<'_>,
        worksheet: &mut Worksheet,
        date_format: &Format,
        datetime_format: &Format,
        col_formats: &[Option<CellFormat>],
    ) -> Result<(), ConvertError> {
        let width = self.contents.len() / self.rows.len().max(1);
        let (rows, contents) = (&self.rows, &self.contents);
        py.detach(|| {
            for (index, &(row, shown)) in rows.iter().enumerate() {
                for (col, content) in contents[index * width..][..width].iter().enumerate() {
                    write_content(
                        worksheet,
                        row,
                        col as u16,
                        content,
                        date_format,
                        datetime_format,
                        col_formats.get(col).and_then(Option::as_ref),
                    )?;
                }
                if !shown {
                    hide_filtered_row(worksheet, row)?;
                }
            }
            Ok(())
        })?;
        self.contents.clear();
        self.rows.clear();
        self.text_bytes = 0;
        Ok(())
    }
}

/// The table name a sheet claims, as it reaches the workbook, or `None` when
/// the sheet creates no table.
///
/// The gate is `apply_frame_features`': a table is added only when a style
/// is requested, the header row is written and the frame has at least one data
/// row and one column, and `constant_memory` skips the feature altogether. It
/// lives beside that code on purpose — a pre-flight that guessed the gate
/// differently would report a conflict for a workbook that saves cleanly, which
/// is the more expensive direction to be wrong in.
///
/// `next_table_id` is the id rust_xlsxwriter would assign this table, and it is
/// what makes the pre-checks see a sheet that asked for a style and gave no
/// name. The crate names every unnamed table `Table{id}` from a workbook-wide
/// counter (`worksheet.rs::prepare_worksheet_tables`, called per worksheet from
/// `workbook.rs::prepare_tables`), so those names collide with a caller's own
/// `Table2` or a `defined_names` entry called `Table1` — and, because the crate
/// only notices while saving, the collision used to arrive as `FileError:
/// Failed to save workbook ...: Name 'Table1' has already been used in this
/// workbook`, naming neither sheet nor option.
///
/// The counter is measured, not assumed: writing three sheets and reading
/// `xl/tables/table*.xml` back gives `Table1, Table2, Table3`; an explicitly
/// named first sheet gives `Zed, Table2, Table3`, so an explicit name still
/// *consumes* an id; and a sheet that creates no table (no style, no header, no
/// data rows) consumes none. So the caller increments only when this returns
/// `Some`.
pub(crate) fn claimed_table_name(
    df: &Bound<'_, PyAny>,
    constant_memory: bool,
    include_header: bool,
    table_style: Option<&str>,
    table_name: Option<&str>,
    next_table_id: u32,
) -> Result<Option<String>, String> {
    let has_style = table_style.is_some();
    // Checked first so that a sheet asking for no table never reads the shape.
    if !table_requested(constant_memory, include_header, has_style) {
        return Ok(None);
    }
    let (row_count, col_count) = dataframe_shape(df)?;
    if !creates_table(
        constant_memory,
        include_header,
        has_style,
        row_count,
        col_count != Some(0),
    ) {
        return Ok(None);
    }
    Ok(Some(match table_name {
        Some(name) => sanitize_table_name(name),
        // Not sanitized: `TableN` is already a valid Excel name, and running it
        // through the sanitizer would only invite the two to drift.
        None => format!("Table{}", next_table_id),
    }))
}

/// Whether the options ask for an Excel table at all: a style, a header row,
/// and not constant_memory. The frame's shape decides the rest, in
/// [`creates_table`].
fn table_requested(constant_memory: bool, include_header: bool, has_style: bool) -> bool {
    has_style && include_header && !constant_memory
}

/// Whether a frame becomes an Excel table. The one statement of that rule:
/// `apply_frame_features` creates the table by it, `claimed_table_name` counts
/// the crate's automatic table ids by it, and the autofit allows for filter
/// buttons by it, so the three cannot disagree.
///
/// A table needs at least one data row and one column. The column leg is not
/// symmetry for its own sake: a frame with rows and no columns
/// (`pd.DataFrame(index=range(3))`) used to produce a one-column table over
/// `A1:A4` whose single column carried the crate-generated header `Column1`, a
/// column the caller never asked for.
fn creates_table(
    constant_memory: bool,
    include_header: bool,
    has_style: bool,
    row_count: usize,
    has_columns: bool,
) -> bool {
    table_requested(constant_memory, include_header, has_style) && row_count > 0 && has_columns
}

/// The frame's `table_options` when it sets anything, refused where the
/// options write no table: without `table_style`, or with `header=False`.
///
/// Refused rather than ignored, since an option that silently does nothing is
/// the worse failure. `table_name` without `table_style` has always been
/// ignored, and stays so: refusing it now would break existing calls. A frame
/// with no data rows writes no table either, but that depends on the data, not
/// on the options, so it is not refused: `table_options` follows `table_style`
/// there, as it does under `constant_memory`.
fn requested_table_options<'a>(
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'a>,
) -> Result<Option<&'a TableOptions>, String> {
    let Some(options) = opts.table_options.filter(|t| !t.is_empty_value()) else {
        return Ok(None);
    };
    // The workbook-wide keyword cannot be left out for one sheet; an empty
    // dict in that sheet's options switches it off there.
    let one_sheet = if config.table_options_from_keyword {
        ", or pass 'table_options': {} in this sheet's options to switch the workbook-wide \
         table_options off for it"
    } else {
        ""
    };
    if config.table_style.is_none() {
        return Err(format!(
            "table_options sets up the Excel table of the frame, and table_style is not set, \
             so no table is written. Set table_style, or leave out table_options{}",
            one_sheet
        ));
    }
    if !config.include_header {
        return Err(format!(
            "table_options sets up the Excel table of the frame, and header=False writes no \
             table. Set header=True, or leave out table_options{}",
            one_sheet
        ));
    }
    Ok(Some(options))
}

/// Refuse what the dict form of `formula_columns` cannot mean for this frame:
/// `results` of another length than the frame, and `in_table` where the options
/// write no table.
///
/// As for `table_options`, a frame without data rows and `constant_memory`
/// write no table either and are not refused.
fn reject_formula_column_conflicts(
    config: &WriteConfig<'_>,
    formulas: &IndexMap<String, FormulaColumn>,
    row_count: usize,
) -> Result<(), String> {
    let one_sheet = if config.formula_columns_from_keyword {
        ", or give this sheet its own 'formula_columns' in its options"
    } else {
        ""
    };
    for (name, column) in formulas {
        if let Some(results) = &column.results {
            if results.len() != row_count {
                return Err(format!(
                    "formula_columns['{name}']: 'results' has {} values and the frame has \
                     {row_count} data rows; give one per row{one_sheet}",
                    results.len()
                ));
            }
        }
        if column.in_table && config.table_style.is_none() {
            return Err(format!(
                "formula_columns['{name}']: 'in_table' puts the column in the Excel table of \
                 the frame, and table_style is not set, so no table is written. Set \
                 table_style, or leave out 'in_table'{one_sheet}"
            ));
        }
        if column.in_table && !config.include_header {
            return Err(format!(
                "formula_columns['{name}']: 'in_table' puts the column in the Excel table of \
                 the frame, and header=False writes no table. Set header=True, or leave out \
                 'in_table'{one_sheet}"
            ));
        }
    }
    Ok(())
}

/// Refuse a `[@Name]` that names no column of the table, because Excel does not
/// open a file with such a formula. `headers` are the final ones, after `cells`
/// and the other options that can rewrite a header.
fn reject_unknown_row_references(
    formulas: &IndexMap<String, FormulaColumn>,
    table_formulas: usize,
    headers: &[String],
) -> Result<(), String> {
    if table_formulas == 0 {
        return Ok(());
    }
    let known: Vec<String> = headers.iter().map(|h| h.trim().to_lowercase()).collect();
    for (name, column) in formulas.iter().take(table_formulas) {
        let references = same_row_columns(&column.formula);
        let unknown = references
            .iter()
            .find(|reference| !known.contains(&reference.trim().to_lowercase()));
        if let Some(unknown) = unknown {
            return Err(format!(
                "formula_columns['{name}']: the formula reads '[@{unknown}]', and the table has \
                 no column with this header"
            ));
        }
    }
    Ok(())
}

/// The total of each table column, in column order, from the keys of
/// `table_options['columns']`: a column name or a pattern, matched as
/// `column_formats` matches them, the first matching key deciding. A key that
/// matches no column of the table is refused; the formula columns beside the
/// table are none.
fn match_column_totals<'a>(
    columns: &[String],
    options: &'a TableOptions,
) -> Result<Vec<Option<&'a TableColumnTotal>>, String> {
    for pattern in options.columns.keys() {
        if !columns
            .iter()
            .any(|column| matches_pattern(column, pattern))
        {
            return Err(format!(
                "table_options['columns']['{}']: pattern matched no column of the table",
                pattern
            ));
        }
    }
    Ok(columns
        .iter()
        .map(|column| {
            options
                .columns
                .iter()
                .find(|(pattern, _)| matches_pattern(column, pattern))
                .map(|(_, total)| total)
        })
        .collect())
}

/// What a column's data cells were written as, for the format of its total.
///
/// Text, bools and empty cells do not count: `SUBTOTAL` skips them. A column
/// with no other value shows its cell format, which is what its text cells
/// carry; a column that mixes numbers, dates and datetimes has no one format,
/// and its total stays unformatted.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum ColumnUnit {
    Empty,
    One(WrittenAs),
    Mixed,
}

impl ColumnUnit {
    fn add(self, kind: WrittenAs) -> ColumnUnit {
        match (self, kind) {
            (unit, WrittenAs::Other) | (unit @ ColumnUnit::Mixed, _) => unit,
            (ColumnUnit::Empty, kind) => ColumnUnit::One(kind),
            (ColumnUnit::One(seen), kind) if seen == kind => self,
            (ColumnUnit::One(_), _) => ColumnUnit::Mixed,
        }
    }

    /// The format the total cell takes: the one the column's values carry.
    fn total_format<'a>(
        self,
        cell_format: Option<&'a CellFormat>,
        date_format: &'a Format,
        datetime_format: &'a Format,
    ) -> Option<&'a Format> {
        match self {
            ColumnUnit::One(kind) => kind.format(cell_format, date_format, datetime_format),
            ColumnUnit::Empty => WrittenAs::Other.format(cell_format, date_format, datetime_format),
            ColumnUnit::Mixed => None,
        }
    }
}

/// Whether a column's total is in the unit of its values, so that its cell
/// takes the column's format: a sum, an average, a maximum or a minimum of
/// dates is a date. A count, a standard deviation or a variance is not, and
/// neither a label nor the caller's own formula says what it is.
fn total_takes_column_format(total: &TableColumnTotal) -> bool {
    total.label.is_none()
        && matches!(
            total.function,
            Some(
                TotalFunction::Sum
                    | TotalFunction::Average
                    | TotalFunction::Max
                    | TotalFunction::Min
            )
        )
}

/// The rows a frame's table adds below its data: 1 for a total row, else 0.
///
/// For the layout checks of a sheet that holds several frames, which run
/// before any frame is written. The same rule as `write_frame`'s.
pub(crate) fn table_total_rows(
    df: &Bound<'_, PyAny>,
    constant_memory: bool,
    include_header: bool,
    table_style: Option<&str>,
    options: Option<&TableOptions>,
) -> Result<u32, String> {
    if !options.is_some_and(TableOptions::has_total_row)
        || !table_requested(constant_memory, include_header, table_style.is_some())
    {
        return Ok(0);
    }
    let (row_count, col_count) = dataframe_shape(df)?;
    Ok(u32::from(creates_table(
        constant_memory,
        include_header,
        true,
        row_count,
        col_count != Some(0),
    )))
}

/// Get a DataFrame's `(rows, columns)` without reading its data.
///
/// The column count is `None` for an object that exposes only `__len__`;
/// callers treat that as "has columns", since the alternative is to refuse a
/// table for a frame whose width simply could not be read.
///
/// Shared by `write_frame` and by the table-name pre-checks, which both feed it
/// to [`creates_table`], so two empty DataFrames sharing a table name don't
/// false-positive as a conflict.
pub(crate) fn dataframe_shape(df: &Bound<'_, PyAny>) -> Result<(usize, Option<usize>), String> {
    if df.hasattr("shape").unwrap_or(false) {
        let shape = df
            .getattr("shape")
            .map_err(|e| format!("Failed to get DataFrame shape: {}", e))?;
        let shape_tuple: (usize, usize) = shape
            .extract()
            .map_err(|e| format!("Failed to extract DataFrame shape: {}", e))?;
        Ok((shape_tuple.0, Some(shape_tuple.1)))
    } else {
        let rows: usize = df
            .call_method0("__len__")
            .map_err(|e| format!("Failed to get DataFrame length: {}", e))?
            .extract()
            .map_err(|e| format!("Failed to extract DataFrame length: {}", e))?;
        Ok((rows, None))
    }
}

/// A DataFrame's row count. See [`dataframe_shape`].
pub(crate) fn dataframe_row_count(df: &Bound<'_, PyAny>) -> Result<usize, String> {
    Ok(dataframe_shape(df)?.0)
}

/// What one frame left on its sheet, for the steps that run once per sheet.
pub(crate) struct FrameOutcome {
    /// Rows written, header included, without the `startrow` offset. The
    /// table's total row is not one of them: it is in `total_rows`.
    pub(crate) rows: u32,
    /// 1 when the frame's table has a total row below the data, else 0. A
    /// pivot table's source stops above it; nothing else may be placed on it.
    pub(crate) total_rows: u32,
    /// Columns written, formula columns included.
    pub(crate) total_cols: u16,
    /// Estimated width per written column, formula columns included; empty
    /// unless the capped autofit is on.
    pub(crate) content_widths: Vec<f64>,
    /// Content width in pixels per written column, formula columns included;
    /// empty unless the plain autofit is on.
    pub(crate) content_px: Vec<u32>,
    /// The header texts in column order, formula columns last: what a pivot
    /// table over this frame takes as its field names.
    pub(crate) header_names: Vec<String>,
}

/// The cells a frame wrote, header and formula columns included, or `None`
/// when it wrote no cell at all.
fn frame_area(sheet: &str, startrow: u32, frame: &FrameOutcome) -> Option<FrameArea> {
    (frame.rows > 0 && frame.total_cols > 0).then(|| FrameArea {
        sheet: sheet.to_string(),
        first_row: startrow,
        first_col: 0,
        last_row: startrow + frame.rows - 1,
        last_col: frame.total_cols - 1,
    })
}

/// Refuse a frame whose `rows_needed` rows, header and total row included, do
/// not fit below `startrow`.
fn reject_rows_past_the_grid(
    config: &WriteConfig<'_>,
    row_count: usize,
    rows_needed: u64,
    total_row: bool,
) -> Result<(), String> {
    if u64::from(config.startrow) + rows_needed <= u64::from(MAX_ROW_1BASED) {
        return Ok(());
    }
    Err(format!(
        "startrow={} leaves room for {} rows, but the frame needs {} ({} data rows{}{})",
        config.startrow,
        u64::from(MAX_ROW_1BASED) - u64::from(config.startrow),
        rows_needed,
        row_count,
        if config.include_header {
            " plus the header"
        } else {
            ""
        },
        if total_row { " and the total row" } else { "" }
    ))
}

/// Check what [`write_frame`] checks of a streamed frame before its first row,
/// and work out what it will write from the frame's shape and column names.
///
/// A streamed sheet is laid out by these numbers before its rows exist, and
/// the checks come before the target is touched.
pub(crate) fn plan_streamed_frame(
    py: Python<'_>,
    df: &Bound<'_, PyAny>,
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
) -> Result<FrameOutcome, ConvertError> {
    let plan = || {
        reject_autofilter_conflicts(config, opts)?;
        let columns = extract_columns(df, is_polars_dataframe(df)?)?;
        let total_cols = excel_column_count(columns.len())?;
        let font = config.look.base();
        let names: Vec<&str> = columns.iter().map(String::as_str).collect();
        build_header_formats(py, &names, opts.header_format, opts.header_formats, font)?;
        if let Some(formats) = opts.column_formats {
            build_column_formats(py, &columns, formats, font)?;
        }
        let row_count = dataframe_row_count(df)?;
        let rows_needed = row_count as u64 + u64::from(config.include_header);
        reject_rows_past_the_grid(config, row_count, rows_needed, false)?;
        Ok(FrameOutcome {
            rows: rows_needed as u32, // bounded by the check above
            total_rows: 0,
            total_cols,
            content_widths: Vec::new(),
            content_px: Vec::new(),
            header_names: columns,
        })
    };
    plan().map_err(ConvertError::Config)
}

/// Set a streamed frame's autofilter before the rows of its sheet:
/// `<sheetPr filterMode>` is stored ahead of them.
pub(crate) fn lay_out_filters(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
    plan: &FrameOutcome,
) -> Result<(), String> {
    let filters = FrameFilters::plan(py, &plan.header_names, opts)?;
    let end = config.startrow + plan.rows;
    apply_autofilter(worksheet, config, end, plan.total_cols, filters.as_ref())
}

/// Write one frame to a worksheet: its header, its data and the features bound
/// to its position (table, formula columns, conditional formats, validations,
/// autofilter).
///
/// A sheet takes three steps, and they are separate functions because a sheet
/// may hold several frames (`dfs_to_xlsx` entries naming one sheet): this one
/// per frame, then [`finish_sheet`] once for the options that describe the
/// whole sheet, then [`apply_cell_options`] per entry for the options addressed
/// by cell reference. The order across steps is fixed: the whole-sheet autofit
/// has to see every frame, and `cells` has to come after every frame so that it
/// can overwrite data. [`write_configured_sheet`] runs all three for the common
/// case of one frame.
#[allow(clippy::too_many_arguments)]
pub(crate) fn write_frame(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    sheet_name: &str,
    df: &Bound<'_, PyAny>,
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
    table_header_edits: &[CellWriteSpan<'_>],
    sheet_writes: &[CellWriteSpan<'_>],
    format_bases: &mut FormatBases,
) -> Result<FrameOutcome, ConvertError> {
    reject_autofilter_conflicts(config, opts).map_err(ConvertError::Config)?;
    let table_options = requested_table_options(config, opts).map_err(ConvertError::Config)?;

    // Create formats
    let font = config.look.base();
    let date_format = font.clone().set_num_format(DATE_NUM_FORMAT);
    let datetime_format = font.clone().set_num_format(DATETIME_NUM_FORMAT);

    let mut row_idx: u32 = config.startrow;

    // Get column names
    let is_polars = is_polars_dataframe(df).map_err(ConvertError::Config)?;
    let columns: Vec<String> = extract_columns(df, is_polars).map_err(ConvertError::Config)?;

    let col_count = excel_column_count(columns.len()).map_err(ConvertError::Config)?;

    // One header format per column, the formula columns last. Checked even when
    // no header is written, and against the formula names even when those
    // columns are skipped, so that a wrong option is refused in every mode.
    let header_names: Vec<&str> = columns
        .iter()
        .chain(opts.formula_columns.into_iter().flat_map(IndexMap::keys))
        .map(String::as_str)
        .collect();
    let header_fmts = build_header_formats(
        py,
        &header_names,
        opts.header_format,
        opts.header_formats,
        font,
    )
    .map_err(ConvertError::Config)?;

    // Build column formats if provided
    let col_formats: Vec<Option<CellFormat>> = if let Some(cf) = opts.column_formats {
        build_column_formats(py, &columns, cf, font)
            .map_err(ConvertError::Config)?
            .into_iter()
            .map(|f| f.map(CellFormat::new))
            .collect()
    } else {
        vec![None; columns.len()]
    };

    // Track max content lengths for autofit+cap (only when both are active)
    let capped = opts.column_widths.is_some_and(|w| w.contains_key("_all"));
    let track_widths = config.autofit && capped;
    // The plain autofit measures the content in pixels instead.
    let fit = config.autofit && !capped && !config.constant_memory;
    // Refuse a frame that would run off the bottom of the grid below `startrow`
    // before writing any of it, with a message that names the offset.
    let row_count: usize = dataframe_row_count(df).map_err(ConvertError::Config)?;
    let has_table = creates_table(
        config.constant_memory,
        config.include_header,
        config.table_style.is_some(),
        row_count,
        col_count > 0,
    );
    // The columns whose header the frame writes: its own, and the formula
    // columns that belong to its table. Those are the first formula columns.
    let mut headed_columns = Cow::Borrowed(columns.as_slice());
    if let Some(formulas) = opts.formula_columns {
        reject_formula_column_conflicts(config, formulas, row_count)
            .map_err(ConvertError::Config)?;
        let in_table = formulas.iter().filter(|(_, column)| column.in_table);
        let names: Vec<String> = in_table.map(|(name, _)| name.clone()).collect();
        if !names.is_empty() {
            headed_columns.to_mut().extend(names);
        }
    }
    // The table options of a frame that asks for a table; constant_memory
    // skips the table and them with it.
    // A frame that writes no table for want of data is checked like the others:
    // a total of a formula column is right or wrong whatever the data.
    let table_options = table_options.filter(|_| {
        table_requested(
            config.constant_memory,
            config.include_header,
            config.table_style.is_some(),
        )
    });
    let column_totals = match table_options {
        Some(options) => {
            match_column_totals(&headed_columns, options).map_err(ConvertError::Config)?
        }
        None => Vec::new(),
    };
    if !has_table {
        headed_columns = Cow::Borrowed(columns.as_slice());
    }
    let table_formulas = headed_columns.len() - columns.len();
    let table_col_count = excel_column_count(headed_columns.len()).map_err(ConvertError::Config)?;
    let mut max_lens = vec![0usize; headed_columns.len()];
    // Header lengths on their own, for the filter-button allowance below.
    let mut header_lens = vec![0usize; headed_columns.len()];
    let mut content_px = vec![0u32; if fit { headed_columns.len() } else { 0 }];
    // A header cell that carries a filter button needs room for it beside the
    // text, or the button covers the last characters of the name.
    let filter_buttons = header_has_filter_buttons(
        config,
        row_count,
        columns.len(),
        table_options.is_none_or(TableOptions::has_filter_buttons),
    );

    let total_row = table_options.is_some_and(TableOptions::has_total_row) && has_table;
    let rows_needed = row_count as u64 + u64::from(config.include_header) + u64::from(total_row);
    reject_rows_past_the_grid(config, row_count, rows_needed, total_row)
        .map_err(ConvertError::Config)?;
    // Cannot overflow: bounded by the check above.
    let total_row_idx = config.startrow + u32::from(config.include_header) + row_count as u32;
    if total_row {
        reject_total_row_writes(sheet_writes, sheet_name, total_row_idx, table_col_count)
            .map_err(ConvertError::Config)?;
    }
    let filters = FrameFilters::plan(py, &columns, opts).map_err(ConvertError::Config)?;
    if let Some(filters) = &filters {
        // Every cell of a filtered column has to be known when its row is
        // written. The options addressed by cell write after every frame.
        let first_row = config.startrow + u32::from(config.include_header);
        for (col, context) in filters.columns() {
            if let Some(write) = sheet_writes.iter().find(|w| {
                w.first_row < total_row_idx
                    && w.last_row >= first_row
                    && (w.first_col..=w.last_col).contains(&col)
                    && w.changes_shown_text()
            }) {
                return Err(ConvertError::Config(format!(
                    "{context}: {} changes a cell of this column, and the filter is decided \
                     from the frame. Put the value in the frame, or leave the filter out",
                    write.option
                )));
            }
        }
    }
    // What each column's values were written as, for the columns whose total
    // takes their format; empty when no total does.
    let mut units = if total_row
        && column_totals
            .iter()
            .any(|t| t.is_some_and(total_takes_column_format))
    {
        vec![ColumnUnit::Empty; columns.len()]
    } else {
        Vec::new()
    };

    // Write header if requested
    if config.include_header {
        // A table snapshots the worksheet headers. Write the final labels here so
        // width measurement, the schema, and later cell edits see the same text.
        let headers = if has_table {
            table_headers(py, sheet_name, &headed_columns, table_header_edits)
                .map_err(ConvertError::Config)?
        } else {
            Cow::Borrowed(columns.as_slice())
        };
        if let Some(formulas) = opts.formula_columns {
            reject_unknown_row_references(formulas, table_formulas, &headers)
                .map_err(ConvertError::Config)?;
        }
        for (col_idx, col_name) in headers.iter().enumerate() {
            let col = col_idx as u16; // the frame width was checked against Excel's grid
            if track_widths {
                // Char count, not byte count: width is a visual estimate.
                max_lens[col_idx] = col_name.chars().count();
                header_lens[col_idx] = max_lens[col_idx];
            }
            if fit {
                content_px[col_idx] = config.look.header_px(col_name, filter_buttons);
            }
            if let Some(fmt) = &header_fmts[col_idx] {
                worksheet
                    .write_string_with_format(row_idx, col, col_name, fmt)
                    .map_err(|e| {
                        write_error(format!("Failed to write header '{}'", col_name), e)
                    })?;
            } else {
                worksheet
                    .write_string(row_idx, col, col_name)
                    .map_err(|e| {
                        write_error(format!("Failed to write header '{}'", col_name), e)
                    })?;
            }
        }
        row_idx = config.startrow + 1; // cannot overflow: bounded by the check above
    }
    if config.autofit && total_row {
        // A total label is text in the table's columns, so the fit has to make
        // room for it as for a data cell.
        for (col_idx, total) in column_totals.iter().enumerate() {
            if let Some(label) = total.and_then(|t| t.label.as_ref()) {
                max_lens[col_idx] = max_lens[col_idx].max(label.chars().count());
                if let Some(px) = content_px.get_mut(col_idx) {
                    *px = (*px).max(config.look.text_px(label));
                }
            }
        }
    }

    let rows = if is_polars {
        df.call_method0("iter_rows")
    } else {
        // A common complex dtype promotes real neighbors to complex. A common
        // float dtype can round integers before the precision guard sees them.
        // Plain tuples preserve each column's scalar type in these cases.
        let values = df
            .getattr("values")
            .map_err(|e| format!("Failed to access DataFrame.values: {}", e))
            .map_err(ConvertError::Config)?;
        let common_kind: String = values
            .getattr("dtype")
            .and_then(|v| v.getattr("kind"))
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to read DataFrame array dtype: {}", e))
            .map_err(ConvertError::Config)?;
        let mut coerced_integer = false;
        if common_kind == "f" {
            let dtypes = df
                .getattr("dtypes")
                .and_then(|v| v.try_iter())
                .map_err(|e| format!("Failed to iterate DataFrame dtypes: {}", e))
                .map_err(ConvertError::Config)?;
            for dtype in dtypes {
                let kind: String = dtype
                    .and_then(|v| v.getattr("kind"))
                    .and_then(|v| v.extract())
                    .map_err(|e| format!("Failed to read DataFrame column dtype: {}", e))
                    .map_err(ConvertError::Config)?;
                if kind == "i" || kind == "u" {
                    coerced_integer = true;
                    break;
                }
            }
        }
        if common_kind == "c" || coerced_integer {
            let kwargs = pyo3::types::PyDict::new(py);
            kwargs
                .set_item("index", false)
                .map_err(|e| e.to_string())
                .map_err(ConvertError::Config)?;
            kwargs
                .set_item("name", py.None())
                .map_err(|e| e.to_string())
                .map_err(ConvertError::Config)?;
            df.call_method("itertuples", (), Some(&kwargs))
        } else {
            Ok(values)
        }
    }
    .map_err(|e| format!("Failed to iterate DataFrame rows: {}", e))
    .map_err(ConvertError::Config)?;
    let mut batch = config.streaming.then(RowBatch::default);
    let iter = rows
        .try_iter()
        .map_err(|e| format!("Failed to create DataFrame row iterator: {}", e))
        .map_err(ConvertError::Config)?;
    for row_result in iter {
        if row_idx >= total_row_idx {
            return Err(ConvertError::Config(format!(
                "DataFrame yielded more than {row_count} rows"
            )));
        }
        let row = row_result
            .map_err(|e| format!("Failed to read DataFrame row: {}", e))
            .map_err(ConvertError::Config)?;
        let row_iter = row
            .try_iter()
            .map_err(|e| format!("Failed to iterate DataFrame row values: {}", e))
            .map_err(ConvertError::Config)?;
        let mut width = 0;
        let mut row_shown = true;
        for (col_idx, value) in row_iter.enumerate() {
            if col_idx >= columns.len() {
                return Err(ConvertError::Config(format!(
                    "DataFrame row {} exceeds {col_count} columns",
                    row_idx + 1
                )));
            }
            width += 1;
            let value = value
                .map_err(|e| format!("Failed to read DataFrame cell: {}", e))
                .map_err(ConvertError::Config)?;
            let written = if let Some(batch) = &mut batch {
                batch.read(&value, row_idx, col_idx as u16)?
            } else {
                &write_row_cell(
                    worksheet,
                    row_idx,
                    col_idx,
                    &value,
                    &date_format,
                    &datetime_format,
                    &col_formats,
                    track_widths,
                    &mut max_lens,
                )?
            };
            if let Some(filters) = &filters {
                row_shown &= filters.shows(col_idx, written)?;
            }
            if let Some(px) = content_px.get_mut(col_idx) {
                *px = (*px).max(config.look.content_px(written));
            }
            if let Some(unit) = units.get_mut(col_idx) {
                *unit = unit.add(written.written_as());
            }
            if !format_bases.is_empty() {
                if let Some(base) = format_bases.get_mut(&(row_idx, col_idx as u16)) {
                    base.written = written.written_as();
                }
            }
        }
        if !row_shown && batch.is_none() {
            // Before the next row, which flushes this one under constant memory.
            hide_filtered_row(worksheet, row_idx)?;
        }
        if width != columns.len() {
            return Err(ConvertError::Config(format!(
                "DataFrame row {} has {width} columns, expected {col_count}",
                row_idx + 1
            )));
        }
        if let Some(batch) = &mut batch {
            batch.end_row(row_idx, row_shown);
            if batch.is_full() {
                batch.write(py, worksheet, &date_format, &datetime_format, &col_formats)?;
            }
        }
        row_idx = row_idx
            .checked_add(1)
            .ok_or_else(|| ConvertError::Config("Row count exceeds u32 limit".into()))?;
    }
    if let Some(batch) = &mut batch {
        batch.write(py, worksheet, &date_format, &datetime_format, &col_formats)?;
    }

    if row_idx != total_row_idx {
        return Err(ConvertError::Config(format!(
            "DataFrame yielded fewer than {row_count} rows"
        )));
    }

    // Convert tracked content lengths to approximate Excel column widths.
    let button_allowance = if filter_buttons {
        config.look.filter_button_chars()
    } else {
        0.0
    };
    if let Some(formulas) = opts.formula_columns {
        let own = content_px.iter_mut().skip(columns.len());
        for (px, column) in own.zip(formulas.values()) {
            *px = (*px).max(widest_result(config.look, column));
        }
        for (len, column) in max_lens[columns.len()..].iter_mut().zip(formulas.values()) {
            *len = (*len).max(longest_result(column));
        }
    }
    let mut content_widths: Vec<f64> = if track_widths {
        max_lens
            .iter()
            .zip(&header_lens)
            .map(|(&len, &header_len)| {
                let content = len as f64 + 1.0;
                let header = header_len as f64 + 1.0 + button_allowance;
                content.max(header).max(8.43)
            })
            .collect()
    } else {
        Vec::new()
    };

    // Apply the features bound to this frame's position
    let total_cols = apply_frame_features(
        py,
        worksheet,
        sheet_name,
        &columns,
        col_count,
        table_formulas,
        row_idx,
        row_count,
        config,
        &header_fmts,
        opts,
        table_options.map(|options| (options, column_totals.as_slice())),
        filters.as_ref(),
    )
    .map_err(ConvertError::Config)?;

    // Array formulas are written after every frame. Reserve the actual frame
    // width, including calculated columns, even for an array from another entry.
    if row_idx > config.startrow {
        if let Some(array) = sheet_writes.iter().find(|w| {
            w.is_array()
                && w.first_row < row_idx
                && w.last_row >= config.startrow
                && w.first_col < total_cols
        }) {
            return Err(ConvertError::Config(format!(
                "{} overlaps the frame on sheet '{sheet_name}' starting at row {}",
                array.option,
                config.startrow + 1
            )));
        }
    }

    // The table writes each total cell without a format. A total in the unit
    // of its column takes the format the column's values carry, or a total of
    // dates shows a serial number. Set on the cell the table wrote, after it,
    // so the data cells and the table part stay as they are: the table
    // column's own format (`TableColumn::set_format`) would replace the
    // format of every data cell, the date formats included.
    if total_row && config.look.changes_font() {
        // Without a format the writer gives a total cell its own default font,
        // not the workbook's.
        for (col_idx, total) in column_totals.iter().enumerate() {
            if total.is_some() {
                worksheet
                    .set_cell_format(total_row_idx, col_idx as u16, font)
                    .map_err(|e| format!("Failed to format the total row: {}", e))
                    .map_err(ConvertError::Config)?;
            }
        }
    }
    for (col_idx, (total, unit)) in column_totals.iter().zip(&units).enumerate() {
        if !total.is_some_and(total_takes_column_format) {
            continue;
        }
        let cell_format = col_formats.get(col_idx).and_then(Option::as_ref);
        if let Some(format) = unit.total_format(cell_format, &date_format, &datetime_format) {
            worksheet
                .set_cell_format(total_row_idx, col_idx as u16, format)
                .map_err(|e| format!("Failed to format the total row: {}", e))
                .map_err(ConvertError::Config)?;
        }
    }

    // Formula columns follow the frame's own, in the order they were given.
    drop(headed_columns);
    let mut header_names = columns;
    if let Some(formulas) = opts.formula_columns {
        let added = usize::from(total_cols - col_count);
        header_names.extend(formulas.keys().take(added).cloned());
        if fit {
            let beside_table = formulas.iter().take(added).skip(table_formulas);
            content_px.extend(beside_table.map(|(name, column)| {
                let header = if config.include_header {
                    config.look.header_px(name, config.autofilter)
                } else {
                    0
                };
                header.max(widest_result(config.look, column))
            }));
        }
        if track_widths {
            // Only the header and the results the caller gave have a known
            // length: no formula is calculated here. A plain-range autofilter
            // spans these columns; the columns of a table are measured above.
            let button = if config.autofilter {
                config.look.filter_button_chars()
            } else {
                0.0
            };
            let beside_table = formulas.iter().take(added).skip(table_formulas);
            content_widths.extend(beside_table.map(|(name, column)| {
                let content = longest_result(column) as f64 + 1.0;
                let header = if config.include_header {
                    name.chars().count() as f64 + 1.0 + button
                } else {
                    0.0
                };
                content.max(header).max(8.43)
            }));
        }
    }

    // The formats this frame gave to the cells that `cells` formats on top.
    // A formula column's data cells carry none.
    for (&(row, col), base) in format_bases.iter_mut() {
        let Some(name) = header_names.get(usize::from(col)) else {
            continue;
        };
        if config.include_header && row == config.startrow {
            let own = first_matching_format(name, opts.header_formats);
            base.format = match (opts.header_format, own) {
                (header, Some(own)) => merge_format_dicts(py, header, own),
                (Some(header), None) => merge_format_dicts(py, None, header),
                (None, None) => continue,
            };
        } else if (config.startrow..row_idx).contains(&row) && col < col_count {
            if let Some(own) = first_matching_format(name, opts.column_formats) {
                base.format = merge_format_dicts(py, None, own);
            }
        }
    }

    Ok(FrameOutcome {
        // Rows written, not the last row index: the offset is not part of the frame.
        rows: row_idx - config.startrow,
        total_rows: u32::from(total_row),
        total_cols,
        content_widths,
        content_px,
        header_names,
    })
}

/// The width of a formula column's widest stored result, 0 without results. A
/// stored 0 counts as none: it is what a formula without a result holds.
fn widest_result(look: &WorkbookLook, column: &FormulaColumn) -> u32 {
    let results = column.results.iter().flatten().filter(|r| *r != "0");
    results.map(|r| look.text_px(r)).max().unwrap_or(0)
}

/// The length of a formula column's longest stored result, 0 without results.
fn longest_result(column: &FormulaColumn) -> usize {
    let results = column.results.iter().flatten();
    results.map(|r| r.chars().count()).max().unwrap_or(0)
}

/// Whether the header cells of this sheet carry filter buttons: a plain-range
/// autofilter, or an Excel table (see [`creates_table`]) whose `table_options`
/// leave its filter on (`table_buttons`).
fn header_has_filter_buttons(
    config: &WriteConfig<'_>,
    row_count: usize,
    col_count: usize,
    table_buttons: bool,
) -> bool {
    if !config.include_header || config.constant_memory || col_count == 0 {
        return false;
    }
    config.autofilter
        || table_buttons
            && creates_table(
                config.constant_memory,
                config.include_header,
                config.table_style.is_some(),
                row_count,
                true,
            )
}

/// Refuse the two `autofilter` combinations that cannot mean what they say,
/// before a single cell is written.
///
/// A table brings its own filter, and rust_xlsxwriter refuses the overlap only
/// once the table is on the sheet, in words that name neither option. Without
/// a header row the first data row would carry the buttons and drop out of the
/// filtered range, which is never what was asked for.
///
/// `filters` puts conditions on that autofilter, so it needs one.
fn reject_autofilter_conflicts(
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
) -> Result<(), String> {
    if !config.autofilter {
        if opts.has_filters() {
            return Err(if config.table_style.is_some() {
                "filters cannot be combined with table_style: the conditions go on the \
                 autofilter of a plain range. Drop table_style and set autofilter=True."
                    .to_string()
            } else {
                "filters needs autofilter=True: the conditions go on that autofilter.".to_string()
            });
        }
        return Ok(());
    }
    if config.table_style.is_some() {
        return Err(
            "autofilter=True cannot be combined with table_style: an Excel table has its own \
             filter buttons. Drop one of the two."
                .to_string(),
        );
    }
    if !config.include_header {
        return Err(
            "autofilter=True needs the header row: with header=False the first data row would \
             carry the filter buttons and be left out of the filter."
                .to_string(),
        );
    }
    Ok(())
}

/// Apply the plain-range autofilter of one frame.
///
/// Like the tab colour and the freeze panes it is a sheet property and not a
/// cell write, so it also applies under `constant_memory` (measured against
/// rust_xlsxwriter 0.99.0: `<tabColor>`, `<pane>` and `<autoFilter>` are all
/// written for a constant-memory worksheet when set after the data). It is
/// applied with the frame because its range is the frame's.
///
/// `filter_col_count` is the number of columns the filter spans. Unlike a
/// table it includes the formula columns: a plain range has no reason to stop
/// short of them, and a row of filter buttons that ends two columns early
/// reads as a defect. A frame with no data rows gets a header-only filter,
/// which Excel accepts; a frame with no columns gets none.
fn apply_autofilter(
    worksheet: &mut Worksheet,
    config: &WriteConfig<'_>,
    last_row_idx: u32,
    filter_col_count: u16,
    filters: Option<&FrameFilters>,
) -> Result<(), String> {
    if config.autofilter && filter_col_count > 0 {
        let last_row = last_row_idx.saturating_sub(1).max(config.startrow);
        worksheet
            .autofilter(config.startrow, 0, last_row, filter_col_count - 1)
            .map_err(|e| format!("Failed to add autofilter: {}", e))?;
        if let Some(filters) = filters {
            filters.apply(worksheet)?;
        }
    }
    Ok(())
}

/// Apply the tab colour and the freeze panes, which describe the whole sheet.
fn apply_tab_color_and_freeze(
    worksheet: &mut Worksheet,
    config: &WriteConfig<'_>,
) -> Result<(), String> {
    if let Some(rgb) = config.tab_color {
        worksheet.set_tab_color(Color::RGB(rgb));
    }

    let freeze_at = config
        .freeze_panes
        .cell(config.include_header, config.startrow);
    if let Some((row, col)) = freeze_at {
        worksheet
            .set_freeze_panes(row, col)
            .map_err(|e| format!("Failed to freeze panes: {}", e))?;
    }
    Ok(())
}

/// Add a worksheet with the given name to the workbook.
///
/// A `constant_memory` worksheet stages its rows in a temporary file, created
/// here. Failing to create it is [`ConvertError::File`]: the temporary folder
/// is not the caller's option. rust_xlsxwriter panicked on it before 0.100.0.
pub(crate) fn add_named_worksheet<'w>(
    workbook: &'w mut Workbook,
    sheet_name: &str,
    constant_memory: bool,
) -> Result<&'w mut Worksheet, ConvertError> {
    let worksheet = if constant_memory {
        workbook
            .add_worksheet_with_constant_memory()
            .map_err(|e| ConvertError::File(temp_file_failure(sheet_name, &e)))?
    } else {
        workbook.add_worksheet()
    };
    name_worksheet(worksheet, sheet_name)
}

/// Add a worksheet whose rows go straight to the workbook's output, which has
/// to be started. Adding one writes the rest of the previous one.
pub(crate) fn add_streaming_worksheet<'w>(
    workbook: &'w mut Workbook,
    sheet_name: &str,
) -> Result<&'w mut Worksheet, ConvertError> {
    let worksheet = workbook
        .add_worksheet_with_streaming()
        .map_err(|e| write_error(format!("Failed to start sheet '{sheet_name}'"), e))?;
    name_worksheet(worksheet, sheet_name)
}

fn name_worksheet<'w>(
    worksheet: &'w mut Worksheet,
    sheet_name: &str,
) -> Result<&'w mut Worksheet, ConvertError> {
    worksheet.set_name(sheet_name).map_err(|e| {
        ConvertError::Config(format!("Failed to set sheet name '{}': {}", sheet_name, e))
    })
}

/// Classify a failure to create a `constant_memory` worksheet's temporary file.
///
/// rust_xlsxwriter reports it as `XlsxError::TempFileError(folder, io::Error)`
/// since 0.101.0 (jmcnamara/rust_xlsxwriter#213), so the `errno` comes from the
/// `io::Error` and a folder the process may not write is a `FilePermissionError`.
fn temp_file_failure(sheet_name: &str, error: &rust_xlsxwriter::XlsxError) -> FileFailure {
    let context = format!(
        "Failed to create the temporary file for constant_memory sheet '{}'",
        sheet_name
    );
    match error {
        rust_xlsxwriter::XlsxError::TempFileError(folder, io) => {
            FileFailure::from_io(format!("{} in '{}'", context, folder.display()), io)
        }
        other => FileFailure {
            message: format!("{}: {}", context, other),
            errno: None,
        },
    }
}

/// Apply what has to be on a worksheet before its first row is written:
/// streamed rows carry their height, visibility and outline level. Runs once
/// per sheet, with the options of its first entry.
pub(crate) fn start_sheet(
    worksheet: &mut Worksheet,
    opts: &EffectiveOpts<'_>,
) -> Result<(), String> {
    if let Some(view) = opts.sheet_view {
        // Creating row metadata (including an outline) captures the default height.
        if let Some(height) = view.default_row_height {
            worksheet.set_default_row_height(height);
        }
        if let Some(hide) = view.hide_unused_rows {
            worksheet.hide_unused_rows(hide);
        }
        // Set the summary side before grouping. A streamed summary row
        // cannot gain its collapsed marker once the next row is written.
        if let Some(below) = view.summary_rows_below {
            worksheet.group_symbols_above(!below);
        }
        if let Some(right) = view.summary_columns_right {
            worksheet.group_symbols_to_left(!right);
        }
        for &(first, last) in &view.hidden_rows {
            for row in first..=last {
                worksheet
                    .set_row_hidden(row)
                    .map_err(|e| format!("sheet_view: 'hidden_rows': {e}"))?;
            }
        }
        for &(first, last) in &view.hidden_columns {
            worksheet
                .set_column_range_hidden(first as u16, last as u16)
                .map_err(|e| format!("sheet_view: 'hidden_columns': {e}"))?;
        }
    }
    if let Some(groups) = opts.row_groups {
        apply_row_groups(worksheet, groups)?;
    }
    Ok(())
}

/// Write a sheet that holds one frame: all three steps of [`write_frame`].
pub(crate) fn write_configured_sheet(
    py: Python<'_>,
    workbook: &mut Workbook,
    df: &Bound<'_, PyAny>,
    sheet_name: &str,
    config: &WriteConfig<'_>,
    opts: EffectiveOpts<'_>,
) -> Result<FrameOutcome, ConvertError> {
    let worksheet = add_named_worksheet(workbook, sheet_name, config.constant_memory)?;
    start_sheet(worksheet, &opts).map_err(ConvertError::Config)?;
    let header_edits = if table_requested(
        config.constant_memory,
        config.include_header,
        config.table_style.is_some(),
    ) {
        cell_writes(sheet_name, &opts)
            .into_iter()
            .filter(|w| (w.first_row..=w.last_row).contains(&config.startrow))
            .collect()
    } else {
        Vec::new()
    };
    let sheet_writes = if !config.constant_memory
        && (opts.table_options.is_some_and(TableOptions::has_total_row)
            || opts.array_formulas.is_some_and(|m| !m.is_empty())
            || opts.has_filters())
    {
        let writes = cell_writes(sheet_name, &opts);
        crate::apply::check_array_writes(&writes).map_err(ConvertError::Config)?;
        writes
    } else {
        Vec::new()
    };
    let mut format_bases = if config.constant_memory || !opts.formats_without_value() {
        FormatBases::new()
    } else {
        format_only_cells(&cell_writes(sheet_name, &opts)).map_err(ConvertError::Config)?
    };
    let frame = write_frame(
        py,
        worksheet,
        sheet_name,
        df,
        config,
        &opts,
        &header_edits,
        &sheet_writes,
        &mut format_bases,
    )?;
    finish_sheet(worksheet, config, &opts, &SheetExtent::of(&[&frame]))
        .map_err(ConvertError::Config)?;
    apply_cell_options(
        py,
        worksheet,
        config,
        &opts,
        &mut format_bases,
        &mut InCellImages::for_workbook(py, opts.images),
    )
    .map_err(ConvertError::Config)?;
    Ok(frame)
}

/// Complex feature options that still work under `constant_memory` because they
/// are applied during the data-write phase (in `write_frame`) or once per sheet
/// (`finish_sheet`), without revisiting a row. Every other present complex
/// option is skipped.
///
/// `pivot_tables` is applied after every sheet, but writes no cell: it needs
/// only the frame's header texts, which xlsxturbo passes with
/// `set_field_names()` because the crate cannot read a flushed header row.
const CONSTANT_MEMORY_SAFE_OPTIONS: &[&str] = &[
    "column_widths",
    "header_format",
    "header_formats",
    "column_formats",
    "pivot_tables",
    "page_setup",
    "sheet_view",
    "protection",
    "row_groups",
    "column_groups",
    "ignore_errors",
    "filters",
];

/// The options of a frame that need a second pass over the rows, which
/// `constant_memory` skips and `streaming` refuses. The complex-feature list is
/// derived from `EffectiveOpts::present_complex_options` (single source of
/// truth, generated with the option fields), so adding a feature can never
/// silently drop it from the warning or the error — only the handful of scalar
/// flags are listed by hand.
fn constant_memory_skips(config: &WriteConfig<'_>, opts: &EffectiveOpts<'_>) -> Vec<&'static str> {
    let mut disabled: Vec<&str> = Vec::new();
    // Scalar config flags disabled by constant_memory.
    if config.table_style.is_some() {
        disabled.push("table_style");
    }
    if config.autofit {
        disabled.push("autofit");
    }
    if config.row_heights.is_some() {
        disabled.push("row_heights");
    }
    // Complex feature options: every present one is skipped except those applied
    // during the write phase. New features default to "skipped + warned", the
    // safe direction.
    for name in opts.present_complex_options() {
        if !CONSTANT_MEMORY_SAFE_OPTIONS.contains(&name) {
            disabled.push(name);
        }
    }
    disabled
}

/// Refuse the options of a frame that `streaming` cannot apply.
///
/// `streaming` refuses what `constant_memory` skips with a warning, because it
/// is new: `constant_memory` keeps its warning for the calls that rely on it.
/// `row_heights` describes the sheet, so it is the first frame's; on a later
/// one it is only the workbook-wide keyword, which nothing applies there.
pub(crate) fn reject_streaming_skips(
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
    first_on_sheet: bool,
) -> Result<(), String> {
    let mut refused = constant_memory_skips(config, opts);
    if !first_on_sheet || config.row_heights.is_none_or(HashMap::is_empty) {
        refused.retain(|&name| name != "row_heights");
    }
    if refused.is_empty() {
        return Ok(());
    }
    Err(format!(
        "streaming=True cannot apply these options: {}. It writes every row once, straight to \
         the output, and they need the finished rows. Leave them out, or leave out streaming",
        refused.join(", ")
    ))
}

/// Emit a `RuntimeWarning` listing the features that `constant_memory` mode
/// skips.
fn warn_constant_memory_skips(
    py: Python<'_>,
    sheet_name: &str,
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
) -> Result<(), String> {
    let disabled = constant_memory_skips(config, opts);
    if disabled.is_empty() {
        return Ok(());
    }
    crate::errors::runtime_warning(
        py,
        format!(
            "sheet '{}': constant_memory=True disables these features: {}",
            sheet_name,
            disabled.join(", ")
        ),
    )
}

/// Apply the features bound to one frame's position, after its data is written:
/// the table, formula columns, conditional formats, validations and the
/// autofilter. Returns the frame's column count, formula columns included.
///
/// In constant_memory mode only the autofilter is applied; the other four need
/// to revisit rows, and are named in the warning emitted here.
#[allow(clippy::too_many_arguments)]
fn apply_frame_features(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    sheet_name: &str,
    columns: &[String],
    col_count: u16,
    table_formulas: usize,
    last_row_idx: u32,
    row_count: usize,
    config: &WriteConfig<'_>,
    header_fmts: &[Option<Format>],
    opts: &EffectiveOpts<'_>,
    table_setup: Option<(&TableOptions, &[Option<&TableColumnTotal>])>,
    filters: Option<&FrameFilters>,
) -> Result<u16, String> {
    // Warn about every skipped feature right here, next to the skip.
    if config.constant_memory {
        // A streamed sheet got its autofilter before its rows (`lay_out_filters`),
        // and what it cannot apply was refused before them.
        if !config.streaming {
            warn_constant_memory_skips(py, sheet_name, config, opts)?;
            apply_autofilter(worksheet, config, last_row_idx, col_count, filters)?;
        }
        return Ok(col_count);
    }

    // Add Excel Table if requested; when a frame qualifies is `creates_table`.
    if let Some(style_name) = config.table_style {
        if creates_table(
            config.constant_memory,
            config.include_header,
            true,
            row_count,
            col_count > 0,
        ) {
            let style = parse_table_style(style_name)?;
            let mut table = Table::new().set_style(style);

            if let Some(name) = config.table_name {
                let sanitized = sanitize_table_name(name);
                table = table.set_name(&sanitized);
            }

            let no_options = TableOptions::default();
            let (options, totals) = table_setup.unwrap_or((&no_options, &[]));
            table = apply_table_options(table, options);

            let has_totals = options.has_total_row() && totals.iter().any(Option::is_some);
            let table_width = columns.len() + table_formulas;
            let table_header_fmts = &header_fmts[..table_width];
            if table_header_fmts.iter().any(Option::is_some) || has_totals || table_formulas > 0 {
                let first_data_row = config.startrow + 1;
                let formula_of = |index: usize| {
                    let formulas = opts.formula_columns.filter(|_| index < table_width)?;
                    let (_, column) = formulas.get_index(index.checked_sub(columns.len())?)?;
                    // Excel stores the formula of the first data row as the
                    // column's, and moves it to the others itself.
                    Some(row_formula(&column.formula, first_data_row))
                };
                let table_columns: Vec<TableColumn> = (0..table_width)
                    .map(|index| {
                        let mut column = TableColumn::new();
                        if let Some(fmt) = &table_header_fmts[index] {
                            column = column.set_header_format(fmt);
                        }
                        if let Some(formula) = formula_of(index) {
                            column = column.set_formula(formula.as_str());
                        }
                        match totals.get(index) {
                            Some(Some(total)) if has_totals => apply_column_total(column, total),
                            _ => column,
                        }
                    })
                    .collect();
                table = table.set_columns(&table_columns);
            }

            // The total row is one more row of the table, below the data.
            let last_row = last_row_idx.saturating_sub(1) + u32::from(options.has_total_row());
            let last_col = excel_column_count(table_width)?.saturating_sub(1);

            worksheet
                .add_table(config.startrow, 0, last_row, last_col, &table)
                .map_err(|e| format!("Failed to add table: {}", e))?;
        }
    }

    let data_row_start = config.startrow + u32::from(config.include_header);
    let data_row_end = last_row_idx.saturating_sub(1);
    let has_data_rows = row_count > 0 && data_row_end >= data_row_start;

    // Apply formula columns
    let mut total_col_count = col_count;
    if let Some(formulas) = opts.formula_columns {
        if !formulas.is_empty() && has_data_rows {
            let formula_cols_added = apply_formula_columns(
                worksheet,
                formulas,
                table_formulas,
                col_count,
                config.include_header.then_some(config.startrow),
                data_row_start,
                data_row_end,
                &header_fmts[columns.len()..],
            )?;
            total_col_count = col_count
                .checked_add(formula_cols_added)
                .ok_or("Total column count exceeds u16 limit")?;
        }
    }

    // Conditional formats and validations are checked on every frame and
    // written only where there are data rows: an empty frame still has columns
    // to match and configs to refuse.
    let data_rows = has_data_rows.then_some((data_row_start, data_row_end));
    if let Some(cond_fmts) = opts.conditional_formats {
        apply_conditional_formats(py, worksheet, columns, data_rows, cond_fmts)?;
    }
    if let Some(vals) = opts.validations {
        apply_validations(py, worksheet, columns, data_rows, vals)?;
    }

    // The plain-range autofilter, after the formula columns so that it spans them.
    apply_autofilter(worksheet, config, last_row_idx, total_col_count, filters)?;

    Ok(total_col_count)
}

/// The column extent of a sheet over every frame written to it, formula columns
/// included: the widest frame, and per column the widest content.
pub(crate) struct SheetExtent {
    col_count: u16,
    content_widths: Vec<f64>,
    content_px: Vec<u32>,
}

impl SheetExtent {
    pub(crate) fn of(frames: &[&FrameOutcome]) -> Self {
        fn widest<T: Copy + PartialOrd>(columns: &mut Vec<T>, frame: &[T]) {
            for (column, &width) in frame.iter().enumerate() {
                match columns.get_mut(column) {
                    Some(widest) if *widest >= width => {}
                    Some(widest) => *widest = width,
                    None => columns.push(width),
                }
            }
        }
        let mut extent = SheetExtent {
            col_count: 0,
            content_widths: Vec::new(),
            content_px: Vec::new(),
        };
        for frame in frames {
            extent.col_count = extent.col_count.max(frame.total_cols);
            widest(&mut extent.content_widths, &frame.content_widths);
            widest(&mut extent.content_px, &frame.content_px);
        }
        extent
    }
}

/// Apply the options that describe a whole sheet, once every frame on it is
/// written: page setup, sheet view, tab colour, freeze panes, column widths
/// and autofit, row heights.
///
/// `config` and `opts` are those of the first entry for the sheet, which is the
/// one that decides them. `extent` covers every frame on the sheet.
///
/// In constant_memory mode autofit and row heights are skipped; plain column
/// widths, the page setup, the sheet view, the tab colour and the freeze panes
/// apply.
pub(crate) fn finish_sheet(
    worksheet: &mut Worksheet,
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
    extent: &SheetExtent,
) -> Result<(), String> {
    let col_count = extent.col_count;
    if let Some(rules) = opts.ignore_errors {
        apply_ignore_errors(worksheet, rules)?;
    }
    if let Some(setup) = opts.page_setup {
        apply_page_setup(worksheet, setup)?;
    }
    if let Some(view) = opts.sheet_view {
        apply_sheet_view(worksheet, view)?;
    }
    if let Some(protection) = opts.protection {
        apply_protection(worksheet, protection)?;
    }

    if config.constant_memory {
        if let Some(widths) = opts.column_widths {
            apply_column_widths(worksheet, col_count, widths)?;
        }
        if let Some(groups) = opts.column_groups {
            apply_column_groups(worksheet, groups)?;
        }
        return apply_tab_color_and_freeze(worksheet, config);
    }

    apply_tab_color_and_freeze(worksheet, config)?;

    // Apply custom column widths and/or autofit
    if let Some(widths) = opts.column_widths {
        if config.autofit && widths.contains_key("_all") {
            apply_column_widths_with_autofit_cap(
                worksheet,
                col_count,
                widths,
                &extent.content_widths,
            )?;
        } else if config.autofit {
            // No "_all" cap: autofit every column to its content first, then
            // apply the explicit widths on top so listed columns win and the
            // rest still get autofitted instead of being silently skipped.
            apply_autofit(worksheet, config.look, &extent.content_px)?;
            apply_column_widths(worksheet, col_count, widths)?;
        } else {
            apply_column_widths(worksheet, col_count, widths)?;
        }
    } else if config.autofit {
        apply_autofit(worksheet, config.look, &extent.content_px)?;
    }
    if let Some(groups) = opts.column_groups {
        apply_column_groups(worksheet, groups)?;
    }

    // Apply custom row heights
    if let Some(heights) = config.row_heights {
        for (&row_idx_h, &height) in heights.iter() {
            worksheet.set_row_height(row_idx_h, height).map_err(|e| {
                format!(
                    "row_heights['{}']: failed to set row height: {}",
                    row_idx_h, e
                )
            })?;
        }
    }
    Ok(())
}

/// Apply one entry's options that are addressed by cell reference: merged
/// ranges, hyperlinks, comments, rich text, images, checkboxes, textboxes,
/// charts, sparklines, array formulas and, last, `cells`.
///
/// Runs after every frame on the sheet is written, so that a `cells` entry can
/// overwrite data of any frame. All of them are skipped in constant_memory
/// mode, and named in the warning `apply_frame_features` emits.
pub(crate) fn apply_cell_options(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    config: &WriteConfig<'_>,
    opts: &EffectiveOpts<'_>,
    format_bases: &mut FormatBases,
    in_cell_images: &mut InCellImages,
) -> Result<(), String> {
    if config.constant_memory {
        return Ok(());
    }

    let font = config.look.base();
    // Apply merged ranges
    if let Some(ranges) = opts.merged_ranges {
        if !ranges.is_empty() {
            apply_merged_ranges(py, worksheet, ranges, font)?;
        }
    }

    // Apply hyperlinks
    if let Some(links) = opts.hyperlinks {
        if !links.is_empty() {
            apply_hyperlinks(worksheet, links, font)?;
        }
    }

    // Apply comments/notes
    if let Some(cmts) = opts.comments {
        if !cmts.is_empty() {
            apply_comments(worksheet, cmts)?;
        }
    }

    // Apply rich text
    if let Some(rt) = opts.rich_text {
        if !rt.is_empty() {
            apply_rich_text(py, worksheet, rt, font)?;
        }
    }

    // Apply images
    if let Some(imgs) = opts.images {
        if !imgs.is_empty() {
            apply_images(py, worksheet, imgs, in_cell_images, font)?;
        }
    }

    // Apply checkboxes
    if let Some(cbxs) = opts.checkboxes {
        if !cbxs.is_empty() {
            apply_checkboxes(py, worksheet, cbxs, font)?;
        }
    }

    // Apply textboxes
    if let Some(tbxs) = opts.textboxes {
        if !tbxs.is_empty() {
            apply_textboxes(py, worksheet, tbxs)?;
        }
    }

    // Apply native Excel charts
    if let Some(charts) = opts.charts {
        if !charts.is_empty() {
            apply_charts(py, worksheet, charts)?;
        }
    }

    // Apply native Excel sparklines
    if let Some(sparklines) = opts.sparklines {
        if !sparklines.is_empty() {
            apply_sparklines(py, worksheet, sparklines)?;
        }
    }

    if let Some(arrays) = opts.array_formulas {
        apply_array_formulas(worksheet, arrays)?;
    }

    // Apply cells (arbitrary cell writes, after all DataFrame data)
    if let Some(cells) = opts.cells {
        if !cells.is_empty() {
            apply_cells(py, worksheet, cells, format_bases, font)?;
        }
    }

    Ok(())
}

/// The options that describe the whole workbook rather than a sheet.
///
/// Both DataFrame entry points pass them to [`finish_workbook`] together, so a
/// new workbook-wide option is one field here rather than one more parameter
/// on every function between the binding and the save.
pub(crate) struct WorkbookOptions<'a> {
    pub(crate) defined_names: Option<&'a BTreeMap<String, String>>,
    /// Zip compression level, already validated to 1..=9; `None` is the
    /// writer's default, 6.
    pub(crate) compression_level: Option<u8>,
    /// The document properties, already validated.
    pub(crate) properties: Option<&'a DocumentProperties>,
    pub(crate) read_only_recommended: bool,
    /// `None` is the writer's default, automatic.
    pub(crate) calculation_mode: Option<CalculationMode>,
    /// Percent, already validated to 0..=100; `None` is Excel's default, 60.
    pub(crate) tab_ratio: Option<u8>,
    pub(crate) chartsheets: Option<&'a IndexMap<String, ChartsheetConfig>>,
}

impl WorkbookOptions<'_> {
    /// The same options for the trial run of a streamed export, except the
    /// calculation mode, which cannot fail and which the writer does not let
    /// us copy.
    pub(crate) fn for_rehearsal(&self) -> Self {
        WorkbookOptions {
            calculation_mode: None,
            ..*self
        }
    }
}

/// Apply the workbook-level options and write the archive.
///
/// Everything that happens once per *workbook* rather than once per sheet lives
/// here, because it used to live in two places: `convert_dataframe_to_xlsx`
/// held one copy and `dfs_to_xlsx` in `lib.rs` held the other, and a rule
/// written twice gets changed once. That is on record rather than hypothetical
/// — the first draft of the GIL release below wrapped only the `convert.rs`
/// copy, and the whole suite stayed green at 739 tests because the multi-sheet
/// path had its own unwrapped save.
///
/// It also fixes the classification in one place: `apply_defined_names` is a
/// [`ConvertError::Config`] failure (the caller's `defined_names`) and the save
/// is a [`ConvertError::File`] one.
pub(crate) fn finish_workbook(
    py: Python<'_>,
    workbook: &mut Workbook,
    options: WorkbookOptions<'_>,
    output: Destination<'_>,
) -> Result<(), ConvertError> {
    apply_workbook_options(py, workbook, options)?;

    // Serialising and compressing the archive touches no Python object, so the
    // GIL is dead weight for what measured as ~58% of a `df_to_xlsx` call.
    // Holding it made threaded `df_to_xlsx` scale 1.06x across 8 threads while
    // `csv_to_xlsx` -- whose whole conversion already runs inside a `detach` --
    // scaled 5.8x on the same interpreter. Releasing it here takes the same
    // benchmark to 2.36x; the remainder is the extraction half, which reads
    // Python objects and cannot be detached. Every sheet's data has been read
    // into owned Rust types by this point, so the archive write borrows nothing
    // from the interpreter. `tests/test_concurrency.py` pins both the speedup
    // (per entry point) and the correctness of concurrent saves.
    py.detach(|| save_to(workbook, output))
        .map_err(ConvertError::File)?;

    Ok(())
}

/// Apply the workbook-level options, once every data sheet and pivot table is
/// in place.
pub(crate) fn apply_workbook_options(
    py: Python<'_>,
    workbook: &mut Workbook,
    options: WorkbookOptions<'_>,
) -> Result<(), ConvertError> {
    // Every other sheet exists by now, the ones a pivot table creates included.
    if let Some(chartsheets) = options.chartsheets {
        add_chartsheets(py, workbook, chartsheets).map_err(ConvertError::Config)?;
    }
    apply_defined_names(workbook, options.defined_names).map_err(ConvertError::Config)?;
    apply_properties(workbook, options.properties).map_err(ConvertError::Config)?;
    set_compression_level(workbook, options.compression_level);
    if options.read_only_recommended {
        workbook.read_only_recommended();
    }
    if let Some(mode) = options.calculation_mode {
        workbook.set_calculation_mode(mode);
    }
    if let Some(ratio) = options.tab_ratio {
        workbook.set_tab_ratio(ratio);
    }
    Ok(())
}

/// Set the zip compression level of the saved file; `None` keeps the writer's
/// default, 6. The level is validated where it is read (1 to 9), because
/// rust_xlsxwriter only prints a warning to stderr for a level outside that
/// range and keeps the default.
pub(crate) fn set_compression_level(workbook: &mut Workbook, level: Option<u8>) {
    if let Some(level) = level {
        workbook.set_zip_compression_level(level);
    }
}

/// One written frame, as the workbook-level pivot step sees it.
pub(crate) struct PlacedFrame<'a> {
    /// The frame's sheet, as the workbook spells it.
    pub(crate) sheet: &'a str,
    pub(crate) startrow: u32,
    pub(crate) header: bool,
    /// The cell-addressed options are skipped under constant memory, so they
    /// cannot overwrite a header cell there.
    pub(crate) constant_memory: bool,
    pub(crate) outcome: &'a FrameOutcome,
    pub(crate) opts: &'a EffectiveOpts<'a>,
}

/// Add every frame's `pivot_tables`, after every frame and every cell option.
///
/// The one pivot step of both DataFrame entry points: `frames` is every frame
/// of the workbook in entry order, with or without pivot tables, because an
/// anchor inside any of them is refused. Everything is checked before the
/// first new sheet is created.
pub(crate) fn add_pivot_tables(
    py: Python<'_>,
    workbook: &mut Workbook,
    frames: &[PlacedFrame<'_>],
) -> Result<(), ConvertError> {
    fn wanted<'a>(frame: &PlacedFrame<'a>) -> Option<&'a IndexMap<String, PivotTableConfig>> {
        frame.opts.pivot_tables.filter(|t| !t.is_empty())
    }
    if !frames.iter().any(|frame| wanted(frame).is_some()) {
        return Ok(());
    }

    let areas: Vec<Option<FrameArea>> = frames
        .iter()
        .map(|frame| frame_area(frame.sheet, frame.startrow, frame.outcome))
        .collect();
    let mut sheets: Vec<&str> = Vec::new();
    for frame in frames {
        if !sheets.contains(&frame.sheet) {
            sheets.push(frame.sheet);
        }
    }
    let requests: Vec<PivotRequest<'_>> = frames
        .iter()
        .zip(&areas)
        .filter_map(|(frame, area)| {
            Some(PivotRequest {
                area: area.as_ref(),
                sheet: frame.sheet,
                header: frame.header,
                field_names: &frame.outcome.header_names,
                tables: wanted(frame)?,
            })
        })
        .collect();
    let writes: Vec<_> = frames
        .iter()
        .filter(|frame| !frame.constant_memory)
        .flat_map(|frame| cell_writes(frame.sheet, frame.opts))
        .collect();
    // What each frame occupies, its table's total row included: a pivot table
    // may not be placed there, though its source stops above the total row.
    let occupied: Vec<FrameArea> = frames
        .iter()
        .filter_map(|frame| {
            frame_area(frame.sheet, frame.startrow, frame.outcome).map(|mut area| {
                area.last_row += frame.outcome.total_rows;
                area
            })
        })
        .collect();
    let all_areas: Vec<&FrameArea> = occupied.iter().collect();

    let plan = plan_pivot_tables(py, &sheets, &all_areas, &requests, &writes)
        .map_err(ConvertError::Config)?;
    for (name, context) in plan.new_sheets() {
        add_named_worksheet(workbook, name, false).map_err(|e| match e {
            ConvertError::Config(message) => {
                ConvertError::Config(format!("{}: {}", context, message))
            }
            file @ ConvertError::File(_) => file,
        })?;
    }
    plan.add_to(workbook).map_err(ConvertError::Config)
}

/// Convert a DataFrame (pandas or polars) to XLSX format
pub(crate) fn convert_dataframe_to_xlsx(
    py: Python<'_>,
    df: &Bound<'_, PyAny>,
    output: Destination<'_>,
    sheet_name: &str,
    config: &WriteConfig<'_>,
    opts: &ExtractedOptions,
    options: WorkbookOptions<'_>,
) -> Result<(u32, u16), ConvertError> {
    let mut workbook = config.look.start_workbook().map_err(ConvertError::Config)?;

    let frame = write_configured_sheet(
        py,
        &mut workbook,
        df,
        sheet_name,
        config,
        opts.as_effective(),
    )?;

    let effective = opts.as_effective();
    add_pivot_tables(
        py,
        &mut workbook,
        &[PlacedFrame {
            sheet: sheet_name,
            startrow: config.startrow,
            header: config.include_header,
            constant_memory: config.constant_memory,
            outcome: &frame,
            opts: &effective,
        }],
    )?;

    finish_workbook(py, &mut workbook, options, output)?;

    Ok((frame.rows, frame.total_cols))
}

#[cfg(test)]
mod constant_memory_tests {
    use super::CONSTANT_MEMORY_SAFE_OPTIONS;
    use crate::types::EffectiveOpts;

    /// Guard the one remaining hand-maintained part of the `constant_memory`
    /// skip warning: the safe/skipped classification of each complex option.
    ///
    /// `warn_constant_memory_skips` warns every present complex option except
    /// those in `CONSTANT_MEMORY_SAFE_OPTIONS`. Adding a field to the
    /// `define_options!` list auto-grows `EffectiveOpts::COMPLEX_OPTION_NAMES`,
    /// which makes this test fail until the new option is placed in exactly one
    /// of the two sets — forcing a deliberate "does this work under
    /// constant_memory?" decision instead of defaulting silently.
    #[test]
    fn every_complex_option_is_classified_for_constant_memory() {
        // The complex options that `apply_frame_features` and `apply_cell_options` skip under
        // constant_memory (everything applied only after the data write).
        const EXPECTED_SKIPPED: &[&str] = &[
            "conditional_formats",
            "formula_columns",
            "array_formulas",
            "merged_ranges",
            "hyperlinks",
            "comments",
            "validations",
            "rich_text",
            "images",
            "checkboxes",
            "textboxes",
            "charts",
            "sparklines",
            "cells",
            // The table it configures is skipped (`table_requested`), so it is too.
            "table_options",
        ];

        for &name in EffectiveOpts::COMPLEX_OPTION_NAMES {
            let safe = CONSTANT_MEMORY_SAFE_OPTIONS.contains(&name);
            let skipped = EXPECTED_SKIPPED.contains(&name);
            assert!(
                safe ^ skipped,
                "complex option '{}' must be classified exactly once as \
                 constant_memory-safe OR skipped — a newly added option needs a \
                 deliberate decision in CONSTANT_MEMORY_SAFE_OPTIONS (applied during \
                 the data write) or EXPECTED_SKIPPED (skipped + warned)",
                name
            );
        }

        // No stray/duplicate names in either set, and full coverage.
        assert_eq!(
            EffectiveOpts::COMPLEX_OPTION_NAMES.len(),
            CONSTANT_MEMORY_SAFE_OPTIONS.len() + EXPECTED_SKIPPED.len(),
            "every complex option must be accounted for exactly once across the \
             safe and skipped sets"
        );
    }
}

#[cfg(test)]
mod csv_read_error_tests {
    use super::{checked_csv_record, ConvertError};
    use std::io::{self, Read};

    struct FailingReader;

    impl Read for FailingReader {
        fn read(&mut self, _buffer: &mut [u8]) -> io::Result<usize> {
            Err(io::Error::from(io::ErrorKind::PermissionDenied))
        }
    }

    #[test]
    fn reader_io_errors_keep_the_file_category_and_errno() {
        let mut reader = csv::ReaderBuilder::new()
            .has_headers(false)
            .from_reader(FailingReader);
        let result = reader.records().next().expect("reader must attempt a read");
        let error = checked_csv_record(result, 3, "synthetic.csv").unwrap_err();
        let ConvertError::File(failure) = error else {
            panic!("a read failure must not become a configuration error");
        };
        assert_eq!(failure.errno, Some(crate::errors::errno::EACCES));
        assert!(failure.message.contains("synthetic.csv"));
        assert!(failure.message.contains("row 3"));
    }

    #[test]
    fn invalid_utf8_remains_a_parse_error() {
        let mut reader = csv::ReaderBuilder::new()
            .has_headers(false)
            .from_reader(&b"\xff\n"[..]);
        let result = reader.records().next().expect("one invalid record");
        let error = checked_csv_record(result, 1, "synthetic.csv").unwrap_err();
        assert!(
            matches!(error, ConvertError::Config(message) if message.contains("CSV parse error at row 1"))
        );
    }

    #[test]
    fn blank_records_still_obey_the_excel_row_limit() {
        let blank = csv::StringRecord::from(vec![""]);
        let last = crate::parse::MAX_ROW_1BASED as usize;
        assert!(checked_csv_record(Ok(blank.clone()), last, "wide.csv").is_ok());
        let error = checked_csv_record(Ok(blank), last + 1, "wide.csv").unwrap_err();
        assert!(matches!(error, ConvertError::Config(message) if message.contains("1048577")));
    }

    #[test]
    fn readable_records_still_succeed() {
        let mut reader = csv::ReaderBuilder::new()
            .has_headers(false)
            .from_reader(&b"synthetic,1\n"[..]);
        let result = reader.records().next().expect("one valid record");
        let (record, width) = checked_csv_record(result, 1, "synthetic.csv").unwrap();
        assert_eq!(width, 2);
        assert_eq!(record.get(0), Some("synthetic"));
    }
}
