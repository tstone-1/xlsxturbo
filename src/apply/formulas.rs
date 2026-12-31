//! Formula column application helpers.

use crate::types::{FormulaColumn, StoredResult};
use indexmap::IndexMap;
use rust_xlsxwriter::{Format, Formula, FormulaResult, Worksheet};

/// The formula of one row: `{row}` is its number, counted from 1.
pub(crate) fn row_formula(template: &str, row: u32) -> String {
    template.replace("{row}", &(u64::from(row) + 1).to_string())
}

/// Write the formula columns of one frame, from `start_col` on, and return how
/// many there are.
///
/// The first `in_table` of them belong to the frame's Excel table. Their
/// headers are written with those of the frame, and the table wrote the first
/// row's formula into every row, which this replaces by the row's own.
#[allow(clippy::too_many_arguments)]
pub(crate) fn apply_formula_columns(
    worksheet: &mut Worksheet,
    formula_columns: &IndexMap<String, FormulaColumn>,
    in_table: usize,
    start_col: u16,
    header_row: Option<u32>,
    data_start_row: u32,
    data_end_row: u32,
    header_formats: &[Option<Format>],
) -> Result<u16, String> {
    let mut col_offset = 0u16;

    for (col_name, column) in formula_columns {
        let col_idx = start_col
            .checked_add(col_offset)
            .ok_or("Formula column index exceeds u16 limit")?;
        let index = usize::from(col_offset);

        // Write header for formula column (only when headers are enabled)
        if let Some(header_row) = header_row.filter(|_| index >= in_table) {
            match header_formats.get(index) {
                Some(Some(fmt)) => {
                    worksheet.write_string_with_format(header_row, col_idx, col_name, fmt)
                }
                _ => worksheet.write_string(header_row, col_idx, col_name),
            }
            .map_err(|e| {
                format!("formula_columns['{col_name}']: failed to write the column header: {e}")
            })?;
        }

        // Write formula for each data row
        for (row, data_row) in (data_start_row..=data_end_row).zip(0usize..) {
            let mut formula = Formula::new(row_formula(&column.formula, row));
            if index < in_table {
                // The form the table stores for a reference such as `[@Price]`.
                formula = formula.escape_table_functions();
            }
            let result = column.results.as_ref().and_then(|r| r.get(data_row));
            if let Some(result) = result {
                formula = formula.set_result_typed(match result.clone() {
                    StoredResult::Inferred(text) => FormulaResult::Inferred(text),
                    StoredResult::Text(text) => FormulaResult::String(text),
                });
            }
            worksheet
                .write_formula(row, col_idx, formula)
                .map_err(|e| {
                    format!(
                        "formula_columns['{col_name}']: failed to write the formula at row {row}: {e}"
                    )
                })?;
            if result.is_some_and(|result| result.as_str().is_empty()) {
                // An empty text counts as no result and leaves the 0.
                worksheet.set_formula_result(row, col_idx, "");
            }
        }

        col_offset = col_offset
            .checked_add(1)
            .ok_or("Formula column count exceeds u16 limit")?;
    }

    Ok(col_offset)
}

/// The writer stores the formula at the top left and pads the rest with zeros.
pub(crate) fn apply_array_formulas(
    worksheet: &mut Worksheet,
    arrays: &IndexMap<String, crate::types::ArrayFormula>,
) -> Result<(), String> {
    for (address, array) in arrays {
        let (top, left, bottom, right) = array.area;
        let formula = array.formula.as_str();
        if array.dynamic {
            worksheet.write_dynamic_array_formula(top, left, bottom, right, formula)
        } else {
            worksheet.write_array_formula(top, left, bottom, right, formula)
        }
        .map_err(|e| format!("array_formulas['{address}']: {e}"))?;
    }
    Ok(())
}
