use crate::parse::{parse_cell_range, parse_cell_ref};
use rust_xlsxwriter::ChartRange;

/// Remove only Excel's optional column and row anchors. Stray dollar signs
/// must reach the A1 parser so they cannot silently change the address.
fn relative_cell(cell: &str) -> String {
    let cell = cell.strip_prefix('$').unwrap_or(cell);
    let col_end = cell.bytes().take_while(u8::is_ascii_alphabetic).count();
    let (column, row) = cell.split_at(col_end);
    format!(
        "{}{}",
        column,
        if column.is_empty() {
            row
        } else {
            row.strip_prefix('$').unwrap_or(row)
        }
    )
}

/// Read a sheet-qualified A1 range for a chart or sparkline. Passing coordinates
/// to the writer preserves lowercase addresses and sheet names containing '!'.
pub(super) fn qualified_range(
    context: &str,
    key: &str,
    value: &str,
) -> Result<(ChartRange, usize, usize), String> {
    let Some((sheet, range)) = value.rsplit_once('!') else {
        return Err(format!(
            "{}: '{}' must include a sheet name, e.g. 'Sheet1!{}'",
            context, key, value
        ));
    };
    let sheet = sheet.strip_prefix('=').unwrap_or(sheet);
    let sheet = match sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
        Some(quoted) => quoted.replace("''", "'"),
        None => sheet.to_owned(),
    };
    if sheet.is_empty() {
        return Err(format!("{}: '{}' has an empty sheet name", context, key));
    }
    let (r0, c0, r1, c1) = if let Some((first, last)) = range.split_once(':') {
        parse_cell_range(&format!("{}:{}", relative_cell(first), relative_cell(last)))
    } else {
        parse_cell_ref(&relative_cell(range)).map(|(r, c)| (r, c, r, c))
    }
    .map_err(|e| format!("{}: '{}': {}", context, key, e))?;
    Ok((
        ChartRange::new_from_range(&sheet, r0, c0, r1, c1),
        (r1 - r0) as usize + 1,
        usize::from(c1 - c0) + 1,
    ))
}
