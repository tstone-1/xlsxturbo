use crate::parse::parse_anchored_range;
use rust_xlsxwriter::ChartRange;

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
    let (r0, c0, r1, c1) =
        parse_anchored_range(range).map_err(|e| format!("{}: '{}': {}", context, key, e))?;
    Ok((
        ChartRange::new_from_range(&sheet, r0, c0, r1, c1),
        (r1 - r0) as usize + 1,
        usize::from(c1 - c0) + 1,
    ))
}
