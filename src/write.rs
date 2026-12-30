//! Shared worksheet cell writers.

use crate::convert::ConvertError;
use crate::parse::{
    is_excel_date_serial, naive_date_to_excel, naive_datetime_to_excel, NaiveDate, NaiveDateTime,
    NaiveTime,
};
use crate::types::{reject_long_number, CellValue};
use pyo3::prelude::*;
use pyo3::types::{PyBool, PyComplex, PyDate, PyDateTime, PyFloat, PyInt, PyString};
use rust_xlsxwriter::{Format, Worksheet, XlsxError};

/// Maximum safe integer for lossless f64 representation (2^53).
/// Integers beyond this range lose precision when cast to f64.
const MAX_SAFE_INT: i64 = 1 << 53;
const MAX_SAFE_INT_U64: u64 = MAX_SAFE_INT as u64;

/// Whether an integer of the given magnitude fits in an f64 without precision
/// loss. Single source of the overflow-to-string policy shared by every integer
/// write path (`write_int`, `write_uint`, and the `CellValue::Integer` arm).
fn int_fits_f64(magnitude: u64) -> bool {
    magnitude <= MAX_SAFE_INT_U64
}

/// Excel number format strings (shared with apply::apply_cells)
pub(crate) const DATE_NUM_FORMAT: &str = "yyyy-mm-dd";
pub(crate) const DATETIME_NUM_FORMAT: &str = "yyyy-mm-dd hh:mm:ss";

/// A caller's cell format, with the variants a date and a datetime value get.
///
/// A date is only readable as a date through its number format, and a caller's
/// `Format` carries one too: `General` unless they set `num_format`. Using the
/// caller's format as it stands therefore turned a bold date column into a
/// column of serial numbers (`46289` for 2026-09-24), with nothing to say so.
/// `Format::merge` keeps every property the caller set, the number format
/// included, and fills an unset one from the date default, which is the rule:
/// an explicit `num_format` wins, anything else keeps the date readable.
///
/// Built once per column or per `cells` entry, never per cell: a merge clones
/// the whole format. [`write_py_value_with_format`] takes this type rather than
/// a bare `Format` so a caller cannot hand it an unmerged one.
#[derive(Clone)]
pub(crate) struct CellFormat {
    value: Format,
    date: Format,
    datetime: Format,
}

impl CellFormat {
    pub(crate) fn new(format: Format) -> Self {
        let date = format.merge(&Format::new().set_num_format(DATE_NUM_FORMAT));
        let datetime = format.merge(&Format::new().set_num_format(DATETIME_NUM_FORMAT));
        CellFormat {
            value: format,
            date,
            datetime,
        }
    }
}

/// What [`write_py_value_with_format`] wrote a value as, for the total row of a
/// table, whose cell takes the format of its column's values.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum WrittenAs {
    /// A number, with the cell format's own number format.
    Number,
    /// A date, with the date variant of the cell format.
    Date,
    /// A datetime, with the datetime variant of the cell format.
    DateTime,
    /// Anything else: text, a bool, an empty cell.
    Other,
}

impl WrittenAs {
    /// The variant of `format` a cell written as `self` carries.
    pub(crate) fn pick(self, format: &CellFormat) -> &Format {
        match self {
            WrittenAs::Date => &format.date,
            WrittenAs::DateTime => &format.datetime,
            WrittenAs::Number | WrittenAs::Other => &format.value,
        }
    }

    /// The format a cell written as `self` carries, or `None` for no format:
    /// the same choice [`write_py_value_with_format`] makes.
    pub(crate) fn format<'a>(
        self,
        cell_format: Option<&'a CellFormat>,
        date_format: &'a Format,
        datetime_format: &'a Format,
    ) -> Option<&'a Format> {
        match self {
            WrittenAs::Date => Some(cell_format.map_or(date_format, |f| &f.date)),
            WrittenAs::DateTime => Some(cell_format.map_or(datetime_format, |f| &f.datetime)),
            WrittenAs::Number | WrittenAs::Other => cell_format.map(|f| &f.value),
        }
    }
}

/// Advancing a constant-memory or streaming sheet to the next row can fail while
/// flushing the previous row to its temporary file or to the target.
pub(crate) fn write_error(context: String, error: XlsxError) -> ConvertError {
    match error {
        XlsxError::IoError(io) => {
            ConvertError::File(crate::errors::FileFailure::from_io(context, &io))
        }
        other => ConvertError::Config(format!("{context}: {other}")),
    }
}

/// A Python value as a cell holds it.
#[derive(Clone, Debug, PartialEq)]
pub(crate) enum CellContent {
    Number(f64),
    /// The serial number of a date.
    Date(f64),
    /// The serial number of a date with a time.
    DateTime(f64),
    Bool(bool),
    /// Text; the empty text leaves the cell empty.
    Text(String),
}

impl CellContent {
    pub(crate) fn written_as(&self) -> WrittenAs {
        match self {
            CellContent::Number(_) => WrittenAs::Number,
            CellContent::Date(_) => WrittenAs::Date,
            CellContent::DateTime(_) => WrittenAs::DateTime,
            CellContent::Bool(_) | CellContent::Text(_) => WrittenAs::Other,
        }
    }

    fn empty() -> Self {
        CellContent::Text(String::new())
    }

    /// An integer, or its text for a value beyond f64 precision.
    fn integer(value: i64) -> Self {
        if int_fits_f64(value.unsigned_abs()) {
            CellContent::Number(value as f64)
        } else {
            CellContent::Text(value.to_string())
        }
    }

    /// A float, or nothing for NaN and infinity.
    fn float(value: f64) -> Self {
        if value.is_finite() {
            CellContent::Number(value)
        } else {
            CellContent::empty()
        }
    }

    /// The text of a date or other scalar that has no Excel representation.
    fn text_of(value: &Bound<'_, PyAny>, what: &str) -> Result<Self, String> {
        value
            .str()
            .map(|s| CellContent::Text(s.to_string()))
            .map_err(|e| format!("Failed to convert {} to string: {}", what, e))
    }
}

/// Read `year`, `month` and `day` off a Python date or datetime.
///
/// The datetime branch reads six more attributes after these three; only the
/// shared head is here, so the two branches still differ where they actually
/// differ. `what` is "datetime" or "date", reproducing each branch's own
/// wording.
fn extract_ymd(value: &Bound<'_, PyAny>, what: &str) -> Result<(i32, u32, u32), String> {
    let year: i32 = value
        .getattr("year")
        .and_then(|v| v.extract())
        .map_err(|e| format!("Failed to extract {} year: {}", what, e))?;
    let month: u32 = value
        .getattr("month")
        .and_then(|v| v.extract())
        .map_err(|e| format!("Failed to extract {} month: {}", what, e))?;
    let day: u32 = value
        .getattr("day")
        .and_then(|v| v.extract())
        .map_err(|e| format!("Failed to extract {} day: {}", what, e))?;
    Ok((year, month, day))
}

/// What to do about a cell that [`reject_long_number`] refuses.
const LONG_NUMBER_ADVICE: &str = "round the number, to 0 for a very small one, or write it as text";

/// Write a cell value of a CSV file to the worksheet with appropriate formatting.
pub(crate) fn write_cell(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: CellValue,
    date_format: &Format,
    datetime_format: &Format,
) -> Result<(), ConvertError> {
    let context = || format!("Write error at row {}, column {}", row + 1, col + 1);
    let written = match value {
        CellValue::Empty => {
            // rust_xlsxwriter emits nothing for an empty string, so this leaves
            // a genuinely blank cell: no `<c>` element, and COUNTA/COUNTBLANK
            // treat it as empty. Kept as an explicit write (rather than a skip)
            // so every cell goes through one path regardless of type.
            worksheet.write_string(row, col, "")
        }
        CellValue::Integer(v) => {
            if int_fits_f64(v.unsigned_abs()) {
                worksheet.write_number(row, col, v as f64)
            } else {
                worksheet.write_string(row, col, v.to_string())
            }
        }
        CellValue::Float(v) => {
            reject_long_number(v).map_err(|e| {
                ConvertError::Config(format!("{}: {e}; {LONG_NUMBER_ADVICE}", context()))
            })?;
            worksheet.write_number(row, col, v)
        }
        CellValue::Boolean(v) => worksheet.write_boolean(row, col, v),
        CellValue::Date(v) => worksheet.write_number_with_format(row, col, v, date_format),
        CellValue::DateTime(v) => worksheet.write_number_with_format(row, col, v, datetime_format),
        CellValue::String(v) => worksheet.write_string(row, col, &v),
    };
    written.map(|_| ()).map_err(|e| write_error(context(), e))
}

/// Read a Python value as the content of a cell.
pub(crate) fn read_py_value(value: &Bound<'_, PyAny>) -> Result<CellContent, String> {
    // Check for None first.
    if value.is_none() {
        return Ok(CellContent::empty());
    }

    // Boolean first (before int, since bool is subclass of int in Python).
    if let Ok(b) = value.cast::<PyBool>() {
        return Ok(CellContent::Bool(b.is_true()));
    }

    if let Ok(i) = value.cast::<PyInt>() {
        if let Ok(val) = i.extract::<i64>() {
            return Ok(CellContent::integer(val));
        }
        let s = i
            .str()
            .map_err(|e| format!("Failed to convert Python int to string: {}", e))?
            .to_string();
        return Ok(CellContent::Text(s));
    }

    if let Ok(f) = value.cast::<PyFloat>() {
        if let Ok(val) = f.extract::<f64>() {
            return Ok(CellContent::float(val));
        }
    }

    if let Ok(s) = value.cast::<PyString>() {
        return Ok(CellContent::Text(s.to_string()));
    }

    let type_name = value
        .get_type()
        .name()
        .map_err(|e| format!("Failed to get type name: {}", e))?
        .to_string();

    if type_name == "NAType" || type_name == "NaTType" {
        return Ok(CellContent::empty());
    }

    // numpy scalar bool. Checked after the `PyBool` cast above (which only
    // matches real Python bool) and before the generic int/float fallbacks
    // below, since `np.bool_`/`np.bool` satisfies `__index__` and would
    // otherwise be silently written as the number 0/1. The type name is
    // "bool_" on numpy 1.x and "bool" on numpy 2.x.
    if type_name == "bool_" || type_name == "bool" {
        if let Ok(val) = value.extract::<bool>() {
            return Ok(CellContent::Bool(val));
        }
    }

    if type_name == "datetime64" {
        // NumPy's original ISO representation works at every unit. Converting
        // a distant date to microseconds first can wrap it into an ordinary
        // date, or raise on overflow, depending on the unit and NumPy version.
        let iso = value
            .str()
            .map_err(|e| format!("Failed to read numpy datetime64: {}", e))?;
        let iso = iso
            .extract::<&str>()
            .map_err(|e| format!("Failed to read numpy datetime64: {}", e))?;
        if iso == "NaT" {
            return Ok(CellContent::empty());
        }
        let year = iso.split('-').next().and_then(|s| s.parse::<u16>().ok());
        if !year.is_some_and(|y| (1900..=9999).contains(&y)) {
            return Ok(CellContent::Text(iso.to_string()));
        }

        let us_since_epoch: i64 = value
            .call_method1("astype", ("datetime64[us]",))
            .and_then(|v| v.call_method1("astype", ("int64",)))
            .and_then(|v| v.call_method0("item"))
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to convert numpy datetime64 scalar: {}", e))?;
        let seconds = us_since_epoch.div_euclid(1_000_000);
        let nanosecond = (us_since_epoch.rem_euclid(1_000_000) as u32)
            .checked_mul(1_000)
            .ok_or_else(|| {
                "numpy datetime64 microsecond remainder exceeds nanosecond range".to_string()
            })?;
        let dt = NaiveDateTime::from_unix_seconds(seconds, nanosecond)
            .ok_or_else(|| format!("Invalid numpy datetime64 timestamp: {}", us_since_epoch))?;
        let excel_dt = naive_datetime_to_excel(dt);
        if !is_excel_date_serial(excel_dt) {
            return Ok(CellContent::Text(iso.to_string()));
        }
        return Ok(CellContent::DateTime(excel_dt));
    }

    // A frame whose columns are all timedeltas reaches here as numpy
    // `timedelta64` scalars, and a missing one is `timedelta64('NaT')`: its type
    // name is neither `NaTType` (that is pandas' NaT, which a frame with any
    // other column type yields) nor `datetime64`, so without this check it fell
    // through to `str()` and was written as the text `NaT`. NaT is `i64::MIN`
    // in every unit. Only the missing value
    // is handled here: a present duration still takes the `str()` path below,
    // whose text is part of the 1.x output.
    if type_name == "timedelta64" {
        let ticks: i64 = value
            .call_method1("astype", ("int64",))
            .and_then(|v| v.call_method0("item"))
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to convert numpy timedelta64 scalar: {}", e))?;
        if ticks == i64::MIN {
            return Ok(CellContent::empty());
        }
    }

    // Datetime before date, since datetime is subclass of date. Use a typed
    // isinstance-style check (via `cast::<PyDateTime>`) so subclasses such as
    // pendulum.DateTime or freezegun's FakeDatetime are caught here too,
    // instead of falling through to the generic str() path below. The
    // type-name comparisons are kept as a defensive fast path/fallback
    // (pandas Timestamp is itself a datetime subclass, so the typed check
    // already covers it, but the string check costs nothing extra here).
    if value.cast::<PyDateTime>().is_ok() || type_name == "datetime" || type_name == "Timestamp" {
        let (year, month, day) = extract_ymd(value, "datetime")?;
        let hour: u32 = value
            .getattr("hour")
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to extract datetime hour: {}", e))?;
        let minute: u32 = value
            .getattr("minute")
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to extract datetime minute: {}", e))?;
        let second: u32 = value
            .getattr("second")
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to extract datetime second: {}", e))?;
        let microsecond: u32 = value
            .getattr("microsecond")
            .and_then(|v| v.extract())
            .unwrap_or(0);
        let nanosecond_remainder: u32 = value
            .getattr("nanosecond")
            .and_then(|v| v.extract())
            .unwrap_or(0);
        let nanosecond = microsecond
            .checked_mul(1_000)
            .and_then(|v| v.checked_add(nanosecond_remainder))
            .ok_or_else(|| "Datetime fractional seconds exceed nanosecond range".to_string())?;

        let date = NaiveDate::from_ymd_opt(year, month, day).ok_or_else(|| {
            format!(
                "Invalid datetime date: year={}, month={}, day={}",
                year, month, day
            )
        })?;
        let time =
            NaiveTime::from_hms_nano_opt(hour, minute, second, nanosecond).ok_or_else(|| {
                format!(
                    "Invalid datetime time: hour={}, minute={}, second={}, nanosecond={}",
                    hour, minute, second, nanosecond
                )
            })?;
        let dt = NaiveDateTime::new(date, time);
        let excel_dt = naive_datetime_to_excel(dt);
        if !is_excel_date_serial(excel_dt) {
            return CellContent::text_of(value, "datetime");
        }
        return Ok(CellContent::DateTime(excel_dt));
    }

    // Typed check first, same rationale as the datetime branch above; this
    // branch is only reached for plain dates because the datetime branch
    // (checked first) already returns for any datetime/subclass instance,
    // even though `PyDate` would also match those (datetime is-a date).
    if value.cast::<PyDate>().is_ok() || type_name == "date" {
        let (year, month, day) = extract_ymd(value, "date")?;

        let date = NaiveDate::from_ymd_opt(year, month, day)
            .ok_or_else(|| format!("Invalid date: year={}, month={}, day={}", year, month, day))?;
        let excel_date = naive_date_to_excel(date);
        if !is_excel_date_serial(excel_date) {
            return CellContent::text_of(value, "date");
        }
        return Ok(CellContent::Date(excel_date));
    }

    // numpy scalar int (before f64 to avoid precision loss).
    if let Ok(val) = value.extract::<i64>() {
        return Ok(CellContent::integer(val));
    }

    if let Ok(val) = value.extract::<u64>() {
        return Ok(if int_fits_f64(val) {
            CellContent::Number(val as f64)
        } else {
            CellContent::Text(val.to_string())
        });
    }

    // NumPy complex scalars implement float() by discarding the imaginary part.
    // dtype.kind also covers complex64 and extended-precision NumPy scalars,
    // which do not inherit from Python's complex.
    if value.is_instance_of::<PyComplex>()
        || value
            .getattr("dtype")
            .and_then(|dtype| dtype.getattr("kind"))
            .and_then(|kind| kind.extract::<String>())
            .is_ok_and(|kind| kind == "c")
    {
        return CellContent::text_of(value, "complex value");
    }

    // numpy scalar float.
    if let Ok(val) = value.extract::<f64>() {
        return Ok(CellContent::float(val));
    }

    let s = value
        .str()
        .map_err(|e| format!("Failed to convert value to string: {}", e))?
        .to_string();
    Ok(CellContent::Text(s))
}

/// Read a Python value for the cell at `row` and `col`, and refuse a number
/// whose digits Excel cannot read.
pub(crate) fn read_cell_value(
    value: &Bound<'_, PyAny>,
    row: u32,
    col: u16,
) -> Result<CellContent, ConvertError> {
    let content = read_py_value(value).map_err(ConvertError::Config)?;
    if let CellContent::Number(v) = content {
        reject_long_number(v).map_err(|e| {
            let cell = rust_xlsxwriter::utility::row_col_to_cell(row, col);
            ConvertError::Config(format!("cell {cell}: {e}; {LONG_NUMBER_ADVICE}"))
        })?;
    }
    Ok(content)
}

/// Write a Python value to the worksheet with optional column format, and give
/// back what was written.
///
/// `date_format` and `datetime_format` apply when the cell has no format of its
/// own; with one, the date variants of `cell_format` do (see [`CellFormat`]).
pub(crate) fn write_py_value_with_format(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Bound<'_, PyAny>,
    date_format: &Format,
    datetime_format: &Format,
    cell_format: Option<&CellFormat>,
) -> Result<CellContent, ConvertError> {
    let content = read_cell_value(value, row, col)?;
    write_content(
        worksheet,
        row,
        col,
        &content,
        date_format,
        datetime_format,
        cell_format,
    )?;
    Ok(content)
}

/// Write what [`read_cell_value`] read. Touches no Python object.
pub(crate) fn write_content(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    content: &CellContent,
    date_format: &Format,
    datetime_format: &Format,
    cell_format: Option<&CellFormat>,
) -> Result<(), ConvertError> {
    use CellContent::{Bool, Date, DateTime, Number, Text};
    let format = content
        .written_as()
        .format(cell_format, date_format, datetime_format);
    let (result, what) = match (content, format) {
        (Number(v) | Date(v) | DateTime(v), Some(format)) => (
            worksheet.write_number_with_format(row, col, *v, format),
            "number",
        ),
        (Number(v) | Date(v) | DateTime(v), None) => {
            (worksheet.write_number(row, col, *v), "number")
        }
        (Bool(v), Some(format)) => (
            worksheet.write_boolean_with_format(row, col, *v, format),
            "boolean",
        ),
        (Bool(v), None) => (worksheet.write_boolean(row, col, *v), "boolean"),
        (Text(v), Some(format)) => (
            worksheet.write_string_with_format(row, col, v, format),
            "text",
        ),
        (Text(v), None) => (worksheet.write_string(row, col, v), "text"),
    };
    if let Err(e) = result {
        return Err(write_error(
            format!("Failed to write {what} at row {row}, col {col}"),
            e,
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{int_fits_f64, write_error, ConvertError, XlsxError, MAX_SAFE_INT};

    #[test]
    fn flushing_a_row_keeps_the_io_error() {
        let io = std::io::Error::from(std::io::ErrorKind::StorageFull);
        let failure = write_error("Failed to write text".into(), XlsxError::IoError(io));
        let ConvertError::File(file) = failure else {
            panic!("a failed flush is a file error");
        };
        assert_eq!(file.errno, Some(crate::errors::errno::ENOSPC));
        assert!(file.message.starts_with("Failed to write text: "));
    }

    /// The cutoff is a claim about IEEE-754, so check the claim rather than the
    /// constant.
    ///
    /// `int_fits_f64` says every magnitude up to and including 2^53 survives a
    /// round trip through `f64`. That is only worth asserting against the
    /// hardware: a test comparing the constant to itself would pass with the
    /// boundary set anywhere at all.
    #[test]
    fn the_cutoff_is_where_f64_actually_stops_being_exact() {
        for magnitude in [1u64, 2, MAX_SAFE_INT as u64 - 1, MAX_SAFE_INT as u64] {
            assert!(int_fits_f64(magnitude), "{} should fit", magnitude);
            assert_eq!(
                magnitude as f64 as u64, magnitude,
                "{} claimed to fit but does not round-trip",
                magnitude
            );
        }

        // 2^53 + 1 is the first integer f64 cannot represent: it rounds to
        // 2^53, so the round trip silently returns a different number. This is
        // the whole reason for the string fallback.
        let first_lossy = MAX_SAFE_INT as u64 + 1;
        assert!(!int_fits_f64(first_lossy));
        assert_ne!(first_lossy as f64 as u64, first_lossy);
    }

    /// Both extremes of `i64` take the string path, `i64::MIN` included.
    ///
    /// `i64::MIN.abs()` overflows, and in a release build (no overflow checks)
    /// it wraps back to `i64::MIN`, which compares as *less* than the cutoff --
    /// so the one value most in need of the string fallback would have taken
    /// the lossy numeric path. `unsigned_abs` is what makes this pass; the test
    /// exists so a revert to `abs()` cannot go unnoticed.
    #[test]
    fn both_i64_extremes_are_too_large_for_f64() {
        assert!(!int_fits_f64(i64::MAX.unsigned_abs()));
        assert!(!int_fits_f64(i64::MIN.unsigned_abs()));
        assert_eq!(i64::MIN.unsigned_abs(), 1u64 << 63);
    }

    /// Magnitude, not value: the cutoff is symmetric about zero.
    #[test]
    fn the_cutoff_is_symmetric() {
        for v in [MAX_SAFE_INT, -MAX_SAFE_INT] {
            assert!(int_fits_f64(v.unsigned_abs()));
        }
        for v in [MAX_SAFE_INT + 1, -(MAX_SAFE_INT + 1)] {
            assert!(!int_fits_f64(v.unsigned_abs()));
        }
    }
}
