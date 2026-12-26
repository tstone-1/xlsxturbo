//! Filter conditions on the columns of a plain-range autofilter.
//!
//! Excel does not filter again when it opens a file, so the file carries both
//! the conditions and the rows they hide. rust_xlsxwriter hides rows by a
//! comparison of its own that differs from Excel's
//! (`dev-docs/upstream-rust-xlsxwriter.md`, "Filter conditions"), so that is
//! turned off here and each row is decided while it is written, where its
//! values are known. The rules below were read off Excel by letting it apply
//! each filter again.

use crate::convert::ConvertError;
use crate::parse::{first_matching_format, NaiveDate};
use crate::types::{ColumnFilter, EffectiveOpts, FilterTest, Order, TextPlace};
use crate::write::CellContent;
use pyo3::prelude::*;
use rust_xlsxwriter::{FilterCondition, FilterCriteria, Worksheet};
use std::borrow::Cow;
use std::collections::HashSet;
use unicode_normalization::UnicodeNormalization;

/// Excel refuses to open a file with a longer condition, wildcards included.
const MAX_CONDITION_UNITS: usize = 255;

/// The filters of one frame, matched to its columns.
pub(crate) struct FrameFilters {
    columns: Vec<PlannedFilter>,
}

struct PlannedFilter {
    col: u16,
    /// Names the option and the column in an error.
    context: String,
    /// The column's own number format, which decides the text its numbers show.
    num_format: Option<String>,
    rule: Rule,
}

/// A column filter with its texts prepared for comparing.
enum Rule {
    /// The texts as the file gets them and folded, and whether blanks show.
    List {
        written: Vec<String>,
        folded: HashSet<String>,
        blanks: bool,
    },
    Tests {
        first: Test,
        second: Option<Test>,
        either: bool,
    },
}

enum Test {
    Blank,
    NotBlank,
    Shows {
        written: String,
        folded: String,
    },
    DiffersFromNumber(f64),
    DiffersFromBool(bool),
    DiffersFromText {
        written: String,
        folded: String,
    },
    Compare(Order, f64),
    Text {
        place: TextPlace,
        negated: bool,
        written: String,
        folded: String,
    },
}

impl FrameFilters {
    /// Match `filters` to the frame's columns and check everything that does
    /// not depend on the data. `Ok(None)` when no column is filtered.
    pub(crate) fn plan(
        py: Python<'_>,
        columns: &[String],
        opts: &EffectiveOpts<'_>,
    ) -> Result<Option<Self>, String> {
        let Some(filters) = opts.filters.filter(|filters| !filters.is_empty()) else {
            return Ok(None);
        };
        let mut planned = Vec::with_capacity(filters.len());
        for (name, filter) in filters {
            let context = format!("filters['{name}']");
            let mut matches = columns.iter().enumerate().filter(|(_, c)| *c == name);
            let Some((col, _)) = matches.next() else {
                let formula = opts.formula_columns.is_some_and(|f| f.contains_key(name));
                return Err(if formula {
                    format!(
                        "{context}: a formula column cannot be filtered, because its results \
                         are not known before Excel calculates them"
                    )
                } else {
                    format!("{context}: the frame has no column with this name")
                });
            };
            if matches.next().is_some() {
                return Err(format!(
                    "{context}: the frame has several columns with this name"
                ));
            }
            let num_format = own_num_format(py, name, opts)?;
            let rule = Rule::new(filter, &context)?;
            if let Some(format) = &num_format {
                rule.check_num_format(format, &context)?;
            }
            planned.push(PlannedFilter {
                col: col as u16, // the frame width was checked against Excel's grid
                context,
                num_format,
                rule,
            });
        }
        Ok(Some(FrameFilters { columns: planned }))
    }

    /// The columns that carry a condition, with the context of each.
    pub(crate) fn columns(&self) -> impl Iterator<Item = (u16, &str)> {
        self.columns.iter().map(|f| (f.col, f.context.as_str()))
    }

    /// Whether the filter of column `col` shows a row with this value. A
    /// column without a filter shows every row.
    pub(crate) fn shows(&self, col: usize, content: &CellContent) -> Result<bool, ConvertError> {
        match self.columns.iter().find(|f| usize::from(f.col) == col) {
            Some(filter) => filter.shows(content).map_err(ConvertError::Config),
            None => Ok(true),
        }
    }

    /// Put the conditions on the worksheet, whose autofilter range is set.
    pub(crate) fn apply(&self, worksheet: &mut Worksheet) -> Result<(), String> {
        worksheet.filter_automatic_off();
        for filter in &self.columns {
            worksheet
                .filter_column(filter.col, &filter.rule.condition())
                .map_err(|e| format!("{}: {e}", filter.context))?;
        }
        Ok(())
    }
}

/// The `num_format` that `column_formats` gives a column.
fn own_num_format(
    py: Python<'_>,
    name: &str,
    opts: &EffectiveOpts<'_>,
) -> Result<Option<String>, String> {
    let format = first_matching_format(name, opts.column_formats);
    let Some(value) = format.and_then(|f| f.get("num_format")) else {
        return Ok(None);
    };
    value
        .extract::<Option<String>>(py)
        .map_err(|e| format!("column_formats: 'num_format' of column '{name}': {e}"))
}

impl PlannedFilter {
    fn shows(&self, content: &CellContent) -> Result<bool, String> {
        match &self.rule {
            Rule::List { folded, blanks, .. } => {
                if is_blank(content) {
                    return Ok(*blanks);
                }
                // A list of blanks alone needs no text, so no format matters.
                Ok(!folded.is_empty() && folded.contains(&fold_shown(&self.shown_text(content)?)))
            }
            Rule::Tests {
                first,
                second,
                either,
            } => {
                let one = self.passes(first, content)?;
                let Some(second) = second else {
                    return Ok(one);
                };
                let two = self.passes(second, content)?;
                Ok(if *either { one || two } else { one && two })
            }
        }
    }

    fn passes(&self, test: &Test, content: &CellContent) -> Result<bool, String> {
        use CellContent::{Bool, Date, DateTime, Number, Text};
        Ok(match (test, content) {
            (Test::Blank, _) => is_blank(content),
            (Test::NotBlank, _) => !is_blank(content),
            (Test::Shows { folded, .. }, _) => fold_shown(&self.shown_text(content)?) == *folded,
            (Test::DiffersFromNumber(value), Number(v) | Date(v) | DateTime(v)) => {
                round_15(*v) != *value
            }
            (Test::DiffersFromBool(value), Bool(v)) => v != value,
            (Test::DiffersFromText { folded, .. }, Text(v)) => fold_case(trim(v)) != *folded,
            // Another kind of value always differs, an empty cell included.
            (
                Test::DiffersFromNumber(_)
                | Test::DiffersFromBool(_)
                | Test::DiffersFromText { .. },
                _,
            ) => true,
            (Test::Compare(order, value), Number(v) | Date(v) | DateTime(v)) => {
                let v = round_15(*v);
                match order {
                    Order::Greater => v > *value,
                    Order::GreaterOrEqual => v >= *value,
                    Order::Less => v < *value,
                    Order::LessOrEqual => v <= *value,
                }
            }
            // Text never counts for a comparison, not even "5".
            (Test::Compare(..), _) => false,
            (
                Test::Text {
                    place,
                    negated,
                    folded,
                    ..
                },
                Text(v),
            ) => {
                let text = fold_case(trim(v));
                let found = match place {
                    TextPlace::Anywhere => text.contains(folded),
                    TextPlace::Start => text.starts_with(folded),
                    TextPlace::End => text.ends_with(folded),
                };
                found != *negated
            }
            // Only text is searched, so a number or a date never holds it.
            (Test::Text { negated, .. }, _) => *negated,
        })
    }

    /// The text Excel shows for a value in this column.
    fn shown_text<'a>(&self, content: &'a CellContent) -> Result<Cow<'a, str>, String> {
        let is_text = matches!(content, CellContent::Text(_) | CellContent::Bool(_));
        if let (false, Some(format)) = (is_text, &self.num_format) {
            return Err(format!(
                "{}: a list and '==' compare the text Excel shows, and the num_format \
                 '{format}' decides that text for the numbers and dates of this column. \
                 Compare the values with '>=' and '<=' instead, joined by 'and', or leave \
                 the num_format out",
                self.context
            ));
        }
        Ok(shown_unformatted(content))
    }
}

impl Rule {
    fn new(filter: &ColumnFilter, context: &str) -> Result<Self, String> {
        let pair = |first: &FilterTest, second: &FilterTest, either: bool| {
            Ok(Rule::Tests {
                first: Test::new(first, context)?,
                second: Some(Test::new(second, context)?),
                either,
            })
        };
        match filter {
            ColumnFilter::List(values) => Rule::list(values, context),
            // Excel reads a lone `=` as a list of one value.
            ColumnFilter::One(FilterTest::Shows(value)) => {
                Rule::list(std::slice::from_ref(value), context)
            }
            ColumnFilter::One(FilterTest::Blank) => Ok(Rule::List {
                written: Vec::new(),
                folded: HashSet::new(),
                blanks: true,
            }),
            ColumnFilter::One(test) => Ok(Rule::Tests {
                first: Test::new(test, context)?,
                second: None,
                either: false,
            }),
            ColumnFilter::Both(first, second) => pair(first, second, false),
            ColumnFilter::Either(first, second) => pair(first, second, true),
        }
    }

    fn list(values: &[CellContent], context: &str) -> Result<Self, String> {
        let mut blanks = false;
        let mut written = Vec::new();
        let mut folded = HashSet::new();
        for value in values {
            if is_blank(value) {
                blanks = true;
                continue;
            }
            let text = trim(&shown_unformatted(value)).to_string();
            check_length(&text, context)?;
            if folded.insert(fold_shown(&text)) {
                written.push(text);
            }
        }
        Ok(Rule::List {
            written,
            folded,
            blanks,
        })
    }

    fn condition(&self) -> FilterCondition {
        match self {
            Rule::List {
                written, blanks, ..
            } => {
                let mut condition = FilterCondition::new();
                for text in written {
                    condition = condition.add_list_filter(text.as_str());
                }
                if *blanks {
                    condition = condition.add_list_blanks_filter();
                }
                condition
            }
            Rule::Tests {
                first,
                second,
                either,
            } => {
                let mut condition = first.add_to(FilterCondition::new());
                if let Some(second) = second {
                    condition = second.add_to(condition);
                    if *either {
                        condition = condition.add_custom_boolean_or();
                    }
                }
                condition
            }
        }
    }

    /// Refuse a number format that changes what the rule compares in a way
    /// that cannot be followed here: one that hides values from a test for
    /// blanks, or that rewrites text for a comparison with shown text.
    fn check_num_format(&self, format: &str, context: &str) -> Result<(), String> {
        let (blanks, shown) = match self {
            Rule::List {
                blanks, written, ..
            } => (*blanks, !written.is_empty()),
            Rule::Tests { first, second, .. } => {
                let any = |check: fn(&Test) -> bool| check(first) || second.iter().any(check);
                (
                    any(|t| matches!(t, Test::Blank | Test::NotBlank)),
                    any(|t| matches!(t, Test::Shows { .. })),
                )
            }
        };
        let sections = format_sections(format);
        if (blanks || shown) && sections.iter().any(|s| !section_shows_something(s)) {
            return Err(format!(
                "{context}: the num_format '{format}' of this column can show nothing for a \
                 value, and Excel's filter counts that cell as blank. Use another num_format \
                 or another condition"
            ));
        }
        // The fourth section, or the one with an `@`, is for text.
        let text_section = sections
            .get(3)
            .or_else(|| sections.iter().find(|s| s.contains('@')));
        let adds_to_text = text_section.is_some_and(|s| s.contains(|c| !matches!(c, '@' | ' ')));
        if (blanks && adds_to_text) || (shown && format != "@" && text_section.is_some()) {
            return Err(format!(
                "{context}: blanks, a list and '==' go by the text Excel shows, and the \
                 num_format '{format}' of this column changes how text is shown"
            ));
        }
        Ok(())
    }
}

impl Test {
    fn new(test: &FilterTest, context: &str) -> Result<Self, String> {
        Ok(match test {
            FilterTest::Blank => Test::Blank,
            FilterTest::NotBlank => Test::NotBlank,
            FilterTest::Shows(value) => {
                let text = trim(&shown_unformatted(value)).to_string();
                if text.contains('~') {
                    // Excel finds no cell for `~~` in an equality.
                    return Err(format!(
                        "{context}: Excel cannot match a text with '~' by '==' beside a \
                         second condition"
                    ));
                }
                Test::Shows {
                    folded: fold_shown(&text),
                    written: checked_length(escape_wildcards(&text), 0, context)?,
                }
            }
            FilterTest::Differs(value) => match value {
                CellContent::Bool(value) => Test::DiffersFromBool(*value),
                CellContent::Text(text) if reads_as_value(trim(text)) => {
                    return Err(format!(
                        "{context}: Excel reads '{text}' after '!=' as a number, a date or \
                         another value, and shows the cells that hold this text. Use \
                         'not_containing' for the text, or give a number or a date"
                    ));
                }
                CellContent::Text(text) => Test::DiffersFromText {
                    written: checked_length(escape_wildcards(trim(text)), 0, context)?,
                    folded: fold_case(trim(text)),
                },
                CellContent::Number(v) | CellContent::Date(v) | CellContent::DateTime(v) => {
                    Test::DiffersFromNumber(round_15(*v))
                }
            },
            FilterTest::Compare(order, value) => Test::Compare(*order, round_15(*value)),
            FilterTest::Text {
                place,
                negated,
                text,
            } => {
                // The writer adds the wildcards around the text.
                let wildcards = match place {
                    TextPlace::Anywhere => 2,
                    TextPlace::Start | TextPlace::End => 1,
                };
                Test::Text {
                    place: *place,
                    negated: *negated,
                    written: checked_length(escape_wildcards(text), wildcards, context)?,
                    folded: fold_case(text),
                }
            }
        })
    }

    fn add_to(&self, condition: FilterCondition) -> FilterCondition {
        use FilterCriteria::{EqualTo, NotEqualTo};
        match self {
            Test::Blank => condition.add_custom_filter(EqualTo, ""),
            // Excel's own spelling of "not blank".
            Test::NotBlank => condition.add_custom_filter(NotEqualTo, " "),
            Test::Shows { written, .. } => condition.add_custom_filter(EqualTo, written.as_str()),
            Test::DiffersFromNumber(value) => {
                condition.add_custom_filter(NotEqualTo, number_condition(*value).as_str())
            }
            Test::DiffersFromBool(value) => {
                condition.add_custom_filter(NotEqualTo, if *value { "TRUE" } else { "FALSE" })
            }
            Test::DiffersFromText { written, .. } => {
                condition.add_custom_filter(NotEqualTo, written.as_str())
            }
            Test::Compare(order, value) => {
                let criteria = match order {
                    Order::Greater => FilterCriteria::GreaterThan,
                    Order::GreaterOrEqual => FilterCriteria::GreaterThanOrEqualTo,
                    Order::Less => FilterCriteria::LessThan,
                    Order::LessOrEqual => FilterCriteria::LessThanOrEqualTo,
                };
                condition.add_custom_filter(criteria, number_condition(*value).as_str())
            }
            Test::Text {
                place,
                negated,
                written,
                ..
            } => {
                let criteria = match (place, negated) {
                    (TextPlace::Anywhere, false) => FilterCriteria::Contains,
                    (TextPlace::Anywhere, true) => FilterCriteria::DoesNotContain,
                    (TextPlace::Start, false) => FilterCriteria::BeginsWith,
                    (TextPlace::Start, true) => FilterCriteria::DoesNotBeginWith,
                    (TextPlace::End, false) => FilterCriteria::EndsWith,
                    (TextPlace::End, true) => FilterCriteria::DoesNotEndWith,
                };
                condition.add_custom_filter(criteria, written.as_str())
            }
        }
    }
}

/// Whether Excel can read this text after `!=` as something other than text,
/// in one language or another: a number, a percentage, an amount, a date, a
/// time, a Boolean or an error value. Errs on the side of yes.
fn reads_as_value(text: &str) -> bool {
    const WORDS: &[&str] = &[
        "e",
        "a",
        "p",
        "t",
        "am",
        "pm",
        "jan",
        "feb",
        "mar",
        "apr",
        "may",
        "jun",
        "jul",
        "aug",
        "sep",
        "sept",
        "oct",
        "nov",
        "dec",
        "january",
        "february",
        "march",
        "april",
        "june",
        "july",
        "august",
        "september",
        "october",
        "november",
        "december",
    ];
    let lower = text.to_lowercase();
    if lower == "true" || lower == "false" || lower.starts_with('#') {
        return true;
    }
    if !lower.contains(|c: char| c.is_ascii_digit()) {
        return !lower.contains(char::is_alphanumeric); // such as "-"
    }
    lower
        .split(|c: char| !c.is_alphabetic())
        .filter(|word| !word.is_empty())
        .all(|word| WORDS.contains(&word))
}

fn checked_length(text: String, wildcards: usize, context: &str) -> Result<String, String> {
    let units = text.encode_utf16().count() + wildcards;
    if units > MAX_CONDITION_UNITS {
        return Err(format!(
            "{context}: Excel does not open a file with a filter text longer than \
             {MAX_CONDITION_UNITS} characters, wildcards included; this one has {units}"
        ));
    }
    Ok(text)
}

fn check_length(text: &str, context: &str) -> Result<(), String> {
    checked_length(text.to_string(), 0, context).map(|_| ())
}

/// Excel ignores spaces around a value here, and only those: a tab, a newline
/// or a no-break space counts.
fn trim(text: &str) -> &str {
    text.trim_matches(' ')
}

/// An empty cell, or a text of spaces.
fn is_blank(content: &CellContent) -> bool {
    matches!(content, CellContent::Text(text) if trim(text).is_empty())
}

/// `*` and `?` are wildcards in a comparison, and `~` escapes them.
fn escape_wildcards(text: &str) -> String {
    let mut escaped = String::with_capacity(text.len());
    for c in text.chars() {
        if matches!(c, '*' | '?' | '~') {
            escaped.push('~');
        }
        escaped.push(c);
    }
    escaped
}

/// The value at the 15 significant digits Excel compares.
fn round_15(value: f64) -> f64 {
    format!("{value:.14e}")
        .parse()
        .ok()
        .filter(|rounded: &f64| rounded.is_finite()) // the largest numbers round to infinity
        .unwrap_or(value)
}

/// A number as a condition holds it: the scientific form for a very large or
/// small one, where the writer's own form has every digit, 301 for 1e300.
fn number_condition(value: f64) -> String {
    if value == 0.0 || (1e-5..1e15).contains(&value.abs()) {
        value.to_string()
    } else {
        let text = format!("{value:E}");
        if text.contains("E-") {
            text
        } else {
            text.replace('E', "E+")
        }
    }
}

/// One character without its case, as Excel folds it: upper case first, so
/// that both small sigmas are one letter. A letter whose case change has more
/// than one character keeps its form, and so do the letters that Excel keeps
/// apart from the one their upper case belongs to.
fn fold_char(c: char) -> char {
    fn single(mut chars: impl Iterator<Item = char>) -> Option<char> {
        let first = chars.next()?;
        chars.next().is_none().then_some(first)
    }
    if c.is_ascii() {
        return c.to_ascii_lowercase();
    }
    match c {
        'ı' | 'ſ' | 'µ' | 'ϐ' | 'ϑ' | 'ϕ' | 'ϖ' | 'ϰ' | 'ϱ' | 'ẛ' => return c,
        // Excel holds the zero-width joiner and the soft hyphen for one character.
        '\u{200d}' => return '\u{ad}',
        _ => {}
    }
    let upper = single(c.to_uppercase()).unwrap_or(c);
    single(upper.to_lowercase()).unwrap_or(c)
}

/// How a comparison (`!=`, `containing`, ...) sees a text: without case.
fn fold_case(text: &str) -> String {
    text.chars().map(fold_char).collect()
}

/// How a list and `==` see a shown text: without case, with composed and
/// decomposed letters equal, and with a ligature equal to its letters.
fn fold_shown(text: &str) -> String {
    let text = trim(text);
    if text.is_ascii() {
        return text.to_ascii_lowercase();
    }
    let mut folded = String::with_capacity(text.len());
    for c in text.nfc() {
        match fold_char(c) {
            '\u{ad}' => {}
            'ß' => folded.push_str("ss"),
            'æ' => folded.push_str("ae"),
            'œ' => folded.push_str("oe"),
            'þ' => folded.push_str("th"),
            'ĳ' => folded.push_str("ij"),
            'ǆ' => folded.push_str("dž"),
            'ǉ' => folded.push_str("lj"),
            'ǌ' => folded.push_str("nj"),
            'ǳ' => folded.push_str("dz"),
            'ﬁ' => folded.push_str("fi"),
            'ﬂ' => folded.push_str("fl"),
            'ﬀ' => folded.push_str("ff"),
            'ﬃ' => folded.push_str("ffi"),
            'ﬄ' => folded.push_str("ffl"),
            c => folded.push(c),
        }
    }
    folded
}

/// The text Excel shows for a value in a cell without a number format of the
/// caller's.
fn shown_unformatted(content: &CellContent) -> Cow<'_, str> {
    match content {
        CellContent::Text(text) => Cow::Borrowed(text),
        CellContent::Bool(true) => Cow::Borrowed("TRUE"),
        CellContent::Bool(false) => Cow::Borrowed("FALSE"),
        CellContent::Number(value) => Cow::Owned(general_text(*value)),
        // The two below follow `DATE_NUM_FORMAT` and `DATETIME_NUM_FORMAT`.
        CellContent::Date(serial) => Cow::Owned(date_text(serial.floor())),
        CellContent::DateTime(serial) => {
            // Excel rounds to a second by adding half of one to the serial
            // number itself: right for 2,000 of 2,000 datetimes at half a
            // second, where every other order of the steps got some wrong.
            let rounded = serial + 0.5 / 86_400.0;
            let day = rounded.floor();
            let rest = ((rounded - day) * 86_400.0) as u32;
            Cow::Owned(format!(
                "{} {:02}:{:02}:{:02}",
                date_text(day),
                rest / 3600,
                rest / 60 % 60,
                rest % 60
            ))
        }
    }
}

/// The date of an Excel serial number as `yyyy-mm-dd`.
fn date_text(serial: f64) -> String {
    /// 1970-01-01 as an Excel serial number.
    const UNIX_EPOCH_SERIAL: i64 = 25_569;
    NaiveDate::from_unix_days(serial as i64 - UNIX_EPOCH_SERIAL)
        .map(NaiveDate::iso)
        .unwrap_or_default()
}

/// A number as the `General` format shows it, in at most 11 characters beside
/// the minus sign.
fn general_text(value: f64) -> String {
    if value == 0.0 {
        return "0".to_string();
    }
    let sign = if value < 0.0 { "-" } else { "" };
    let (digits, exponent) = significant_digits(value.abs());
    let text = if exponent >= 11 {
        scientific(&digits, exponent)
    } else if exponent >= 0 {
        // What the digits before the point and the point leave for decimals.
        let fixed = fixed(&digits, exponent, (9 - exponent).max(0));
        if fixed.len() > 11 && !fixed.contains('.') {
            "1E+11".to_string() // 99999999999.5 rounds up to twelve digits
        } else {
            fixed
        }
    } else {
        let decimals = digits.trim_end_matches('0').len() as i32 - exponent - 1;
        if exponent >= -4 || decimals <= 9 {
            fixed(&digits, exponent, 9)
        } else {
            scientific(&digits, exponent)
        }
    };
    format!("{sign}{text}")
}

/// The 15 significant digits of a positive number and the exponent of the
/// first one.
fn significant_digits(value: f64) -> (String, i32) {
    let text = format!("{value:.14e}");
    let (mantissa, exponent) = text.split_once('e').unwrap_or((&text, "0"));
    (mantissa.replace('.', ""), exponent.parse().unwrap_or(0))
}

/// `digits` rounded half up to the first `keep` of them, and whether that
/// carried into one more digit in front.
fn round_digits(digits: &str, keep: usize) -> (String, bool) {
    let mut kept: Vec<u8> = digits.bytes().take(keep).collect();
    if digits.as_bytes().get(keep).is_some_and(|&d| d >= b'5') {
        let mut carry = true;
        for digit in kept.iter_mut().rev() {
            if *digit == b'9' {
                *digit = b'0';
            } else {
                *digit += 1;
                carry = false;
                break;
            }
        }
        if carry {
            kept.insert(0, b'1');
        }
        return (String::from_utf8_lossy(&kept).into_owned(), carry);
    }
    (String::from_utf8_lossy(&kept).into_owned(), false)
}

/// `digits` with the first one at 10^`exponent`, to `places` decimals.
fn fixed(digits: &str, exponent: i32, places: i32) -> String {
    let keep = usize::try_from(exponent + 1 + places).unwrap_or(0);
    let (mut kept, carried) = round_digits(digits, keep);
    // Digits before the point; zero or less for a number below 1.
    let whole = exponent + 1 + i32::from(carried);
    if whole <= 0 {
        kept.insert_str(0, &"0".repeat((1 - whole) as usize));
    }
    let point = whole.max(1) as usize;
    let (left, right) = kept.split_at(point);
    let right = right.trim_end_matches('0');
    if right.is_empty() {
        left.to_string()
    } else {
        format!("{left}.{right}")
    }
}

/// `digits` in scientific form, in at most 11 characters.
fn scientific(digits: &str, exponent: i32) -> String {
    let exponent_len = if exponent.abs() >= 100 { 3 } else { 2 };
    let (kept, carried) = round_digits(digits, 8 - exponent_len);
    let exponent = exponent + i32::from(carried);
    let (left, right) = kept.split_at(1);
    let right = right.trim_end_matches('0');
    let point = if right.is_empty() { "" } else { "." };
    let sign = if exponent < 0 { '-' } else { '+' };
    format!("{left}{point}{right}E{sign}{:02}", exponent.abs())
}

/// The sections of a number format, separated by `;`, reduced to what they
/// show: a quoted or escaped character other than a space becomes `"`, and
/// colours, conditions, padding and fills go.
fn format_sections(format: &str) -> Vec<String> {
    let mut sections = Vec::new();
    let mut section = String::new();
    let mut chars = format.chars();
    while let Some(c) = chars.next() {
        match c {
            ';' => sections.push(std::mem::take(&mut section)),
            '"' => {
                let quoted = chars.by_ref().take_while(|&q| q != '"');
                section.extend(quoted.map(|q| if q == ' ' { ' ' } else { '"' }));
            }
            '\\' => section.extend(chars.next().map(|q| if q == ' ' { ' ' } else { '"' })),
            '_' | '*' => {
                chars.next();
            }
            '[' => {
                let _ = chars.by_ref().find(|&b| b == ']');
            }
            _ => section.push(c),
        }
    }
    sections.push(section);
    sections
}

/// Whether every value formatted by this section shows at least one character.
/// `#` alone shows nothing for zero, and an empty section nothing at all.
fn section_shows_something(section: &str) -> bool {
    section
        .chars()
        .any(|c| !matches!(c, '#' | ',' | '.' | '?' | ' '))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Read off Excel 16.0: the text of an unformatted cell.
    #[test]
    fn a_number_shows_as_excel_shows_it() {
        for (value, text) in [
            (5.0, "5"),
            (5.0000000001, "5"),
            (0.1 + 0.2, "0.3"),
            (1.0 / 3.0, "0.333333333"),
            (2.0 / 3.0, "0.666666667"),
            (1e10, "10000000000"),
            (99_999_999_999.5, "1E+11"),
            (1e11, "1E+11"),
            (123_456_789_012.0, "1.23457E+11"),
            (12_345.678901234, "12345.6789"),
            (-1_234_567.891234, "-1234567.891"),
            (0.0001, "0.0001"),
            (0.00001, "0.00001"),
            (0.00001234, "0.00001234"),
            (0.00012345678, "0.000123457"),
            (1e-10, "1E-10"),
            (1e20, "1E+20"),
            (1e100, "1E+100"),
            (0.0, "0"),
        ] {
            assert_eq!(general_text(value), text, "{value:e}");
        }
    }

    #[test]
    fn a_datetime_shows_whole_seconds() {
        let at = |seconds: f64| {
            shown_unformatted(&CellContent::DateTime(46_023.0 + seconds / 86_400.0)).into_owned()
        };
        assert_eq!(at(45_015.0), "2026-01-01 12:30:15");
        assert_eq!(at(45_015.4), "2026-01-01 12:30:15");
        assert_eq!(at(45_015.6), "2026-01-01 12:30:16");
        assert_eq!(at(86_399.9), "2026-01-02 00:00:00");
        assert_eq!(at(0.0), "2026-01-01 00:00:00");
    }

    #[test]
    fn a_format_that_can_show_nothing_is_recognised() {
        let hides = |format| {
            format_sections(format)
                .iter()
                .any(|s| !section_shows_something(s))
        };
        for format in [
            ";;;", "0;-0;;@", "#", "#,###", "0;", "\" \"", "[Red]#", "_(#",
        ] {
            assert!(hides(format), "{format}");
        }
        for format in [
            "0",
            "#,##0.00",
            "General",
            "yyyy-mm-dd",
            "0;(0);\"-\"",
            "0%;\\-0%",
            "@",
        ] {
            assert!(!hides(format), "{format}");
        }
    }

    #[test]
    fn a_list_folds_more_than_a_comparison() {
        for sharp in ["Straße", "STRAẞE"] {
            assert_eq!(fold_shown(sharp), fold_shown("STRASSE"));
        }
        assert_ne!(fold_case("straße"), fold_case("strasse"));
        assert_eq!(fold_shown("e\u{301}"), fold_shown("É"));
        assert_ne!(fold_case("e\u{301}"), fold_case("é"));
        for fold in [fold_case, fold_shown] {
            assert_eq!(fold("ς"), fold("Σ"));
            assert_ne!(fold("ı"), fold("i"));
            assert_ne!(fold("zürich"), fold("zurich"));
        }
    }
}
