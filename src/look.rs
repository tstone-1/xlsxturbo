//! The look of a whole workbook: its theme and its default font.
//!
//! Every cell format starts from [`WorkbookLook::base`], so that headers, dates
//! and formatted columns carry the default font like the cells without a format.

use crate::write::CellContent;
use rust_xlsxwriter::{cell_autofit_width, FontScheme, Format, Workbook};

/// The measured font sizes, in the order of the arrays in [`FONT_METRICS`].
const SIZES: [f64; 9] = [8.0, 9.0, 10.0, 11.0, 12.0, 14.0, 16.0, 18.0, 20.0];

/// Per font: the width of its widest digit and the height of an empty row, in
/// pixels at 96 dpi, for each of [`SIZES`]. Read from Excel 16.0 on 2026-12-26.
///
/// Excel derives the default column width from the digit width and works out the
/// row height itself. The writer needs both to place pictures, charts and text
/// boxes, whose corners are stored as a cell plus an offset.
#[rustfmt::skip]
const FONT_METRICS: &[(&str, [u32; 9], [u32; 9])] = &[
    ("Aptos", [6, 6, 7, 8, 9, 10, 11, 13, 14], [15, 16, 18, 20, 21, 25, 28, 32, 35]),
    ("Aptos Display", [6, 6, 7, 8, 8, 10, 11, 13, 14], [15, 16, 18, 20, 21, 25, 28, 32, 35]),
    ("Aptos Narrow", [6, 6, 7, 7, 8, 10, 11, 12, 14], [15, 16, 18, 20, 21, 25, 28, 32, 35]),
    ("Arial", [6, 7, 7, 8, 9, 11, 12, 13, 15], [15, 16, 17, 19, 20, 24, 27, 31, 34]),
    ("Arial Narrow", [5, 5, 6, 7, 7, 9, 10, 11, 12], [17, 18, 17, 22, 21, 24, 27, 31, 34]),
    ("Book Antiqua", [6, 6, 7, 8, 8, 10, 11, 12, 14], [17, 18, 18, 22, 21, 25, 28, 31, 35]),
    ("Calibri", [6, 6, 7, 7, 8, 10, 11, 12, 14], [15, 16, 17, 20, 21, 25, 28, 31, 35]),
    ("Calibri Light", [6, 6, 7, 8, 8, 10, 11, 12, 14], [15, 16, 17, 20, 21, 25, 28, 31, 35]),
    ("Cambria", [6, 7, 7, 8, 9, 11, 12, 13, 15], [14, 16, 17, 19, 21, 24, 27, 30, 34]),
    ("Candara", [6, 7, 7, 8, 9, 10, 12, 13, 15], [15, 16, 17, 20, 21, 25, 28, 31, 35]),
    ("Cascadia Mono", [6, 7, 8, 9, 9, 11, 12, 14, 16], [17, 18, 19, 22, 23, 28, 31, 35, 38]),
    ("Century Gothic", [6, 7, 7, 8, 9, 11, 12, 13, 15], [18, 19, 18, 22, 23, 24, 26, 32, 35]),
    ("Consolas", [6, 7, 7, 8, 9, 10, 12, 13, 15], [15, 16, 17, 20, 21, 25, 27, 31, 35]),
    ("Constantia", [6, 7, 7, 8, 9, 10, 11, 13, 15], [15, 16, 17, 20, 21, 25, 28, 31, 35]),
    ("Corbel", [6, 6, 7, 8, 8, 10, 11, 13, 14], [15, 16, 17, 20, 21, 25, 28, 31, 35]),
    ("Courier New", [7, 7, 8, 9, 10, 11, 13, 14, 16], [15, 16, 18, 20, 21, 25, 28, 32, 35]),
    ("Franklin Gothic Book", [6, 7, 8, 9, 9, 11, 12, 14, 16], [17, 17, 18, 21, 22, 26, 28, 32, 36]),
    ("Garamond", [5, 6, 6, 7, 8, 9, 10, 11, 13], [15, 16, 17, 20, 21, 25, 28, 31, 35]),
    ("Georgia", [8, 8, 9, 9, 10, 12, 13, 15, 17], [15, 16, 17, 19, 20, 24, 27, 31, 34]),
    ("Lucida Console", [7, 7, 8, 9, 10, 11, 13, 14, 16], [14, 16, 17, 19, 20, 24, 26, 30, 34]),
    ("MS Gothic", [6, 6, 7, 8, 8, 10, 11, 12, 14], [14, 15, 16, 18, 19, 23, 25, 28, 32]),
    ("Microsoft YaHei", [6, 7, 8, 9, 9, 11, 12, 14, 16], [18, 19, 22, 22, 23, 27, 30, 33, 37]),
    ("Palatino Linotype", [6, 6, 7, 8, 8, 10, 11, 12, 14], [18, 19, 20, 22, 24, 28, 30, 34, 38]),
    ("Segoe UI", [6, 6, 7, 8, 9, 10, 11, 13, 15], [14, 16, 19, 22, 23, 27, 34, 35, 41]),
    ("SimSun", [6, 6, 7, 8, 8, 10, 11, 12, 14], [14, 15, 16, 18, 19, 25, 27, 30, 34]),
    ("Tahoma", [6, 7, 7, 8, 9, 10, 11, 13, 15], [14, 15, 17, 19, 20, 24, 26, 30, 34]),
    ("Times New Roman", [6, 6, 6, 7, 8, 9, 11, 12, 14], [15, 16, 17, 20, 21, 25, 27, 31, 35]),
    ("Trebuchet MS", [6, 6, 7, 8, 8, 10, 11, 13, 14], [18, 20, 20, 22, 24, 25, 28, 31, 37]),
    ("Verdana", [7, 8, 8, 10, 10, 12, 13, 15, 17], [14, 15, 17, 19, 20, 24, 26, 30, 33]),
    ("Yu Gothic", [6, 7, 7, 8, 9, 11, 12, 13, 15], [17, 21, 22, 25, 26, 32, 34, 40, 44]),
];

/// The font whose metrics stand in for one that was not measured.
const FALLBACK_FONT: &str = "Arial";

/// The writer's default font, that of every workbook without a look.
const WRITER_FONT: (&str, f64) = ("Calibri", 11.0);

/// The digit width of [`WRITER_FONT`], which the writer's text widths are for.
const WRITER_DIGIT: u32 = 7;

/// The digits and separators of `2026-01-01` and `2026-01-01 02:03:04` in the
/// writer's font: 7 pixels a digit and 6 a separator, which leaves room for the
/// fonts with wide separators. The writer itself measures the serial number
/// behind a date, which is shorter than the date Excel shows.
const DATE_PX: u32 = 8 * 7 + 2 * 6;
const DATETIME_PX: u32 = 14 * 7 + 5 * 6;

/// The room a filter button takes in a header cell, in pixels.
const FILTER_BUTTON_PX: u32 = 16;

/// A theme `theme` can name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Theme {
    /// Aptos Narrow 11 and the colours of Office since 2023.
    Office2023,
}

/// The `default_font` option; at least one of the two is given.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct DefaultFont {
    pub(crate) name: Option<String>,
    pub(crate) size: Option<f64>,
}

/// The theme and default font of a workbook, with the metrics that follow.
pub(crate) struct WorkbookLook {
    theme: Option<Theme>,
    /// Whether the default format has to be set at all.
    own_font: bool,
    base: Format,
    /// The digit width the writer calculates with, one of those it supports.
    digit_px: u32,
    row_px: u32,
    monospaced: bool,
}

impl WorkbookLook {
    pub(crate) fn new(theme: Option<Theme>, font: Option<&DefaultFont>) -> Self {
        let mut base = Format::new();
        let (mut name, mut size) = WRITER_FONT;
        if theme == Some(Theme::Office2023) {
            name = "Aptos Narrow";
            base = base.set_font_name(name).set_font_scheme(FontScheme::Body);
        }
        if let Some(font) = font {
            if let Some(own) = &font.name {
                // Setting a name takes the font out of the theme, as in Excel.
                base = base.set_font_name(own);
                name = own;
            }
            if let Some(own) = font.size {
                base = base.set_font_size(own);
                size = own;
            }
        }
        let (digit, row_px) = font_metrics(name, size);
        WorkbookLook {
            theme,
            own_font: font.is_some(),
            base,
            digit_px: supported_digit(digit),
            row_px,
            monospaced: is_monospaced(name),
        }
    }

    /// A workbook with this look and no sheet yet: the writer takes a default
    /// format only before the first one.
    pub(crate) fn start_workbook(&self) -> Result<Workbook, String> {
        let mut workbook = Workbook::new();
        if self.theme == Some(Theme::Office2023) {
            workbook
                .use_excel_2023_theme()
                .map_err(|e| format!("theme: {e}"))?;
        }
        if self.own_font {
            workbook
                .set_default_format(&self.base, self.row_px, default_column_px(self.digit_px))
                .map_err(|e| format!("default_font: {e}"))?;
        }
        Ok(workbook)
    }

    /// The format every cell format starts from.
    pub(crate) fn base(&self) -> &Format {
        &self.base
    }

    /// Whether the base differs from the writer's own default format, which the
    /// writer leaves out or uses in places instead of the workbook's.
    pub(crate) fn changes_font(&self) -> bool {
        self.base != Format::new()
    }

    /// The room a filter button takes in a header cell, in characters.
    pub(crate) fn filter_button_chars(&self) -> f64 {
        f64::from(FILTER_BUTTON_PX) / f64::from(self.digit_px)
    }

    /// Scale a width in the writer's font to this one.
    fn scaled(&self, px: u32) -> u32 {
        (px * self.digit_px).div_ceil(WRITER_DIGIT)
    }

    /// The width of a text in pixels, of its widest line when it has several.
    pub(crate) fn text_px(&self, text: &str) -> u32 {
        text.lines()
            .map(|line| {
                if self.monospaced {
                    // A CJK character takes two cells in a monospaced font.
                    let cells: u32 = line.chars().map(|c| 1 + u32::from(c >= '\u{1100}')).sum();
                    cells.min(1000) * self.digit_px
                } else {
                    self.scaled(cell_autofit_width(line) - cell_autofit_width(""))
                }
            })
            .max()
            .unwrap_or(0)
    }

    /// The width of a header text, with room for a filter button beside it.
    pub(crate) fn header_px(&self, text: &str, filter_button: bool) -> u32 {
        match self.text_px(text) {
            0 => 0,
            px => px + if filter_button { FILTER_BUTTON_PX } else { 0 },
        }
    }

    /// The width of a value as its cell shows it. A number counts with the
    /// digits it has: the separators and decimals of a number format do not.
    pub(crate) fn content_px(&self, content: &CellContent) -> u32 {
        match content {
            CellContent::Text(text) => self.text_px(text),
            CellContent::Number(number) => number.to_string().len() as u32 * self.digit_px,
            CellContent::Date(_) => self.fixed_px(DATE_PX, 10),
            CellContent::DateTime(_) => self.fixed_px(DATETIME_PX, 19),
            CellContent::Bool(value) => {
                let chars = if *value { 4 } else { 5 };
                let px = match (*value, self.own_font) {
                    // Excel's widths of TRUE and FALSE in Calibri 11.
                    (true, false) => 31,
                    (false, false) => 36,
                    // Capitals are wider beside the digits in Arial and in
                    // Times New Roman, and Excel shows `####` for a cut value.
                    (true, true) => 39,
                    (false, true) => 45,
                };
                self.fixed_px(px, chars)
            }
        }
    }

    fn fixed_px(&self, px: u32, chars: u32) -> u32 {
        if self.monospaced {
            chars * self.digit_px
        } else {
            self.scaled(px)
        }
    }

    /// The column width that fits a content of `px` pixels, or `None` for a
    /// column without content, which keeps the default width.
    pub(crate) fn column_px(&self, px: u32) -> Option<u32> {
        // Excel's own margin: 7 pixels up to a digit width of 8, then 9, then 11.
        (px > 0).then(|| px + 2 * self.digit_px.div_ceil(4) + 3)
    }
}

/// The digit width and row height of a font in pixels.
///
/// A size between two measured ones is interpolated, a size outside them
/// scaled from the nearest.
fn font_metrics(name: &str, size: f64) -> (u32, u32) {
    let find = |wanted: &str| {
        FONT_METRICS
            .iter()
            .find(|(font, ..)| font.eq_ignore_ascii_case(wanted))
    };
    let Some((_, digits, rows)) = find(name.trim()).or_else(|| find(FALLBACK_FONT)) else {
        return (WRITER_DIGIT, 20);
    };
    let at = |values: &[u32; 9]| {
        let value = |index: usize| f64::from(values[index]);
        let above = SIZES.partition_point(|&s| s < size);
        let px = match above {
            0 => value(0) * size / SIZES[0],
            9 => value(8) * size / SIZES[8],
            _ => {
                let (low, high) = (SIZES[above - 1], SIZES[above]);
                let part = (size - low) / (high - low);
                value(above - 1) + part * (value(above) - value(above - 1))
            }
        };
        // Safe: a size is at most 409, so this is a small positive number.
        px.round().max(1.0) as u32
    };
    (at(digits), at(rows))
}

/// The nearest digit width the writer takes. It has no default column width
/// for a digit below 6 pixels or above 15 (Courier New 20).
fn supported_digit(digit: u32) -> u32 {
    digit.clamp(6, 15)
}

/// Excel's default column width for a supported digit width: eight digits and
/// the margin, rounded up to a multiple of eight.
fn default_column_px(digit: u32) -> u32 {
    match digit {
        13.. => (8 * digit + 9).next_multiple_of(8),
        9..=12 => (8 * digit + 7).next_multiple_of(8),
        _ => (8 * digit + 5).next_multiple_of(8),
    }
}

/// Whether every character of a font is as wide as a digit.
fn is_monospaced(name: &str) -> bool {
    let name = name.trim().to_lowercase();
    ["ms gothic", "simsun"].contains(&name.as_str())
        || name.split(' ').any(|word| {
            [
                "mono", "courier", "console", "consolas", "code", "menlo", "monaco",
            ]
            .contains(&word)
        })
}

#[cfg(test)]
mod tests {
    use super::{
        default_column_px, font_metrics, supported_digit, DefaultFont, Theme, WorkbookLook,
    };

    fn font(name: &str, size: f64) -> DefaultFont {
        DefaultFont {
            name: Some(name.to_string()),
            size: Some(size),
        }
    }

    #[test]
    fn metrics_come_from_the_table_and_are_estimated_beside_it() {
        assert_eq!(font_metrics("Arial", 11.0), (8, 19));
        assert_eq!(font_metrics(" aptos NARROW ", 11.0), (7, 20));
        // Halfway between the sizes 12 (9, 20) and 14 (11, 24).
        assert_eq!(font_metrics("Arial", 13.0), (10, 22));
        assert_eq!(font_metrics("Arial", 4.0), (3, 8));
        assert_eq!(font_metrics("Arial", 40.0), (30, 68));
        assert_eq!(
            font_metrics("No Such Font", 11.0),
            font_metrics("Arial", 11.0)
        );
    }

    /// The writer refuses any other default column width.
    #[test]
    fn every_size_gives_a_look_the_writer_accepts() {
        for size in 1..=409 {
            for name in ["Calibri", "Arial Narrow", "Verdana", "No Such Font"] {
                for theme in [None, Some(Theme::Office2023)] {
                    let look = WorkbookLook::new(theme, Some(&font(name, f64::from(size))));
                    assert!(look.start_workbook().is_ok(), "{name} {size}");
                }
            }
        }
    }

    #[test]
    fn default_column_widths_are_those_excel_shows() {
        let excel = [
            (6, 56),
            (7, 64),
            (8, 72),
            (9, 80),
            (10, 88),
            (11, 96),
            (12, 104),
            (13, 120),
            (14, 128),
            (15, 136),
        ];
        for (digit, px) in excel {
            assert_eq!(supported_digit(digit), digit);
            assert_eq!(default_column_px(digit), px);
        }
        assert_eq!([0, 5, 16, 17].map(supported_digit), [6, 6, 15, 15]);
    }

    #[test]
    fn widths_scale_with_the_font_and_count_characters_in_a_monospaced_one() {
        let writer = WorkbookLook::new(None, None);
        let arial = WorkbookLook::new(None, Some(&font("Arial", 11.0)));
        let courier = WorkbookLook::new(None, Some(&font("Courier New", 10.0)));
        assert_eq!(writer.text_px("1234567890"), 70);
        assert_eq!(arial.text_px("1234567890"), 80);
        assert_eq!(courier.text_px("illicit"), 7 * 8);
        assert_eq!(courier.text_px("\u{4e2d}a"), 3 * 8);
        assert_eq!(writer.text_px("a\n1234567890\nb"), 70);
        assert_eq!(writer.column_px(0), None);
        assert_eq!(writer.column_px(70), Some(77));
    }
}
