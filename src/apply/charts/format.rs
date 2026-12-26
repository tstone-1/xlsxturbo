//! Sub-shapes shared by several chart option dicts: a font, a line, a fill,
//! and the line-plus-fill "format" that most chart elements take.
//!
//! Each shape is parsed in one place, so `series['line']`, `x_axis['line']`
//! and `chart_area['border']` accept exactly the same dict and refuse the same
//! mistakes with the same words.

use crate::parse::{parse_color_enum, WithOptionContext};
use crate::types::{pytype_name, OptionMap};
use pyo3::prelude::*;
use rust_xlsxwriter::{
    ChartFont, ChartFormat, ChartLayout, ChartLine, ChartLineDashType, ChartSolidFill,
};
use std::collections::HashMap;

/// Match `value` (case-insensitively) against `options`, or explain what is valid.
///
/// The message has the shape the chart type and legend position parsers have
/// used since before this file existed: `Unknown <what> '<value>'. Valid: ...`.
pub(super) fn parse_enum<T: Copy>(
    value: &str,
    options: &[(&str, T)],
    what: &str,
) -> Result<T, String> {
    let lower = value.to_lowercase();
    options
        .iter()
        .find(|(name, _)| *name == lower)
        .map(|(_, v)| *v)
        .ok_or_else(|| {
            let names: Vec<&str> = options.iter().map(|(name, _)| *name).collect();
            format!("Unknown {} '{}'. Valid: {}", what, value, names.join(", "))
        })
}

/// Read an optional string key and map it through [`parse_enum`].
pub(super) fn enum_field<T: Copy>(
    view: &OptionMap<'_, '_>,
    key: &str,
    options: &[(&str, T)],
    what: &str,
) -> Result<Option<T>, String> {
    view.string(key)?
        .map(|s| parse_enum(&s, options, what).in_field(view.context(), key))
        .transpose()
}

/// Read an optional integer key that must lie in `min..=max`.
pub(super) fn int_in_range(
    view: &OptionMap<'_, '_>,
    key: &str,
    min: i64,
    max: i64,
) -> Result<Option<i64>, String> {
    let value = view.i64(key)?;
    if let Some(v) = value.filter(|v| !(min..=max).contains(v)) {
        return Err(format!(
            "{}: '{}' must be in the range {}-{}, got {}",
            view.context(),
            key,
            min,
            max,
            v
        ));
    }
    Ok(value)
}

/// Read an optional colour string (`'#RRGGBB'` or a named colour).
pub(super) fn color_field(
    view: &OptionMap<'_, '_>,
    key: &str,
) -> Result<Option<rust_xlsxwriter::Color>, String> {
    view.string(key)?
        .map(|s| parse_color_enum(&s).in_field(view.context(), key))
        .transpose()
}

/// True when `key` is present with a value other than `None`.
pub(super) fn is_set(view: &OptionMap<'_, '_>, key: &str) -> bool {
    view.get(key).is_some_and(|v| !v.bind(view.py()).is_none())
}

/// Refuse two keys that say the same thing in one dict.
pub(super) fn refuse_both(view: &OptionMap<'_, '_>, a: &str, b: &str) -> Result<(), String> {
    if is_set(view, a) && is_set(view, b) {
        return Err(format!(
            "{}: '{}' and '{}' are aliases; give only one of them",
            view.context(),
            a,
            b
        ));
    }
    Ok(())
}

/// The context string for a nested dict under `key`.
pub(super) fn sub_context(view: &OptionMap<'_, '_>, key: &str) -> String {
    format!("{}: '{}'", view.context(), key)
}

const FONT_KEYS: &[&str] = &[
    "name",
    "size",
    "bold",
    "italic",
    "underline",
    "strikethrough",
    "color",
    "rotation",
];

/// Parse a chart font dict.
///
/// The key names are the textbox font's (`name`, `size`, `bold`, `italic`,
/// `underline`, `color`) plus `strikethrough` and `rotation`. One difference
/// in meaning: `bold: False` writes `b="0"`, because chart and axis titles are
/// bold by default and `False` is the only way to turn that off.
pub(super) fn parse_font(
    py: Python<'_>,
    map: &HashMap<String, Py<PyAny>>,
    context: String,
) -> Result<ChartFont, String> {
    let view = OptionMap::new(py, map, context);
    view.reject_unknown(FONT_KEYS)?;

    let mut font = ChartFont::new();
    if let Some(name) = view.string("name")? {
        font.set_name(name);
    }
    if let Some(size) = view.finite_f64("size")? {
        // DrawingML stores the size in hundredths of a point, 100-400000.
        if !(1.0..=4000.0).contains(&size) {
            return Err(format!(
                "{}: 'size' must be in the range 1-4000, got {}",
                view.context(),
                size
            ));
        }
        font.set_size(size);
    }
    match view.bool("bold")? {
        Some(true) => {
            font.set_bold();
        }
        Some(false) => {
            font.unset_bold();
        }
        None => {}
    }
    if view.bool("italic")?.unwrap_or(false) {
        font.set_italic();
    }
    if view.bool("underline")?.unwrap_or(false) {
        font.set_underline();
    }
    if view.bool("strikethrough")?.unwrap_or(false) {
        font.set_strikethrough();
    }
    if let Some(color) = color_field(&view, "color")? {
        font.set_color(color);
    }
    if let Some(rotation) = view.i64("rotation")? {
        // rust_xlsxwriter prints a warning on stderr and drops anything else.
        if !((-90..=90).contains(&rotation) || rotation == 270 || rotation == 271) {
            return Err(format!(
                "{}: 'rotation' must be in the range -90-90, or 270 or 271 for stacked text, got {}",
                view.context(),
                rotation
            ));
        }
        font.set_rotation(rotation as i16);
    }
    Ok(font)
}

/// Read an optional font dict under `key`.
pub(super) fn font_field(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<ChartFont>, String> {
    view.dict(key)?
        .map(|map| parse_font(view.py(), &map, sub_context(view, key)))
        .transpose()
}

const LINE_KEYS: &[&str] = &["color", "width", "dash_type", "transparency", "none"];

const DASH_TYPES: &[(&str, ChartLineDashType)] = &[
    ("solid", ChartLineDashType::Solid),
    ("round_dot", ChartLineDashType::RoundDot),
    ("square_dot", ChartLineDashType::SquareDot),
    ("dash", ChartLineDashType::Dash),
    ("dash_dot", ChartLineDashType::DashDot),
    ("long_dash", ChartLineDashType::LongDash),
    ("long_dash_dot", ChartLineDashType::LongDashDot),
    ("long_dash_dot_dot", ChartLineDashType::LongDashDotDot),
];

/// A parsed line dict: either "no line at all" or a line with properties.
pub(super) enum LineSpec {
    None,
    Line(ChartLine),
}

/// Refuse `none: True` beside any other key of the same dict.
fn refuse_none_with_others(view: &OptionMap<'_, '_>, keys: &[&str]) -> Result<bool, String> {
    if !view.bool("none")?.unwrap_or(false) {
        return Ok(false);
    }
    let others: Vec<String> = keys
        .iter()
        .filter(|k| **k != "none" && is_set(view, k))
        .map(|k| format!("'{}'", k))
        .collect();
    if !others.is_empty() {
        return Err(format!(
            "{}: 'none' turns the element off and cannot be combined with {}",
            view.context(),
            others.join(", ")
        ));
    }
    Ok(true)
}

/// Parse a line (or border) dict.
pub(super) fn parse_line(
    py: Python<'_>,
    map: &HashMap<String, Py<PyAny>>,
    context: String,
) -> Result<LineSpec, String> {
    let view = OptionMap::new(py, map, context);
    view.reject_unknown(LINE_KEYS)?;
    if refuse_none_with_others(&view, LINE_KEYS)? {
        return Ok(LineSpec::None);
    }

    let mut line = ChartLine::new();
    let color = color_field(&view, "color")?;
    if let Some(color) = color {
        line.set_color(color);
    }
    if let Some(width) = view.non_negative_f64("width")? {
        // rust_xlsxwriter drops a wider line without a word; 1584 pt is Excel's maximum.
        if width > 1584.0 {
            return Err(format!(
                "{}: 'width' must be at most 1584 points, got {}",
                view.context(),
                width
            ));
        }
        line.set_width(width);
    }
    if let Some(dash) = enum_field(&view, "dash_type", DASH_TYPES, "dash type")? {
        line.set_dash_type(dash);
    }
    if let Some(t) = int_in_range(&view, "transparency", 0, 100)? {
        if t > 0 && color.is_none() {
            crate::errors::runtime_warning(
                view.py(),
                format!("{}: line transparency is ignored with automatic color. Set 'color' to apply it", view.context()),
            )?;
        }
        line.set_transparency(t as u8);
    }
    Ok(LineSpec::Line(line))
}

/// Read an optional line dict under `key` as a plain [`ChartLine`], for the
/// call sites that take a line rather than a format (gridlines). `none` is
/// refused there with `instead`, which names the key that hides the element.
pub(super) fn plain_line_field(
    view: &OptionMap<'_, '_>,
    key: &str,
    instead: &str,
) -> Result<Option<ChartLine>, String> {
    let Some(map) = view.dict(key)? else {
        return Ok(None);
    };
    match parse_line(view.py(), &map, sub_context(view, key))? {
        LineSpec::Line(line) => Ok(Some(line)),
        LineSpec::None => Err(format!(
            "{}: 'none' is not accepted here; use {} instead",
            sub_context(view, key),
            instead
        )),
    }
}

const FILL_KEYS: &[&str] = &["color", "transparency", "none"];

enum FillSpec {
    None,
    Solid(ChartSolidFill),
}

fn parse_fill(
    py: Python<'_>,
    map: &HashMap<String, Py<PyAny>>,
    context: String,
) -> Result<FillSpec, String> {
    let view = OptionMap::new(py, map, context);
    view.reject_unknown(FILL_KEYS)?;
    if refuse_none_with_others(&view, FILL_KEYS)? {
        return Ok(FillSpec::None);
    }
    let color = color_field(&view, "color")?;
    let transparency = int_in_range(&view, "transparency", 0, 100)?;
    let Some(color) = color else {
        return Err(format!(
            "{}: a fill needs 'color' (or 'none': True)",
            view.context()
        ));
    };
    let mut fill = ChartSolidFill::new();
    fill.set_color(color);
    if let Some(t) = transparency {
        fill.set_transparency(t as u8);
    }
    Ok(FillSpec::Solid(fill))
}

/// Build the format of a chart element from its `line`/`border` and `fill`
/// keys. `line` and `border` are the same thing under the two names Excel
/// uses (a line series has a line, a column has a border); giving both is
/// refused. Which of the three keys an element accepts is decided by its own
/// allowed-key list, checked before this runs.
///
/// Returns `None` when none of the keys is set, so an element without them
/// keeps the writer's default formatting and its XML is unchanged.
pub(super) fn format_field(view: &OptionMap<'_, '_>) -> Result<Option<ChartFormat>, String> {
    refuse_both(view, "line", "border")?;
    let line_key = if is_set(view, "border") {
        "border"
    } else {
        "line"
    };
    let line = view
        .dict(line_key)?
        .map(|map| parse_line(view.py(), &map, sub_context(view, line_key)))
        .transpose()?;
    let fill = view
        .dict("fill")?
        .map(|map| parse_fill(view.py(), &map, sub_context(view, "fill")))
        .transpose()?;
    if line.is_none() && fill.is_none() {
        return Ok(None);
    }
    let mut format = ChartFormat::new();
    match line {
        Some(LineSpec::None) => {
            format.set_no_line();
        }
        Some(LineSpec::Line(l)) => {
            format.set_line(&l);
        }
        None => {}
    }
    match fill {
        Some(FillSpec::None) => {
            format.set_no_fill();
        }
        Some(FillSpec::Solid(f)) => {
            format.set_solid_fill(&f);
        }
        None => {}
    }
    Ok(Some(format))
}

/// A format given as its own dict under `key` (`chart_area`, `plot_area`,
/// the items of `points`), with `allowed` keys.
pub(super) fn format_dict(
    py: Python<'_>,
    map: &HashMap<String, Py<PyAny>>,
    context: String,
    allowed: &[&str],
) -> Result<ChartFormat, String> {
    let view = OptionMap::new(py, map, context);
    view.reject_unknown(allowed)?;
    Ok(format_field(&view)?.unwrap_or_default())
}

/// Read an optional manual position under `key`: `x` and `y`, and `width` and
/// `height` where the element has a size of its own (`sized`). All are
/// fractions of the chart. The writer only prints a message on stderr for a
/// value outside 0-1 and drops the pair.
pub(super) fn layout_field(
    view: &OptionMap<'_, '_>,
    key: &str,
    sized: bool,
) -> Result<Option<ChartLayout>, String> {
    let Some(map) = view.dict(key)? else {
        return Ok(None);
    };
    let layout = OptionMap::new(view.py(), &map, sub_context(view, key));
    let allowed: &[&str] = if sized {
        &["x", "y", "width", "height"]
    } else {
        &["x", "y"]
    };
    layout.reject_unknown(allowed)?;
    let fraction = |name: &str| -> Result<Option<f64>, String> {
        let value = layout.finite_f64(name)?;
        let is_size = matches!(name, "width" | "height");
        if let Some(v) = value.filter(|v| !(0.0..=1.0).contains(v) || (is_size && *v == 0.0)) {
            return Err(format!(
                "{}: '{}' is a fraction of the chart and must be {} 0 and at most 1, got {}",
                layout.context(),
                name,
                if is_size { "greater than" } else { "at least" },
                v
            ));
        }
        Ok(value)
    };
    let (Some(x), Some(y)) = (fraction("x")?, fraction("y")?) else {
        return Err(format!("{}: requires both 'x' and 'y'", layout.context()));
    };
    let mut result = ChartLayout::new().set_offset(x, y);
    if sized {
        match (fraction("width")?, fraction("height")?) {
            (Some(width), Some(height)) => {
                // Excel places the element itself when it would not fit. The
                // tolerance is for sums such as 0.7 + 0.3 in floating point.
                for (from, from_key, size, size_key) in
                    [(x, "x", width, "width"), (y, "y", height, "height")]
                {
                    if from + size > 1.0 + 1e-9 {
                        return Err(format!(
                            "{}: '{}' + '{}' must be at most 1, or the element runs past the \
                             edge of the chart, got {} + {}",
                            layout.context(),
                            from_key,
                            size_key,
                            from,
                            size
                        ));
                    }
                }
                result = result.set_dimensions(width, height);
            }
            (None, None) => {}
            _ => {
                return Err(format!(
                    "{}: 'width' and 'height' must be given together",
                    layout.context()
                ))
            }
        }
    }
    Ok(Some(result))
}

/// A value that may be a bool or a dict (`high_low_lines`, `drop_lines`,
/// `up_down_bars`). `Ok(None)` when absent or `None`.
pub(super) enum BoolOrDict {
    Bool(bool),
    Dict(HashMap<String, Py<PyAny>>),
}

pub(super) fn bool_or_dict(
    view: &OptionMap<'_, '_>,
    key: &str,
) -> Result<Option<BoolOrDict>, String> {
    let Some(obj) = view.get(key) else {
        return Ok(None);
    };
    let bound = obj.bind(view.py());
    if bound.is_none() {
        return Ok(None);
    }
    if bound.is_instance_of::<pyo3::types::PyBool>() {
        return Ok(view.bool(key)?.map(BoolOrDict::Bool));
    }
    if bound.cast::<pyo3::types::PyDict>().is_ok() {
        return Ok(view.dict(key)?.map(BoolOrDict::Dict));
    }
    Err(format!(
        "{}: '{}' must be a bool or a dict, got {}",
        view.context(),
        key,
        pytype_name(bound)
    ))
}

#[cfg(test)]
mod tests {
    use super::parse_enum;

    #[test]
    fn parse_enum_ignores_case_and_lists_the_valid_names() {
        let options = [("gaps", 1), ("zero", 2)];
        assert_eq!(parse_enum("ZERO", &options, "option"), Ok(2));
        assert_eq!(
            parse_enum("blank", &options, "empty cells option"),
            Err("Unknown empty cells option 'blank'. Valid: gaps, zero".to_string())
        );
    }
}
