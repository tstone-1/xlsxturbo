//! Native Excel sparkline application helpers.
//!
//! Sparklines are mini in-cell charts. A location key that is a single cell
//! (e.g. `"D2"`) places one sparkline via [`Worksheet::add_sparkline`]; a range
//! key (e.g. `"D2:D10"`) places a grouped sparkline — one per row of the data
//! range — via [`Worksheet::add_sparkline_group`].

use super::chart_ranges::qualified_range;
use crate::parse::{parse_cell_range, parse_cell_ref, parse_color_enum, WithOptionContext};
use crate::types::{flush_denormal, OptionMap, SparklineConfig};
use indexmap::IndexMap;
use pyo3::prelude::*;
use rust_xlsxwriter::{ChartEmptyCells, Sparkline, SparklineType, Worksheet};

/// The heaviest line Excel opens in a sparkline, in points (measured 2026-12-30).
const MAX_LINE_WEIGHT: f64 = 1584.0;

const SPARKLINE_KEYS: &[&str] = &[
    "range",
    "type",
    "style",
    "markers",
    "high_point",
    "low_point",
    "first_point",
    "last_point",
    "negative_points",
    "show_axis",
    "show_hidden_data",
    "group_max",
    "group_min",
    "right_to_left",
    "column_order",
    "color",
    "high_point_color",
    "low_point_color",
    "first_point_color",
    "last_point_color",
    "negative_points_color",
    "markers_color",
    "line_weight",
    "custom_max",
    "custom_min",
    "date_range",
    "show_empty_cells_as",
];

/// How a sparkline plots empty cells in its data range. The key and its
/// value names are the chart key `show_empty_cells_as`, which sets the same
/// writer option.
fn parse_empty_cells(value: &str) -> Result<ChartEmptyCells, String> {
    match value.to_lowercase().as_str() {
        "gaps" => Ok(ChartEmptyCells::Gaps),
        "zero" => Ok(ChartEmptyCells::Zero),
        "connected" => Ok(ChartEmptyCells::Connected),
        _ => Err(format!(
            "unknown 'show_empty_cells_as' value '{}'. Valid: gaps, zero, connected",
            value
        )),
    }
}

fn parse_sparkline_type(sparkline_type: &str) -> Result<SparklineType, String> {
    match sparkline_type.to_lowercase().as_str() {
        "line" => Ok(SparklineType::Line),
        "column" | "col" => Ok(SparklineType::Column),
        "win_loss" | "win_lose" | "winloss" | "winlose" => Ok(SparklineType::WinLose),
        _ => Err(format!(
            "Unknown sparkline type '{}'. Valid: line, column, win_loss",
            sparkline_type
        )),
    }
}

fn build_sparkline(
    py: Python<'_>,
    loc: &str,
    config: &SparklineConfig,
) -> Result<(Sparkline, usize), String> {
    let view = OptionMap::new(py, config, format!("sparklines['{}']", loc));
    view.reject_unknown(SPARKLINE_KEYS)?;

    let range = view
        .string("range")?
        .ok_or_else(|| format!("sparklines['{}']: missing required 'range' key", loc))?;
    let (data, rows, columns) = qualified_range(view.context(), "range", &range)?;
    let mut sparkline = Sparkline::new().set_range(&data);

    if let Some(sparkline_type) = view.string("type")? {
        let parsed = parse_sparkline_type(&sparkline_type)
            .map_err(|e| format!("sparklines['{}']: {}", loc, e))?;
        sparkline = sparkline.set_type(parsed);
    }
    if let Some(style) = view.i64("style")? {
        if !(1..=36).contains(&style) {
            return Err(format!(
                "sparklines['{}']: 'style' must be in the range 1-36, got {}",
                loc, style
            ));
        }
        sparkline = sparkline.set_style(style as u8);
    }

    // Boolean display toggles. Local macro keeps the builder reassignment DRY
    // without obscuring which key maps to which rust_xlsxwriter setter.
    macro_rules! apply_bool {
        ($key:literal, $method:ident) => {
            if let Some(enable) = view.bool($key)? {
                sparkline = sparkline.$method(enable);
            }
        };
    }
    apply_bool!("markers", show_markers);
    apply_bool!("high_point", show_high_point);
    apply_bool!("low_point", show_low_point);
    apply_bool!("first_point", show_first_point);
    apply_bool!("last_point", show_last_point);
    apply_bool!("negative_points", show_negative_points);
    apply_bool!("show_axis", show_axis);
    apply_bool!("show_hidden_data", show_hidden_data);
    apply_bool!("group_max", set_group_max);
    apply_bool!("group_min", set_group_min);
    apply_bool!("right_to_left", set_right_to_left);
    let column_order = view.bool("column_order")?.unwrap_or(false);
    sparkline = sparkline.set_column_order(column_order);

    // Color setters all take `impl Into<Color>`.
    macro_rules! apply_color {
        ($key:literal, $method:ident) => {
            if let Some(color_str) = view.string($key)? {
                let color = parse_color_enum(&color_str)
                    .map_err(|e| format!("sparklines['{}']: '{}': {}", loc, $key, e))?;
                sparkline = sparkline.$method(color);
            }
        };
    }
    apply_color!("color", set_sparkline_color);
    apply_color!("high_point_color", set_high_point_color);
    apply_color!("low_point_color", set_low_point_color);
    apply_color!("first_point_color", set_first_point_color);
    apply_color!("last_point_color", set_last_point_color);
    apply_color!("negative_points_color", set_negative_points_color);
    apply_color!("markers_color", set_markers_color);

    if let Some(weight) = view.non_negative_f64("line_weight")? {
        if weight > MAX_LINE_WEIGHT {
            return Err(format!(
                "{}: 'line_weight' must be at most {MAX_LINE_WEIGHT} points, got {weight:?}",
                view.context()
            ));
        }
        sparkline = sparkline.set_line_weight(flush_denormal(weight));
    }
    if let Some(max) = view.finite_f64("custom_max")? {
        sparkline = sparkline.set_custom_max(flush_denormal(max));
    }
    if let Some(min) = view.finite_f64("custom_min")? {
        sparkline = sparkline.set_custom_min(flush_denormal(min));
    }
    if let Some(date_range) = view.string("date_range")? {
        let (dates, _, _) = qualified_range(view.context(), "date_range", &date_range)?;
        sparkline = sparkline.set_date_range(&dates);
    }
    if let Some(empty_cells) = view.string("show_empty_cells_as")? {
        sparkline = sparkline
            .show_empty_cells_as(parse_empty_cells(&empty_cells).in_option(view.context())?);
    }

    Ok((sparkline, if column_order { columns } else { rows }))
}

/// Apply native Excel sparklines to a worksheet.
pub(crate) fn apply_sparklines(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    sparklines: &IndexMap<String, SparklineConfig>,
) -> Result<(), String> {
    for (loc, config) in sparklines {
        let (sparkline, source_slices) = build_sparkline(py, loc, config)?;

        if loc.contains(':') {
            let (first_row, first_col, last_row, last_col) =
                parse_cell_range(loc).in_option(&format!("sparklines['{}']", loc))?;
            // A grouped sparkline location must be a single row or single column
            // (one sparkline per cell). A 2D block is ambiguous, so reject it
            // rather than let rust_xlsxwriter place sparklines unexpectedly.
            if first_row != last_row && first_col != last_col {
                return Err(format!(
                    "sparklines['{}']: a grouped location must be a single row or column, not a 2D block",
                    loc
                ));
            }
            let locations =
                ((last_row - first_row) as usize).max(usize::from(last_col - first_col)) + 1;
            if locations != source_slices {
                return Err(format!(
                    "sparklines['{}']: grouped location has {} cells, but 'range' supplies {} series in the selected order",
                    loc, locations, source_slices
                ));
            }
            worksheet
                .add_sparkline_group(first_row, first_col, last_row, last_col, &sparkline)
                .map_err(|e| format!("sparklines['{}']: {}", loc, e))?;
        } else {
            let (row, col) = parse_cell_ref(loc).in_option(&format!("sparklines['{}']", loc))?;
            worksheet
                .add_sparkline(row, col, &sparkline)
                .map_err(|e| format!("sparklines['{}']: {}", loc, e))?;
        }
    }

    Ok(())
}
