//! What a chart type is, for the options that only some types support.
//!
//! rust_xlsxwriter accepts most chart settings on any chart and then either
//! drops them silently or writes an element the chart's schema has no place
//! for (a marker on a column series, an error bar on a pie). Each option that
//! is type-bound asks this module first and refuses the mismatch.

use rust_xlsxwriter::ChartType;

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Family {
    Area,
    Bar,
    Column,
    Doughnut,
    Line,
    Pie,
    Radar,
    Scatter,
    Stock,
}

#[derive(Clone, Copy, Debug)]
pub(super) struct Kind {
    pub(super) family: Family,
    /// Stacked or percent-stacked.
    pub(super) stacked: bool,
    /// The canonical type name, for messages.
    pub(super) name: &'static str,
}

impl Kind {
    pub(super) fn of(chart_type: ChartType) -> Kind {
        let (family, stacked, name) = match chart_type {
            ChartType::Area => (Family::Area, false, "area"),
            ChartType::AreaStacked => (Family::Area, true, "area_stacked"),
            ChartType::AreaPercentStacked => (Family::Area, true, "area_percent_stacked"),
            ChartType::Bar => (Family::Bar, false, "bar"),
            ChartType::BarStacked => (Family::Bar, true, "bar_stacked"),
            ChartType::BarPercentStacked => (Family::Bar, true, "bar_percent_stacked"),
            ChartType::Column => (Family::Column, false, "column"),
            ChartType::ColumnStacked => (Family::Column, true, "column_stacked"),
            ChartType::ColumnPercentStacked => (Family::Column, true, "column_percent_stacked"),
            ChartType::Doughnut => (Family::Doughnut, false, "doughnut"),
            ChartType::Line => (Family::Line, false, "line"),
            ChartType::LineStacked => (Family::Line, true, "line_stacked"),
            ChartType::LinePercentStacked => (Family::Line, true, "line_percent_stacked"),
            ChartType::Pie => (Family::Pie, false, "pie"),
            ChartType::Radar => (Family::Radar, false, "radar"),
            ChartType::RadarWithMarkers => (Family::Radar, false, "radar_with_markers"),
            ChartType::RadarFilled => (Family::Radar, false, "radar_filled"),
            ChartType::Scatter => (Family::Scatter, false, "scatter"),
            ChartType::ScatterStraight => (Family::Scatter, false, "scatter_straight"),
            ChartType::ScatterStraightWithMarkers => {
                (Family::Scatter, false, "scatter_straight_with_markers")
            }
            ChartType::ScatterSmooth => (Family::Scatter, false, "scatter_smooth"),
            ChartType::ScatterSmoothWithMarkers => {
                (Family::Scatter, false, "scatter_smooth_with_markers")
            }
            ChartType::Stock => (Family::Stock, false, "stock"),
        };
        Kind {
            family,
            stacked,
            name,
        }
    }

    pub(super) fn is_pie_like(self) -> bool {
        matches!(self.family, Family::Pie | Family::Doughnut)
    }

    pub(super) fn in_families(self, families: &[Family]) -> bool {
        families.contains(&self.family)
    }

    /// Refuse `key` unless this chart is one of `families`; `label` names
    /// them for the message ("line and scatter").
    pub(super) fn require(
        self,
        context: &str,
        key: &str,
        families: &[Family],
        label: &str,
    ) -> Result<(), String> {
        if self.in_families(families) {
            Ok(())
        } else {
            Err(format!(
                "{}: '{}' applies only to {} charts, not '{}'",
                context, key, label, self.name
            ))
        }
    }
}
