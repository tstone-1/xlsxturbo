//! Cell annotations, hyperlinks, and merged ranges.

use super::media::{pixel_size, positive_f64};
use crate::parse::{
    parse_cell_range, parse_cell_ref, parse_color_enum, parse_column_format, parse_header_format,
    WithOptionContext,
};
use crate::types::{Comment, Hyperlink, MergedRange, OptionMap};
use indexmap::IndexMap;
use pyo3::prelude::*;
use rust_xlsxwriter::{Format, Note, Url, Worksheet};
use std::collections::HashMap;

/// Apply merged ranges to worksheet
pub(crate) fn apply_merged_ranges(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    merged_ranges: &[MergedRange],
    base: &Format,
) -> Result<(), String> {
    for (range_str, text, format_dict) in merged_ranges {
        let context = format!("merged_ranges['{}']", range_str);
        let (first_row, first_col, last_row, last_col) =
            parse_cell_range(range_str).in_option(&context)?;

        // Center-aligned unless the caller gave a format. Resolved to one value
        // before the merge rather than in two arms of an if/else, which differed
        // only in which format they passed.
        let format = match format_dict {
            Some(fmt_dict) => parse_header_format(py, fmt_dict, &context, base)?,
            None => base.clone().set_align(rust_xlsxwriter::FormatAlign::Center),
        };

        worksheet
            .merge_range(first_row, first_col, last_row, last_col, text, &format)
            .map_err(|e| format!("Failed to merge range '{}': {}", range_str, e))?;
    }

    Ok(())
}

/// The keys of a hyperlink dict that `extract_hyperlinks` leaves in the blob.
const HYPERLINK_OPTION_KEYS: &[&str] = &["tip", "format"];

/// The keys of a comment dict that `extract_comments` leaves in the blob.
const COMMENT_OPTION_KEYS: &[&str] = &[
    "visible",
    "width",
    "height",
    "font_name",
    "font_size",
    "bg_color",
    "show_author_prefix",
    "alt_text",
];

/// Write one hyperlink given in the dict form, whose extra keys (`tip`,
/// `format`) a tuple cannot carry.
///
/// Without `tip` or `format` this writes exactly what the tuple form writes:
/// `write_url_with_text` is `Url::set_text` plus the default hyperlink style.
fn write_hyperlink_with_options(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    (row, col): (u32, u16),
    (cell_ref, url, display_text): (&str, &str, Option<&str>),
    options: &HashMap<String, Py<PyAny>>,
    base: &Format,
) -> Result<(), String> {
    let context = format!("hyperlinks['{}']", cell_ref);
    let view = OptionMap::new(py, options, context.clone());
    view.reject_unknown(HYPERLINK_OPTION_KEYS)?;

    let mut link = Url::new(url);
    if let Some(text) = display_text {
        link = link.set_text(text);
    }
    if let Some(tip) = view.string("tip")? {
        link = link.set_tip(tip);
    }
    let format = view
        .dict("format")?
        .map(|fmt| parse_column_format(py, &fmt, &format!("{}: 'format'", context), base))
        .transpose()?;

    match format {
        Some(format) => worksheet.write_url_with_format(row, col, link, &format),
        None => worksheet.write_url(row, col, link),
    }
    .map_err(|e| format!("Failed to write hyperlink at '{}': {}", cell_ref, e))?;
    Ok(())
}

/// Apply hyperlinks to worksheet
pub(crate) fn apply_hyperlinks(
    worksheet: &mut Worksheet,
    hyperlinks: &[Hyperlink],
    base: &Format,
) -> Result<(), String> {
    for (cell_ref, url, display_text, options) in hyperlinks {
        let (row, col) =
            parse_cell_ref(cell_ref).in_option(&format!("hyperlinks['{}']", cell_ref))?;

        if let Some(options) = options {
            // The caller in `convert.rs` hands this function no GIL token, and
            // the blob needs one to be read. The GIL is held here already (the
            // save that releases it runs later), so attaching is a re-entry.
            Python::attach(|py| {
                write_hyperlink_with_options(
                    py,
                    worksheet,
                    (row, col),
                    (cell_ref, url, display_text.as_deref()),
                    options,
                    base,
                )
            })?;
        } else if let Some(text) = display_text {
            worksheet
                .write_url_with_text(row, col, url.as_str(), text.as_str())
                .map_err(|e| format!("Failed to write hyperlink at '{}': {}", cell_ref, e))?;
        } else {
            worksheet
                .write_url(row, col, url.as_str())
                .map_err(|e| format!("Failed to write hyperlink at '{}': {}", cell_ref, e))?;
        }
    }

    Ok(())
}

/// Apply the dict-form keys of one comment beyond `text` and `author`.
fn apply_note_options(
    py: Python<'_>,
    mut note: Note,
    cell_ref: &str,
    options: &HashMap<String, Py<PyAny>>,
) -> Result<Note, String> {
    let view = OptionMap::new(py, options, format!("comments['{}']", cell_ref));
    view.reject_unknown(COMMENT_OPTION_KEYS)?;

    if let Some(visible) = view.bool("visible")? {
        note = note.set_visible(visible);
    }
    if let Some(width) = pixel_size(&view, "width")? {
        note = note.set_width(width);
    }
    if let Some(height) = pixel_size(&view, "height")? {
        note = note.set_height(height);
    }
    if let Some(name) = view.string("font_name")? {
        if name.is_empty() {
            return Err(format!("{}: 'font_name' must not be empty", view.context()));
        }
        note = note.set_font_name(name);
    }
    if let Some(size) = positive_f64(&view, "font_size")? {
        note = note.set_font_size(size);
    }
    if let Some(color) = view.string("bg_color")? {
        note = note
            .set_background_color(parse_color_enum(&color).in_field(view.context(), "bg_color")?);
    }
    if let Some(enable) = view.bool("show_author_prefix")? {
        note = note.add_author_prefix(enable);
    }
    if let Some(alt) = view.string("alt_text")? {
        // The writer drops longer text with a message on stderr only.
        let units = alt.encode_utf16().count();
        if units > 255 {
            return Err(format!(
                "{}: 'alt_text' must be at most 255 characters, got {}",
                view.context(),
                units
            ));
        }
        note = note.set_alt_text(alt);
    }
    // `Note::set_object_movement` is not offered: rust_xlsxwriter 0.105.0
    // writes `<x:MoveWithCells/><x:SizeWithCells/>` for every note whatever
    // it is set to, so the option would change nothing in the file.
    Ok(note)
}

/// Apply comments/notes to worksheet
pub(crate) fn apply_comments(
    worksheet: &mut Worksheet,
    comments: &IndexMap<String, Comment>,
) -> Result<(), String> {
    for (cell_ref, (text, author, options)) in comments {
        let (row, col) =
            parse_cell_ref(cell_ref).in_option(&format!("comments['{}']", cell_ref))?;

        let mut note = Note::new(text);
        if let Some(auth) = author {
            note = note.set_author(auth);
        }
        if let Some(options) = options {
            // See `apply_hyperlinks` for why the GIL is attached here.
            note = Python::attach(|py| apply_note_options(py, note, cell_ref, options))?;
        }

        worksheet
            .insert_note(row, col, &note)
            .map_err(|e| format!("Failed to insert note at '{}': {}", cell_ref, e))?;
    }

    Ok(())
}
