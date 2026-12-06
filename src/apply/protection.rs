//! The `protection` option: worksheet protection and the ranges users may still edit.

use crate::types::SheetProtection;
use rust_xlsxwriter::{ProtectionOptions, Worksheet};

/// Apply a validated `protection` to a worksheet.
///
/// Every value was checked by `extract_protection`. A sheet whose protection is
/// off (`False`, or a dict with no key set) calls nothing, so the XML stays as
/// it was without the option. A permission key that was not given keeps the
/// writer's default, which is Excel's: users may select locked and unlocked
/// cells and nothing else.
///
/// Called by `finish_sheet` on the constant-memory path too: the protection and
/// the ranges are stored on the worksheet and written after `<sheetData>` when
/// the workbook is saved.
pub(crate) fn apply_protection(
    worksheet: &mut Worksheet,
    protection: &SheetProtection,
) -> Result<(), String> {
    if !protection.on {
        return Ok(());
    }
    let mut options = ProtectionOptions::new();
    let mut any_permission = false;
    let permissions: [(Option<bool>, &mut bool); 15] = [
        (protection.objects, &mut options.edit_objects),
        (protection.scenarios, &mut options.edit_scenarios),
        (protection.format_cells, &mut options.format_cells),
        (protection.format_columns, &mut options.format_columns),
        (protection.format_rows, &mut options.format_rows),
        (protection.insert_columns, &mut options.insert_columns),
        (protection.insert_rows, &mut options.insert_rows),
        (protection.insert_hyperlinks, &mut options.insert_links),
        (protection.delete_columns, &mut options.delete_columns),
        (protection.delete_rows, &mut options.delete_rows),
        (
            protection.select_locked_cells,
            &mut options.select_locked_cells,
        ),
        (
            protection.select_unlocked_cells,
            &mut options.select_unlocked_cells,
        ),
        (protection.sort, &mut options.sort),
        (protection.autofilter, &mut options.use_autofilter),
        (protection.pivot_tables, &mut options.use_pivot_tables),
    ];
    for (value, field) in permissions {
        if let Some(allowed) = value {
            *field = allowed;
            any_permission = true;
        }
    }
    if any_permission {
        worksheet.protect_with_options(&options);
    }
    match &protection.password {
        Some(password) => {
            worksheet.protect_with_password(password);
        }
        None => {
            worksheet.protect();
        }
    }
    for range in &protection.unprotected_ranges {
        let (first_row, first_col, last_row, last_col) = range.range;
        worksheet
            .unprotect_range_with_options(
                first_row,
                first_col,
                last_row,
                last_col,
                &range.name,
                range.password.as_deref().unwrap_or(""),
            )
            .map_err(|e| format!("protection: unprotected range '{}': {}", range.name, e))?;
    }
    Ok(())
}
