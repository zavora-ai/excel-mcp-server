//! Zavora-xlsx engine — single engine replacing rxw + umya + calamine.
//!
//! All tool operations go through this module.

use std::path::Path;
use zavora_xlsx::{CellValue, Workbook};

use crate::types::responses::SheetSummary;

/// Create a new empty workbook.
pub fn create_workbook() -> Workbook {
    Workbook::new()
}

/// Open an existing xlsx file. `read_only` uses the fast read path.
///
/// The path is expected to have been validated by [`crate::files::FileAccess`].
pub fn open_workbook(path: &Path, read_only: bool) -> Result<Workbook, String> {
    if read_only {
        Workbook::open_readonly(path).map_err(|e| e.to_string())
    } else {
        Workbook::open(path).map_err(|e| e.to_string())
    }
}

/// Get sheet summaries for a workbook, loading each sheet so its used range is known.
pub fn sheet_summaries(wb: &mut Workbook) -> Vec<SheetSummary> {
    let names: Vec<String> = wb.sheet_names().iter().map(|n| n.to_string()).collect();
    names
        .into_iter()
        .enumerate()
        .map(|(i, name)| {
            let used = wb.worksheet(i).ok().and_then(|ws| ws.used_range());
            match used {
                Some((r1, c1, r2, c2)) => SheetSummary {
                    name,
                    dimensions: Some(format!(
                        "{}:{}",
                        zavora_xlsx::utility::to_a1(r1, c1),
                        zavora_xlsx::utility::to_a1(r2, c2)
                    )),
                    row_count: Some(r2 - r1 + 1),
                    col_count: Some(c2 - c1 + 1),
                },
                None => SheetSummary {
                    name,
                    dimensions: None,
                    row_count: None,
                    col_count: None,
                },
            }
        })
        .collect()
}

/// Whether a formula cell in `area` of sheet `sheet` has no computed value yet.
pub fn has_uncomputed_formula(wb: &mut Workbook, sheet: usize, area: (u32, u16, u32, u16)) -> bool {
    let Ok(ws) = wb.worksheet(sheet) else {
        return false;
    };
    let (r1, c1, r2, c2) = area;
    (r1..=r2).any(|r| {
        (c1..=c2).any(|c| {
            matches!(ws.read_cell(r, c), CellValue::Formula { cached_value, .. } if cached_value.is_empty())
        })
    })
}

/// Computes formula results when a formula in `area` has none (it was written since the last
/// save), so a read reports values rather than nulls. Returns the recalculation report when
/// one ran.
pub fn compute_for_read(
    wb: &mut Workbook,
    sheet: usize,
    area: Option<(u32, u16, u32, u16)>,
) -> Option<zavora_xlsx::RecalcReport> {
    let area = area?;
    has_uncomputed_formula(wb, sheet, area).then(|| wb.recalculate_report())
}

/// Convert a zavora CellValue to a serde_json::Value.
pub fn cell_to_json(val: &CellValue) -> serde_json::Value {
    match val {
        CellValue::Empty => serde_json::Value::Null,
        CellValue::String(s) => serde_json::Value::String(s.clone()),
        CellValue::Number(n) => serde_json::json!(*n),
        CellValue::Bool(b) => serde_json::Value::Bool(*b),
        CellValue::DateTime(dt) => serde_json::Value::String(dt.to_iso_string()),
        CellValue::Error(e) => serde_json::Value::String(format!("#ERR:{e}")),
        CellValue::Formula {
            formula,
            cached_value,
        } => {
            if cached_value.is_empty() {
                // No value is known: say so rather than let a null read as an empty result.
                serde_json::json!({ "formula": formula, "cached": null, "computed": false })
            } else {
                let cached = cell_to_json(cached_value);
                serde_json::json!({ "formula": formula, "cached": cached })
            }
        }
        CellValue::RichText(rt) => serde_json::Value::String(rt.plain_text()),
    }
}

/// Get the type name of a CellValue.
pub fn cell_type_name(val: &CellValue) -> &'static str {
    match val {
        CellValue::Empty => "empty",
        CellValue::String(_) => "string",
        CellValue::Number(_) => "number",
        CellValue::Bool(_) => "boolean",
        CellValue::DateTime(_) => "datetime",
        CellValue::Error(_) => "error",
        CellValue::Formula { .. } => "formula",
        CellValue::RichText(_) => "rich_text",
    }
}

/// Convert a JSON value to a cell write operation.
pub fn write_json_value(
    ws: &mut zavora_xlsx::Worksheet,
    row: u32,
    col: u16,
    val: &serde_json::Value,
) -> Result<(), String> {
    match val {
        serde_json::Value::Null => {
            /* skip empty */
            Ok(())
        }
        serde_json::Value::Bool(b) => ws
            .write(row, col, *b)
            .map(|_| ())
            .map_err(|e| e.to_string()),
        serde_json::Value::Number(n) => {
            let f = n.as_f64().unwrap_or(0.0);
            ws.write(row, col, f).map(|_| ()).map_err(|e| e.to_string())
        }
        serde_json::Value::String(s) => {
            if let Some(formula) = s.strip_prefix('=') {
                ws.write_formula(row, col, formula)
                    .map(|_| ())
                    .map_err(|e| e.to_string())
            } else if let Some(dt) = zavora_xlsx::ExcelDateTime::parse(s) {
                ws.write(row, col, dt)
                    .map(|_| ())
                    .map_err(|e| e.to_string())
            } else {
                ws.write(row, col, s.as_str())
                    .map(|_| ())
                    .map_err(|e| e.to_string())
            }
        }
        _ => ws
            .write(row, col, val.to_string().as_str())
            .map(|_| ())
            .map_err(|e| e.to_string()),
    }
}
