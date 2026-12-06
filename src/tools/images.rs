use super::common::workbook_not_found;
use crate::store::WorkbookStore;
use crate::types::inputs::*;
use crate::types::responses::*;

pub fn add_image(store: &mut WorkbookStore, input: AddImageInput) -> Result<String, anyhow::Error> {
    let idx = match store.get_mut(&input.workbook_id) {
        Some(entry) => match find_sheet(&entry.data, &input.sheet_name) {
            Some(i) => i,
            None => return Ok(sheet_err(&input.sheet_name)),
        },
        None => return Ok(workbook_not_found(store, &input.workbook_id)),
    };
    let (row, col) =
        zavora_xlsx::utility::parse_cell_ref(&input.cell).map_err(|e| anyhow::anyhow!("{e}"))?;
    let bytes = match store
        .files()
        .and_then(|files| files.read_file(&input.image_path))
    {
        Ok(bytes) => bytes,
        Err(e) => return Ok(super::workbook::file_error(store, &e)),
    };
    let mut img = match zavora_xlsx::Image::from_buffer(&bytes) {
        Ok(img) => img,
        Err(e) => {
            return Ok(error(
                ErrorCategory::InvalidInput,
                &format!("'{}' is not a PNG or JPEG image: {e}", input.image_path),
                "Pass the path of a PNG or JPEG file.",
            ));
        }
    };
    let entry = match store.get_mut(&input.workbook_id) {
        Some(e) => e,
        None => return Ok(workbook_not_found(store, &input.workbook_id)),
    };
    if let Some(w) = input.width {
        img.set_scale_width(w as f64 / 200.0);
    }
    if let Some(h) = input.height {
        img.set_scale_height(h as f64 / 200.0);
    }
    entry
        .data
        .worksheet(idx)
        .map_err(|e| anyhow::anyhow!("{e}"))?
        .insert_image(row, col, &img)?;
    Ok(success_no_data(&format!("Image added at {}", input.cell)))
}

fn find_sheet(wb: &zavora_xlsx::Workbook, name: &str) -> Option<usize> {
    wb.sheet_names().iter().position(|n| *n == name)
}
fn sheet_err(name: &str) -> String {
    error(
        ErrorCategory::NotFound,
        &format!("Sheet '{}' not found", name),
        "Check sheet name.",
    )
}
