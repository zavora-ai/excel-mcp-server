use zavora_xlsx::WorkbookContentType;

use super::common::{error_from, workbook_not_found};
use crate::engines::zavora;
use crate::error::ExcelMcpError;
use crate::files::{WORKBOOK_EXTENSIONS, write_atomically};
use crate::store::{WorkbookEntry, WorkbookStore};
use crate::types::inputs::*;
use crate::types::responses::*;

pub fn create_workbook(store: &mut WorkbookStore) -> Result<String, anyhow::Error> {
    if store.is_full() {
        return Ok(error(
            ErrorCategory::CapacityExceeded,
            "Workbook store is at maximum capacity",
            "Save and close an existing workbook first to free a slot.",
        ));
    }
    let wb = zavora::create_workbook();
    let entry = WorkbookEntry::new(wb);
    let id = store.insert(entry).map_err(|e| anyhow::anyhow!("{}", e))?;
    let info = WorkbookInfo {
        workbook_id: id,
        engine: "zavora-xlsx".to_string(),
        sheets: vec![SheetSummary {
            name: "Sheet1".to_string(),
            dimensions: None,
            row_count: None,
            col_count: None,
        }],
    };
    Ok(success("Workbook created successfully", info))
}

pub fn open_workbook(
    store: &mut WorkbookStore,
    input: OpenWorkbookInput,
) -> Result<String, anyhow::Error> {
    if store.is_full() {
        return Ok(error(
            ErrorCategory::CapacityExceeded,
            "Workbook store is at maximum capacity",
            "Save and close an existing workbook first to free a slot.",
        ));
    }
    let path = match store
        .files()
        .and_then(|files| files.resolve_existing_file(&input.file_path))
    {
        Ok(path) => path,
        Err(e) => return Ok(file_error(store, &e)),
    };
    let wb = match zavora::open_workbook(&path, input.read_only) {
        Ok(wb) => wb,
        Err(e) => {
            return Ok(error(
                ErrorCategory::IoError,
                &format!("Failed to open file: {e}"),
                "Check the file is a valid Excel file and try again.",
            ));
        }
    };
    let sheets = zavora::sheet_summaries(&wb);
    let mode = if input.read_only { "read-only" } else { "edit" };
    let entry = WorkbookEntry::new(wb)
        .read_only(input.read_only)
        .with_source_path(path);
    let id = store.insert(entry).map_err(|e| anyhow::anyhow!("{}", e))?;
    Ok(success(
        &format!("Workbook opened in {mode} mode"),
        WorkbookInfo {
            workbook_id: id,
            engine: "zavora-xlsx".to_string(),
            sheets,
        },
    ))
}

pub fn save_workbook(
    store: &mut WorkbookStore,
    input: SaveWorkbookInput,
) -> Result<String, anyhow::Error> {
    save_to(
        store,
        &input.workbook_id,
        &input.file_path,
        input.overwrite,
        WORKBOOK_EXTENSIONS,
    )
}

/// An error response for a path the file-access policy refused.
pub(crate) fn file_error(store: &WorkbookStore, err: &ExcelMcpError) -> String {
    let suggestion = match (err, store.files()) {
        (ExcelMcpError::PermissionDenied(_), Ok(files)) => format!(
            "Use a path inside {}. Relative paths resolve against {}.",
            files.describe_roots(),
            files.roots()[0].display()
        ),
        (ExcelMcpError::NotFound(_), _) => "Check the file path and try again.".to_string(),
        _ => "Correct the path and try again.".to_string(),
    };
    error_from(err, &suggestion)
}

/// Save a workbook to `file_path`, whose extension must be one of `extensions`.
///
/// The package type follows the extension. An existing file is replaced only when `overwrite`
/// is set or it is the file the workbook was opened from or last saved to; the write goes
/// through a temporary file and a rename.
pub(crate) fn save_to(
    store: &mut WorkbookStore,
    workbook_id: &str,
    file_path: &str,
    overwrite: bool,
    extensions: &[&str],
) -> Result<String, anyhow::Error> {
    let target = match store
        .files()
        .and_then(|files| files.resolve_output_file(file_path, extensions))
    {
        Ok(target) => target,
        Err(e) => return Ok(file_error(store, &e)),
    };
    let entry = match store.get_mut(workbook_id) {
        Some(e) => e,
        None => return Ok(workbook_not_found(store, workbook_id)),
    };
    if entry.read_only {
        return Ok(error(
            ErrorCategory::EngineUnsupported,
            "Read-only workbooks cannot be saved",
            "Reopen the file in edit mode (read_only: false) to make changes and save.",
        ));
    }
    let own_file = entry.source_path.as_deref() == Some(target.path.as_path());
    if target.exists && !overwrite && !own_file {
        return Ok(error(
            ErrorCategory::InvalidInput,
            &format!("File already exists: {file_path}"),
            "Pass overwrite: true to replace it, or choose another file name.",
        ));
    }
    let content_type = match target.extension.as_str() {
        "xlsm" => WorkbookContentType::Xlsm,
        "xltx" => WorkbookContentType::Template,
        "xltm" => WorkbookContentType::TemplateMacro,
        _ => WorkbookContentType::Xlsx,
    };
    let has_vba = entry
        .data
        .passthrough_entries()
        .iter()
        .any(|(name, _)| name.eq_ignore_ascii_case("xl/vbaProject.bin"));
    if has_vba && matches!(target.extension.as_str(), "xlsx" | "xltx") {
        return Ok(error(
            ErrorCategory::InvalidInput,
            "This workbook contains a VBA macro project, which a .xlsx or .xltx file cannot hold",
            "Save it with a .xlsm (or .xltm) extension to keep the macros.",
        ));
    }
    let _ = entry.data.recalculate();
    let bytes = match entry.data.save_to_buffer_with_content_type(content_type) {
        Ok(bytes) => bytes,
        Err(e) => {
            return Ok(error(
                ErrorCategory::IoError,
                &format!("Failed to serialize the workbook: {e}"),
                "Check the workbook contents and try again.",
            ));
        }
    };
    if let Err(e) = write_atomically(&target.path, &bytes) {
        return Ok(error(
            ErrorCategory::IoError,
            &format!("Failed to save: {e}"),
            "Check the directory is writable.",
        ));
    }
    entry.source_path = Some(target.path.clone());
    Ok(success(
        &format!("Workbook saved to {}", target.path.display()),
        serde_json::json!({
            "file_path": target.path.display().to_string(),
            "bytes": bytes.len(),
            "replaced_existing": target.exists,
        }),
    ))
}

pub fn close_workbook(
    store: &mut WorkbookStore,
    input: CloseWorkbookInput,
) -> Result<String, anyhow::Error> {
    match store.remove(&input.workbook_id) {
        Some(_) => Ok(success_no_data(&format!(
            "Workbook '{}' closed successfully",
            input.workbook_id
        ))),
        None => Ok(workbook_not_found(store, &input.workbook_id)),
    }
}
