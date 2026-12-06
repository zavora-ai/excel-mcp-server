//! Open workbooks and their sheets as MCP resources.
//!
//! | URI | Content |
//! |-----|---------|
//! | `excel://workbooks/{workbook_id}` | JSON summary: file, mode, sheets |
//! | `excel://workbooks/{workbook_id}/sheets/{sheet_index}` | The sheet as CSV |

use rmcp::ErrorData;
use rmcp::model::{ReadResourceResult, Resource, ResourceContents, ResourceTemplate};

use crate::store::{WorkbookEntry, WorkbookStore};

const PREFIX: &str = "excel://workbooks/";

/// Largest sheet served as a resource, as CSV bytes. Larger sheets are read with the paged
/// `read_sheet` tool instead.
pub const MAX_SHEET_CSV_BYTES: usize = 1024 * 1024;

fn workbook_uri(id: &str) -> String {
    format!("{PREFIX}{id}")
}

fn sheet_uri(id: &str, index: usize) -> String {
    format!("{PREFIX}{id}/sheets/{index}")
}

fn display_name(entry: &WorkbookEntry) -> String {
    entry
        .source_path
        .as_deref()
        .and_then(|p| p.file_name())
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_else(|| format!("Untitled workbook {}", &entry.id[..entry.id.len().min(8)]))
}

/// One resource per open workbook and per sheet, ordered by workbook id.
pub fn list(store: &mut WorkbookStore) -> Vec<Resource> {
    let mut resources = Vec::new();
    for entry in store.entries() {
        let name = display_name(entry);
        resources.push(
            Resource::new(workbook_uri(&entry.id), name.clone())
                .with_title(format!("{name} (workbook)"))
                .with_description("Open workbook: source file, mode and sheets")
                .with_mime_type("application/json"),
        );
        for (index, sheet) in entry.data.sheet_names().iter().enumerate() {
            resources.push(
                Resource::new(sheet_uri(&entry.id, index), format!("{name} / {sheet}"))
                    .with_title(format!("{sheet} — {name}"))
                    .with_description("Sheet contents as CSV")
                    .with_mime_type("text/csv"),
            );
        }
    }
    resources
}

/// The URI templates for workbooks and sheets.
pub fn templates() -> Vec<ResourceTemplate> {
    vec![
        ResourceTemplate::new(format!("{PREFIX}{{workbook_id}}"), "workbook")
            .with_title("Open workbook")
            .with_description("Summary of an open workbook: source file, mode and sheets")
            .with_mime_type("application/json"),
        ResourceTemplate::new(
            format!("{PREFIX}{{workbook_id}}/sheets/{{sheet_index}}"),
            "sheet",
        )
        .with_title("Sheet as CSV")
        .with_description(format!(
            "A sheet of an open workbook as CSV (0-based sheet_index), up to {MAX_SHEET_CSV_BYTES} \
             bytes; use the read_sheet tool for larger sheets"
        ))
        .with_mime_type("text/csv"),
    ]
}

fn not_found(uri: &str, why: &str) -> ErrorData {
    // 2026-07-28 reports an unknown resource as invalid params (-32602).
    ErrorData::invalid_params(format!("Resource not found: {uri}. {why}"), None)
}

/// Read a workbook or sheet resource.
///
/// # Errors
///
/// Returns an invalid-params error for an unknown URI, workbook or sheet, and for a sheet
/// larger than [`MAX_SHEET_CSV_BYTES`].
pub fn read(store: &mut WorkbookStore, uri: &str) -> Result<ReadResourceResult, ErrorData> {
    let rest = uri
        .strip_prefix(PREFIX)
        .ok_or_else(|| not_found(uri, "URIs start with excel://workbooks/."))?;
    let (id, sheet) = match rest.split_once("/sheets/") {
        Some((id, index)) => {
            let index = index
                .parse::<usize>()
                .map_err(|_| not_found(uri, "sheet_index is a 0-based number."))?;
            (id, Some(index))
        }
        None => (rest, None),
    };
    let entry = store.get_mut(id).ok_or_else(|| {
        not_found(
            uri,
            "The workbook is not open; it may have been closed or expired.",
        )
    })?;
    match sheet {
        None => {
            let sheets: Vec<serde_json::Value> = entry
                .data
                .sheet_names()
                .iter()
                .enumerate()
                .map(|(index, name)| {
                    serde_json::json!({
                        "index": index,
                        "name": name,
                        "uri": sheet_uri(id, index),
                    })
                })
                .collect();
            let summary = serde_json::json!({
                "workbook_id": id,
                "name": display_name(entry),
                "file_path": entry.source_path.as_ref().map(|p| p.display().to_string()),
                "read_only": entry.read_only,
                "sheets": sheets,
            });
            Ok(ReadResourceResult::new(vec![
                ResourceContents::text(summary.to_string(), uri).with_mime_type("application/json"),
            ]))
        }
        Some(index) => {
            let count = entry.data.sheet_names().len();
            let ws = entry.data.worksheet(index).map_err(|_| {
                not_found(uri, &format!("The workbook has {count} sheets (0-based)."))
            })?;
            let mut csv = Vec::new();
            ws.to_csv(&mut csv, b',')
                .map_err(|e| ErrorData::internal_error(format!("CSV export failed: {e}"), None))?;
            if csv.len() > MAX_SHEET_CSV_BYTES {
                return Err(ErrorData::invalid_params(
                    format!(
                        "Sheet {index} is {} bytes as CSV, above the {MAX_SHEET_CSV_BYTES} byte \
                         resource limit. Use the read_sheet tool, which pages through rows.",
                        csv.len()
                    ),
                    None,
                ));
            }
            let text = String::from_utf8_lossy(&csv).into_owned();
            Ok(ReadResourceResult::new(vec![
                ResourceContents::text(text, uri).with_mime_type("text/csv"),
            ]))
        }
    }
}
