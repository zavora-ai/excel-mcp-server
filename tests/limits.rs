//! Requests that would run past the sheet or produce unbounded output are refused or bounded.

use excel_mcp_server::store::{WorkbookEntry, WorkbookStore};
use excel_mcp_server::tools;
use excel_mcp_server::types::enums::FillDirection;
use excel_mcp_server::types::inputs::*;
use serde_json::Value;

fn parse(json: &str) -> Value {
    serde_json::from_str(json).unwrap()
}

fn store_with(wb: zavora_xlsx::Workbook) -> (WorkbookStore, String) {
    let mut store = WorkbookStore::new();
    let id = store.insert(WorkbookEntry::new(wb)).unwrap();
    (store, id)
}

#[test]
fn fill_series_past_the_sheet_edge_is_refused() {
    let mut wb = zavora_xlsx::Workbook::new();
    wb.worksheet(0).unwrap().write(0, 0, 1.0).unwrap();
    wb.worksheet(0).unwrap().write(1, 0, 2.0).unwrap();
    let (mut store, id) = store_with(wb);

    let refused = parse(
        &tools::data::fill_series(
            &mut store,
            FillSeriesInput {
                workbook_id: id.clone(),
                sheet_name: "Sheet1".into(),
                source_range: "A1:A2".into(),
                fill_count: u32::MAX,
                direction: Some(FillDirection::Down),
                fill_type: None,
            },
        )
        .unwrap(),
    );
    assert_eq!(refused["status"], "error");
    assert_eq!(refused["data"]["category"], "invalid_input");

    let filled = parse(
        &tools::data::fill_series(
            &mut store,
            FillSeriesInput {
                workbook_id: id,
                sheet_name: "Sheet1".into(),
                source_range: "A1:A2".into(),
                fill_count: 3,
                direction: Some(FillDirection::Down),
                fill_type: None,
            },
        )
        .unwrap(),
    );
    assert_eq!(filled["status"], "success", "{filled}");
}

#[test]
fn clone_column_formulas_rejects_rows_beyond_the_sheet() {
    let (mut store, id) = store_with(zavora_xlsx::Workbook::new());
    let refused = parse(
        &tools::write::clone_column_formulas(
            &mut store,
            CloneColumnFormulasInput {
                workbook_id: id,
                sheet_name: "Sheet1".into(),
                source_column: "A".into(),
                target_columns: vec!["B".into()],
                start_row: 1,
                end_row: u32::MAX,
            },
        )
        .unwrap(),
    );
    assert_eq!(refused["status"], "error", "{refused}");
}

#[test]
fn csv_export_is_truncated_at_a_row_boundary() {
    let mut wb = zavora_xlsx::Workbook::new();
    let ws = wb.worksheet(0).unwrap();
    let text = "x".repeat(99);
    for row in 0..12_000u32 {
        ws.write(row, 0, text.as_str()).unwrap();
    }
    let (mut store, id) = store_with(wb);
    let exported = parse(
        &tools::read::sheet_to_csv(
            &mut store,
            SheetToCsvInput {
                workbook_id: id,
                sheet_name: "Sheet1".into(),
                delimiter: ",".into(),
            },
        )
        .unwrap(),
    );
    assert_eq!(exported["status"], "success");
    let data = &exported["data"];
    assert_eq!(data["truncated"], true);
    assert_eq!(data["total_rows"], 12_000);
    let csv = data["csv"].as_str().unwrap();
    assert!(csv.len() <= tools::read::MAX_CSV_BYTES);
    assert!(csv.ends_with('\n'));
    assert!(csv.lines().all(|line| line == text));
}
