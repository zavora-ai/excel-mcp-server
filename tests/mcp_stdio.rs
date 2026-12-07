//! The packaged binary over stdio, driven by an MCP client: handshake, tool metadata, tool
//! calls with structured results and errors, path confinement, and resources.

use std::path::Path;
use std::time::Duration;

use rmcp::model::{
    CallToolRequestParams, CallToolResult, ProtocolVersion, ReadResourceRequestParams,
    ResourceContents,
};
use rmcp::service::{RoleClient, RunningService};
use rmcp::transport::TokioChildProcess;
use rmcp::{ClientLifecycleMode, ClientServiceExt};
use serde_json::{Value, json};
use tokio::process::Command;

type Client = RunningService<RoleClient, ()>;

async fn connect(root: &Path, mode: ClientLifecycleMode) -> Client {
    let mut command = Command::new(env!("CARGO_BIN_EXE_excel-mcp-server"));
    command.arg("--root").arg(root);
    let transport = TokioChildProcess::new(command).expect("spawn excel MCP server");
    tokio::time::timeout(
        Duration::from_secs(10),
        ().serve_with_lifecycle(transport, mode),
    )
    .await
    .expect("handshake timed out")
    .expect("handshake failed")
}

async fn call(client: &Client, tool: &str, arguments: Value) -> CallToolResult {
    let Value::Object(arguments) = arguments else {
        panic!("arguments must be an object");
    };
    client
        .call_tool(CallToolRequestParams::new(tool.to_string()).with_arguments(arguments))
        .await
        .unwrap_or_else(|e| panic!("{tool} failed at the protocol level: {e}"))
}

/// The envelope of a successful call.
fn ok(result: &CallToolResult) -> &Value {
    assert_ne!(result.is_error, Some(true), "unexpected error: {result:?}");
    let envelope = result
        .structured_content
        .as_ref()
        .expect("structured content");
    assert_eq!(envelope["status"], "success", "{envelope}");
    envelope
}

/// The envelope of a failed call, which must set `isError`.
fn failed(result: &CallToolResult) -> &Value {
    assert_eq!(result.is_error, Some(true), "expected an error: {result:?}");
    let envelope = result
        .structured_content
        .as_ref()
        .expect("structured content");
    assert_eq!(envelope["status"], "error", "{envelope}");
    envelope
}

fn fixture(dir: &Path) {
    let mut wb = zavora_xlsx::Workbook::new();
    let ws = wb.worksheet(0).unwrap();
    ws.set_name("Data").unwrap();
    ws.write(0, 0, "Region").unwrap();
    ws.write(0, 1, "Sales").unwrap();
    ws.write(1, 0, "North").unwrap();
    ws.write(1, 1, 120.0).unwrap();
    wb.save(dir.join("input.xlsx")).unwrap();
}

#[tokio::test]
async fn initialize_reports_identity_capabilities_and_instructions() {
    let root = tempfile::tempdir().unwrap();
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;

    let info = client.peer_info().expect("server info after initialize");
    let server = info.server_info.as_ref().expect("implementation identity");
    assert_eq!(server.name, "excel-mcp-server");
    assert_eq!(server.version, env!("CARGO_PKG_VERSION"));
    assert_eq!(server.title.as_deref(), Some("Excel MCP Server"));
    assert!(info.capabilities.tools.is_some());
    assert!(info.capabilities.resources.is_some());
    let instructions = info.instructions.as_deref().unwrap_or_default();
    let canonical_root = root.path().canonicalize().unwrap();
    assert!(
        instructions.contains(&canonical_root.display().to_string()),
        "instructions should name the root: {instructions}"
    );

    client.cancel().await.unwrap();
}

#[tokio::test]
async fn every_tool_declares_title_annotations_and_the_envelope_schema() {
    let root = tempfile::tempdir().unwrap();
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;

    let tools = client.list_tools(Default::default()).await.unwrap().tools;
    assert_eq!(tools.len(), 93);
    let names: Vec<&str> = tools.iter().map(|t| t.name.as_ref()).collect();
    let mut sorted = names.clone();
    sorted.sort();
    assert_eq!(names, sorted, "tools/list order must be deterministic");

    for tool in &tools {
        let name = tool.name.as_ref();
        assert!(tool.title.is_some(), "{name} has no title");
        let annotations = tool
            .annotations
            .as_ref()
            .unwrap_or_else(|| panic!("{name}"));
        assert!(annotations.read_only_hint.is_some(), "{name}");
        assert!(annotations.destructive_hint.is_some(), "{name}");
        assert!(annotations.idempotent_hint.is_some(), "{name}");
        assert_eq!(annotations.open_world_hint, Some(false), "{name}");
        let output = tool
            .output_schema
            .as_ref()
            .unwrap_or_else(|| panic!("{name}"));
        assert_eq!(output["required"], json!(["status", "message"]), "{name}");
        assert_eq!(tool.input_schema["type"], "object", "{name}");
    }

    let find = |name: &str| tools.iter().find(|t| t.name == name).unwrap();
    let hints = |name: &str| {
        let a = find(name).annotations.clone().unwrap();
        (a.read_only_hint, a.destructive_hint, a.idempotent_hint)
    };
    assert_eq!(hints("read_cell"), (Some(true), Some(false), Some(true)));
    assert_eq!(
        hints("save_workbook"),
        (Some(false), Some(true), Some(true))
    );
    assert_eq!(hints("add_chart"), (Some(false), Some(false), Some(false)));
    assert_eq!(hints("delete_sheet"), (Some(false), Some(true), Some(true)));
    let save_schema = &find("save_workbook").input_schema;
    assert!(save_schema["properties"]["overwrite"].is_object());

    client.cancel().await.unwrap();
}

#[tokio::test]
async fn read_write_save_and_errors_over_stdio() {
    let root = tempfile::tempdir().unwrap();
    fixture(root.path());
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;

    // Relative paths resolve against the root.
    let opened = call(
        &client,
        "open_workbook",
        json!({ "file_path": "input.xlsx" }),
    )
    .await;
    let id = ok(&opened)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    // A text copy of the envelope is kept for clients that ignore structured content.
    let text = opened.content[0]
        .as_text()
        .expect("text content")
        .text
        .clone();
    assert_eq!(
        serde_json::from_str::<Value>(&text).unwrap(),
        opened.structured_content.clone().unwrap()
    );

    let cell = call(
        &client,
        "read_cell",
        json!({ "workbook_id": id, "sheet_name": "Data", "cell": "B2" }),
    )
    .await;
    assert_eq!(ok(&cell)["data"]["value"], json!(120.0));

    let written = call(
        &client,
        "write_cells",
        json!({
            "workbook_id": id,
            "sheet_name": "Data",
            "cells": [{ "cell": "C2", "value": "=B2*2" }, { "cell": "C1", "value": "Double" }]
        }),
    )
    .await;
    ok(&written);

    // Saving back to the file it came from needs no overwrite flag.
    let saved = call(
        &client,
        "save_workbook",
        json!({ "workbook_id": id, "file_path": "input.xlsx" }),
    )
    .await;
    ok(&saved);
    let reopened = zavora_xlsx::Workbook::open_readonly(root.path().join("input.xlsx")).unwrap();
    assert_eq!(
        reopened.worksheet_ref(0).unwrap().read_cell(0, 2),
        zavora_xlsx::CellValue::String("Double".into())
    );

    // Another existing file is not replaced without overwrite: true.
    std::fs::write(root.path().join("keep.xlsx"), b"precious").unwrap();
    let refused = call(
        &client,
        "save_workbook",
        json!({ "workbook_id": id, "file_path": "keep.xlsx" }),
    )
    .await;
    assert_eq!(failed(&refused)["data"]["category"], "invalid_input");
    assert_eq!(
        std::fs::read(root.path().join("keep.xlsx")).unwrap(),
        b"precious"
    );
    let replaced = call(
        &client,
        "save_workbook",
        json!({ "workbook_id": id, "file_path": "keep.xlsx", "overwrite": true }),
    )
    .await;
    assert_eq!(ok(&replaced)["data"]["replaced_existing"], json!(true));

    // Paths outside the root are refused, whether absolute or through `..`.
    let elsewhere = tempfile::tempdir().unwrap();
    fixture(elsewhere.path());
    let outside = elsewhere.path().join("input.xlsx");
    for path in [outside.display().to_string(), "../input.xlsx".to_string()] {
        let denied = call(&client, "open_workbook", json!({ "file_path": path })).await;
        assert_eq!(failed(&denied)["data"]["category"], "permission_denied");
        let denied = call(
            &client,
            "save_workbook",
            json!({ "workbook_id": id, "file_path": path, "overwrite": true }),
        )
        .await;
        assert_eq!(failed(&denied)["data"]["category"], "permission_denied");
    }

    // An unknown handle is a tool error the model can recover from.
    let unknown = call(
        &client,
        "read_cell",
        json!({ "workbook_id": "missing", "sheet_name": "Data", "cell": "A1" }),
    )
    .await;
    assert_eq!(failed(&unknown)["data"]["category"], "not_found");

    // A malformed cell reference is reported, not a crash.
    let bad_ref = call(
        &client,
        "read_cell",
        json!({ "workbook_id": id, "sheet_name": "Data", "cell": "AAAAAAAAAAAAAAAAAAAA1" }),
    )
    .await;
    failed(&bad_ref);

    client.cancel().await.unwrap();
}

#[tokio::test]
async fn open_workbooks_and_sheets_are_resources() {
    let root = tempfile::tempdir().unwrap();
    fixture(root.path());
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;

    let templates = client
        .list_resource_templates(Default::default())
        .await
        .unwrap()
        .resource_templates;
    let uris: Vec<&str> = templates.iter().map(|t| t.uri_template.as_str()).collect();
    assert_eq!(
        uris,
        [
            "excel://workbooks/{workbook_id}",
            "excel://workbooks/{workbook_id}/sheets/{sheet_index}"
        ]
    );

    let opened = call(
        &client,
        "open_workbook",
        json!({ "file_path": "input.xlsx" }),
    )
    .await;
    let id = ok(&opened)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();

    let resources = client
        .list_resources(Default::default())
        .await
        .unwrap()
        .resources;
    let listed: Vec<&str> = resources.iter().map(|r| r.uri.as_str()).collect();
    let workbook_uri = format!("excel://workbooks/{id}");
    let sheet_uri = format!("excel://workbooks/{id}/sheets/0");
    assert_eq!(listed, [workbook_uri.as_str(), sheet_uri.as_str()]);

    let text_of = |contents: &[ResourceContents]| match &contents[0] {
        ResourceContents::TextResourceContents { text, .. } => text.clone(),
        other => panic!("expected text, got {other:?}"),
    };
    let summary = client
        .read_resource(ReadResourceRequestParams::new(workbook_uri.clone()))
        .await
        .unwrap();
    let summary: Value = serde_json::from_str(&text_of(&summary.contents)).unwrap();
    assert_eq!(summary["sheets"][0]["name"], "Data");
    assert_eq!(summary["name"], "input.xlsx");

    let sheet = client
        .read_resource(ReadResourceRequestParams::new(sheet_uri))
        .await
        .unwrap();
    let csv = text_of(&sheet.contents);
    assert!(csv.contains("Region,Sales"), "{csv}");
    assert!(csv.contains("North,120"), "{csv}");

    let missing = client
        .read_resource(ReadResourceRequestParams::new(format!(
            "excel://workbooks/{id}/sheets/9"
        )))
        .await;
    assert!(missing.is_err());

    client.cancel().await.unwrap();
}

#[tokio::test]
async fn handles_persist_across_requests_on_the_2026_lifecycle() {
    let root = tempfile::tempdir().unwrap();
    fixture(root.path());
    let client = connect(
        root.path(),
        ClientLifecycleMode::Auto {
            preferred_versions: vec![ProtocolVersion::V_2026_07_28],
            legacy_version: Some(ProtocolVersion::V_2025_11_25),
        },
    )
    .await;

    let opened = call(
        &client,
        "open_workbook",
        json!({ "file_path": "input.xlsx" }),
    )
    .await;
    let id = ok(&opened)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    let sheets = call(&client, "list_sheets", json!({ "workbook_id": id })).await;
    assert_eq!(ok(&sheets)["data"][0]["name"], "Data");

    client.cancel().await.unwrap();
}

// ── Regressions from the practical test against Microsoft Excel ──

/// The text of one part of a saved package.
fn part(path: &Path, name: &str) -> String {
    use std::io::Read;
    let file = std::fs::File::open(path).unwrap();
    let mut zip = zip::ZipArchive::new(file).unwrap();
    let mut entry = zip
        .by_name(name)
        .unwrap_or_else(|_| panic!("no part {name}"));
    let mut text = String::new();
    entry.read_to_string(&mut text).unwrap();
    text
}

/// The names of every part of a saved package.
fn part_names(path: &Path) -> Vec<String> {
    let file = std::fs::File::open(path).unwrap();
    let zip = zip::ZipArchive::new(file).unwrap();
    zip.file_names().map(|n| n.unwrap().into_owned()).collect()
}

async fn new_workbook(client: &Client) -> String {
    let created = call(client, "create_workbook", json!({})).await;
    ok(&created)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string()
}

#[tokio::test]
async fn files_excel_repaired_are_written_validly() {
    let root = tempfile::tempdir().unwrap();
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;
    let id = new_workbook(&client).await;
    let grid = json!([["Cat", "Val"], ["A", 5], ["B", 3]]);
    ok(&call(
        &client,
        "write_grid",
        json!({ "workbook_id": id, "sheet_name": "Sheet1", "start_cell": "A1", "rows": grid }),
    )
    .await);

    // E-1: a data bar's x14 rule declares its namespace.
    ok(&call(
        &client,
        "add_conditional_format",
        json!({
            "workbook_id": id, "sheet_name": "Sheet1", "range": "B2:B5",
            "rule": { "type": "data_bar", "color": "#63BE7B" }
        }),
    )
    .await);
    // E-2: a chart sheet next to a chart on a later worksheet.
    ok(&call(
        &client,
        "add_sheet",
        json!({ "workbook_id": id, "sheet_name": "Charts" }),
    )
    .await);
    let series = json!([{ "values": "Sheet1!$B$2:$B$3", "categories": "Sheet1!$A$2:$A$3",
        "gradient": [{ "color": "#4472C4", "position": 0 }, { "color": "#A9C4EB", "position": 100 }] }]);
    ok(&call(&client, "add_chart", json!({ "workbook_id": id, "sheet_name": "Charts", "chart_type": "column", "series": series })).await);
    ok(&call(
        &client,
        "add_chart_sheet",
        json!({ "workbook_id": id, "sheet_name": "CS", "chart_type": "pie", "series": series }),
    )
    .await);
    // E-5: a histogram is a binned column series.
    ok(&call(
        &client,
        "add_histogram_chart",
        json!({
            "workbook_id": id, "sheet_name": "Sheet1", "cell": "E1", "bin_count": 3,
            "points": [{ "category": "x", "value": 1 }, { "category": "x", "value": 4 }]
        }),
    )
    .await);
    // E-4: a name given with '=' is stored without it.
    ok(&call(
        &client,
        "manage_named_ranges",
        json!({
            "workbook_id": id, "action": "add", "name": "Vals", "formula": "=Sheet1!$B$2:$B$3"
        }),
    )
    .await);
    // The protected range keeps its range and title apart.
    ok(&call(
        &client,
        "protect",
        json!({
            "workbook_id": id, "target": "unprotect_range", "sheet_name": "Sheet1",
            "range": "B2:B3", "range_title": "Inputs", "password": "pw"
        }),
    )
    .await);
    ok(&call(&client, "ignore_error", json!({
        "workbook_id": id, "sheet_name": "Sheet1", "range": "A1:A3", "error_type": "number_stored_as_text"
    })).await);
    ok(&call(
        &client,
        "save_workbook",
        json!({ "workbook_id": id, "file_path": "fixed.xlsx" }),
    )
    .await);

    let file = root.path().join("fixed.xlsx");
    let sheet = part(&file, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("<x14:dataBar"), "{sheet}");
    assert!(
        sheet.contains(
            "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\""
        )
    );
    assert!(
        sheet.contains("<protectedRange sqref=\"B2:B3\" name=\"Inputs\""),
        "{sheet}"
    );
    assert!(sheet.contains("numberStoredAsText=\"1\""), "{sheet}");
    let names = part_names(&file);
    let drawings: Vec<&String> = names
        .iter()
        .filter(|n| n.starts_with("xl/drawings/drawing"))
        .collect();
    let unique: std::collections::BTreeSet<&&String> = drawings.iter().collect();
    assert_eq!(drawings.len(), unique.len());
    assert!(
        part(&file, "xl/workbook.xml")
            .contains("<definedName name=\"Vals\">Sheet1!$B$2:$B$3</definedName>")
    );
    let chartex = part(&file, "xl/charts/chartEx1.xml");
    assert!(
        chartex.contains("layoutId=\"clusteredColumn\"")
            && chartex.contains("<cx:binCount val=\"3\"/>")
    );
    assert!(part(&file, "xl/charts/chart1.xml").contains("<a:gs pos=\"100000\">"));

    // Names Excel would refuse are refused here, with the rule.
    for bad in ["A1", "Two words", ""] {
        let refused = call(
            &client,
            "manage_named_ranges",
            json!({
                "workbook_id": id, "action": "add", "name": bad, "formula": "Sheet1!$A$1"
            }),
        )
        .await;
        assert_eq!(failed(&refused)["data"]["category"], "invalid_input");
    }
    let duplicate = call(
        &client,
        "manage_defined_names",
        json!({
            "workbook_id": id, "action": "add", "name": "vals", "formula": "1"
        }),
    )
    .await;
    failed(&duplicate);

    // Features the server cannot write in a form Excel shows are refused.
    for (tool, args) in [
        (
            "add_slicer",
            json!({ "pivot_table_name": "P", "field_name": "F" }),
        ),
        (
            "add_timeline",
            json!({ "pivot_table_name": "P", "field_name": "F" }),
        ),
        (
            "add_threaded_comment",
            json!({ "cell": "A1", "author": "a", "text": "t" }),
        ),
    ] {
        let mut args = args;
        args["workbook_id"] = json!(id);
        args["sheet_name"] = json!("Sheet1");
        let refused = call(&client, tool, args).await;
        assert_eq!(
            failed(&refused)["data"]["category"],
            "engine_unsupported",
            "{tool}"
        );
    }

    client.cancel().await.unwrap();
}

#[tokio::test]
async fn formulas_are_computed_or_reported_as_not_computed() {
    let root = tempfile::tempdir().unwrap();
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;
    let id = new_workbook(&client).await;
    ok(&call(
        &client,
        "write_grid",
        json!({ "workbook_id": id, "sheet_name": "Sheet1", "start_cell": "A1",
        "rows": [["Cat", "Amt"], ["x", 10], ["y", 20], ["x", 30], ["Total", "=SUM(B2:B4)"]] }),
    )
    .await);
    ok(&call(&client, "manage_named_ranges", json!({ "workbook_id": id, "action": "add", "name": "Amts", "formula": "=Sheet1!$B$2:$B$4" })).await);
    ok(&call(
        &client,
        "add_sheet",
        json!({ "workbook_id": id, "sheet_name": "Summary" }),
    )
    .await);
    ok(&call(
        &client,
        "write_grid",
        json!({ "workbook_id": id, "sheet_name": "Summary", "start_cell": "A1", "rows": [
        ["x", "=SUMIF(Sheet1!A2:A4, A1, Sheet1!B2:B4)"],
        ["y", "=SUMIF(Sheet1!A2:A4, A2, Sheet1!B2:B4)"],
        ["first", "=Sheet1!B2"],
        ["named", "=SUM(Amts)"],
        ["other", "=SUMPRODUCT(Sheet1!B2:B4)"]
    ] }),
    )
    .await);

    // Before any save, reads compute what they can, and say why a value is missing.
    let read = call(
        &client,
        "read_cell",
        json!({ "workbook_id": id, "sheet_name": "Summary", "cell": "B1" }),
    )
    .await;
    assert_eq!(ok(&read)["data"]["value"]["cached"], json!(40.0));
    let read = call(
        &client,
        "read_cell",
        json!({ "workbook_id": id, "sheet_name": "Summary", "cell": "B5" }),
    )
    .await;
    let message = ok(&read)["message"].as_str().unwrap().to_string();
    assert!(message.contains("SUMPRODUCT is not computed"), "{message}");

    let saved = call(
        &client,
        "save_workbook",
        json!({ "workbook_id": id, "file_path": "budget.xlsx" }),
    )
    .await;
    let formulas = &ok(&saved)["data"]["formulas"];
    assert_eq!(formulas["computed"], json!(5));
    assert_eq!(formulas["not_computed"][0]["cell"], "Summary!B5");
    assert!(
        ok(&saved)["message"]
            .as_str()
            .unwrap()
            .contains("no computed value")
    );
    ok(&call(&client, "close_workbook", json!({ "workbook_id": id })).await);

    let opened = call(
        &client,
        "open_workbook",
        json!({ "file_path": "budget.xlsx" }),
    )
    .await;
    let id = ok(&opened)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    // E-6: a freshly opened workbook describes its data.
    let described = call(&client, "describe_workbook", json!({ "workbook_id": id })).await;
    assert_eq!(ok(&described)["data"]["sheets"][0]["dimensions"], "A1:B5");
    for (sheet, cell, expected) in [
        ("Sheet1", "B5", 60.0),
        ("Summary", "B1", 40.0),
        ("Summary", "B2", 20.0),
        ("Summary", "B3", 10.0),
        ("Summary", "B4", 60.0),
    ] {
        let read = call(
            &client,
            "read_cell",
            json!({ "workbook_id": id, "sheet_name": sheet, "cell": cell }),
        )
        .await;
        assert_eq!(
            ok(&read)["data"]["value"]["cached"],
            json!(expected),
            "{sheet}!{cell}"
        );
    }
    let unknown = call(
        &client,
        "read_cell",
        json!({ "workbook_id": id, "sheet_name": "Summary", "cell": "B5" }),
    )
    .await;
    let envelope = ok(&unknown);
    assert_eq!(envelope["data"]["value"]["computed"], json!(false));
    assert!(
        envelope["message"]
            .as_str()
            .unwrap()
            .contains("no computed value"),
        "{envelope}"
    );
    let csv = call(
        &client,
        "sheet_to_csv",
        json!({ "workbook_id": id, "sheet_name": "Summary" }),
    )
    .await;
    let envelope = ok(&csv);
    assert_eq!(envelope["data"]["not_computed"], json!(["B5"]));
    assert!(
        envelope["data"]["csv"]
            .as_str()
            .unwrap()
            .starts_with("x,40\r\ny,20\r\n")
    );

    client.cancel().await.unwrap();
}

#[tokio::test]
async fn read_only_workbooks_refuse_edits_but_allow_reads() {
    let root = tempfile::tempdir().unwrap();
    fixture(root.path());
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;
    let opened = call(
        &client,
        "open_workbook",
        json!({ "file_path": "input.xlsx", "read_only": true }),
    )
    .await;
    let id = ok(&opened)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    let write = call(&client, "write_cells", json!({ "workbook_id": id, "sheet_name": "Data", "cells": [{ "cell": "A1", "value": "x" }] })).await;
    assert_eq!(failed(&write)["data"]["category"], "engine_unsupported");
    ok(&call(
        &client,
        "manage_named_ranges",
        json!({ "workbook_id": id, "action": "list" }),
    )
    .await);
    ok(&call(
        &client,
        "read_cell",
        json!({ "workbook_id": id, "sheet_name": "Data", "cell": "A1" }),
    )
    .await);
    client.cancel().await.unwrap();
}

#[tokio::test]
async fn single_cell_ranges_and_formats_set_this_session_read_back() {
    let root = tempfile::tempdir().unwrap();
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;
    let id = new_workbook(&client).await;
    ok(&call(&client, "set_cell_format", json!({ "workbook_id": id, "sheet_name": "Sheet1", "range": "A1:B1", "bold": true, "background_color": "#4472C4" })).await);
    let format = call(
        &client,
        "read_cell_format",
        json!({ "workbook_id": id, "sheet_name": "Sheet1", "cell": "A1" }),
    )
    .await;
    assert_eq!(
        ok(&format)["data"]["format"],
        json!({ "bold": true, "background_color": "#4472C4" })
    );
    ok(&call(&client, "copy_format", json!({ "workbook_id": id, "sheet_name": "Sheet1", "source_range": "A1", "target_ranges": ["D1"] })).await);
    ok(&call(
        &client,
        "save_workbook",
        json!({ "workbook_id": id, "file_path": "formats.xlsx" }),
    )
    .await);
    let format = call(
        &client,
        "read_cell_format",
        json!({ "workbook_id": id, "sheet_name": "Sheet1", "cell": "A1" }),
    )
    .await;
    assert_eq!(ok(&format)["data"]["format"]["bold"], json!(true));

    // Writing into the formatted cells of the saved file keeps their format.
    let opened = call(
        &client,
        "open_workbook",
        json!({ "file_path": "formats.xlsx" }),
    )
    .await;
    let reopened = ok(&opened)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    ok(&call(&client, "write_cells", json!({ "workbook_id": reopened, "sheet_name": "Sheet1", "cells": [{ "cell": "A1", "value": 42 }, { "cell": "D1", "value": "copied" }] })).await);
    ok(&call(
        &client,
        "save_workbook",
        json!({ "workbook_id": reopened, "file_path": "formats-edited.xlsx" }),
    )
    .await);
    let opened = call(
        &client,
        "open_workbook",
        json!({ "file_path": "formats-edited.xlsx" }),
    )
    .await;
    let edited = ok(&opened)["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    for cell in ["A1", "B1", "D1"] {
        let format = call(
            &client,
            "read_cell_format",
            json!({ "workbook_id": edited, "sheet_name": "Sheet1", "cell": cell }),
        )
        .await;
        assert_eq!(
            ok(&format)["data"]["format"],
            json!({ "bold": true, "background_color": "#4472C4" }),
            "{cell}"
        );
    }
    client.cancel().await.unwrap();
}

#[tokio::test]
async fn no_tool_schema_uses_a_bare_true_for_items() {
    fn walk(value: &Value, path: &str, found: &mut Vec<String>) {
        match value {
            Value::Object(map) => {
                for (k, v) in map {
                    if k == "items" && v.is_boolean() {
                        found.push(path.to_string());
                    }
                    walk(v, &format!("{path}/{k}"), found);
                }
            }
            Value::Array(items) => {
                for (i, v) in items.iter().enumerate() {
                    walk(v, &format!("{path}/{i}"), found);
                }
            }
            _ => {}
        }
    }
    let root = tempfile::tempdir().unwrap();
    let client = connect(root.path(), ClientLifecycleMode::Initialize).await;
    let tools = client.list_tools(Default::default()).await.unwrap().tools;
    let mut found = Vec::new();
    for tool in &tools {
        walk(
            &Value::Object((*tool.input_schema).clone()),
            tool.name.as_ref(),
            &mut found,
        );
    }
    assert!(found.is_empty(), "boolean items in: {found:?}");
    client.cancel().await.unwrap();
}

#[tokio::test]
async fn started_from_the_file_system_root_without_a_root_no_file_is_allowed() {
    let mut command = Command::new(env!("CARGO_BIN_EXE_excel-mcp-server"));
    command.current_dir("/").env_remove("EXCEL_MCP_ROOTS");
    let transport = TokioChildProcess::new(command).expect("spawn excel MCP server");
    let client: Client = tokio::time::timeout(
        Duration::from_secs(10),
        ().serve_with_lifecycle(transport, ClientLifecycleMode::Initialize),
    )
    .await
    .expect("handshake timed out")
    .expect("handshake failed");

    let tmp = tempfile::tempdir().unwrap();
    fixture(tmp.path());
    let path = tmp.path().join("input.xlsx").display().to_string();
    let refused = call(&client, "open_workbook", json!({ "file_path": path })).await;
    let envelope = failed(&refused);
    assert_eq!(envelope["data"]["category"], "permission_denied");
    let text = envelope.to_string();
    assert!(
        text.contains("--root") && text.contains("EXCEL_MCP_ROOTS"),
        "{text}"
    );
    // Workbooks in memory still work.
    let id = new_workbook(&client).await;
    let save = call(&client, "save_workbook", json!({ "workbook_id": id, "file_path": tmp.path().join("out.xlsx").display().to_string() })).await;
    assert_eq!(failed(&save)["data"]["category"], "permission_denied");
    assert!(!tmp.path().join("out.xlsx").exists());
    client.cancel().await.unwrap();
}
