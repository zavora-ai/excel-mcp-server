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
