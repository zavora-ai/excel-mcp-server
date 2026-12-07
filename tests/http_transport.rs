//! The Streamable HTTP transport: workbook handles survive stateless 2026-07-28 requests,
//! browser origins are refused unless allowed, and a configured bearer token is enforced.

use std::path::Path;
use std::time::Duration;

use serde_json::{Value, json};
use tokio::io::{AsyncBufReadExt, AsyncReadExt, AsyncWriteExt, BufReader};
use tokio::net::TcpStream;
use tokio::process::{Child, Command};

struct Server {
    child: Child,
    addr: String,
}

impl Drop for Server {
    fn drop(&mut self) {
        let _ = self.child.start_kill();
    }
}

/// Start the server on a port the OS picks, and read the address it reports.
async fn start(root: &Path, env: &[(&str, &str)]) -> Server {
    let mut command = Command::new(env!("CARGO_BIN_EXE_excel-mcp-server"));
    command
        .arg("http")
        .arg("--root")
        .arg(root)
        .env("BIND_ADDRESS", "127.0.0.1:0")
        .env_remove("EXCEL_MCP_AUTH_TOKEN")
        .env_remove("EXCEL_MCP_ALLOWED_ORIGINS")
        .stderr(std::process::Stdio::piped())
        .kill_on_drop(true);
    for (key, value) in env {
        command.env(key, value);
    }
    let mut child = command.spawn().expect("spawn HTTP server");
    let stderr = child.stderr.take().expect("server stderr");
    let mut lines = BufReader::new(stderr).lines();
    let addr = tokio::time::timeout(Duration::from_secs(20), async {
        while let Some(line) = lines.next_line().await.expect("read server log") {
            if let Some(rest) = line.split("listening on http://").nth(1) {
                return rest.trim_end_matches("/mcp").trim().to_string();
            }
        }
        panic!("HTTP server exited before listening");
    })
    .await
    .expect("HTTP server did not start");
    // Keep draining the log so the server never blocks on a full pipe.
    tokio::spawn(async move { while let Ok(Some(_)) = lines.next_line().await {} });
    Server { child, addr }
}

/// POST a 2026-07-28 request and return the HTTP status and the JSON-RPC message, if any.
async fn post(
    server: &Server,
    id: u64,
    method: &str,
    name: Option<&str>,
    params: Value,
    extra_headers: &[(&str, &str)],
) -> (u16, Option<Value>) {
    let mut params = params;
    params["_meta"] = json!({
        "io.modelcontextprotocol/protocolVersion": "2026-07-28",
        "io.modelcontextprotocol/clientInfo": { "name": "http-test", "version": "1.0.0" },
        "io.modelcontextprotocol/clientCapabilities": {}
    });
    let body =
        json!({ "jsonrpc": "2.0", "id": id, "method": method, "params": params }).to_string();
    let mut request = format!(
        "POST /mcp HTTP/1.1\r\nHost: {}\r\nContent-Type: application/json\r\n\
         Accept: application/json, text/event-stream\r\nMCP-Protocol-Version: 2026-07-28\r\n\
         Mcp-Method: {method}\r\nContent-Length: {}\r\nConnection: close\r\n",
        server.addr,
        body.len()
    );
    if let Some(name) = name {
        request.push_str(&format!("Mcp-Name: {name}\r\n"));
    }
    for (key, value) in extra_headers {
        request.push_str(&format!("{key}: {value}\r\n"));
    }
    request.push_str("\r\n");
    request.push_str(&body);

    let mut stream = TcpStream::connect(&server.addr).await.unwrap();
    stream.write_all(request.as_bytes()).await.unwrap();
    let mut raw = Vec::new();
    tokio::time::timeout(Duration::from_secs(10), stream.read_to_end(&mut raw))
        .await
        .expect("response timed out")
        .unwrap();
    let raw = String::from_utf8_lossy(&raw);
    let status: u16 = raw
        .split_whitespace()
        .nth(1)
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    // The body is either one JSON object or an SSE stream of `data:` lines; the response is
    // the message carrying this request's id.
    let message = raw
        .lines()
        .filter_map(|line| {
            let line = line.trim();
            let json = line.strip_prefix("data:").map(str::trim).unwrap_or(line);
            serde_json::from_str::<Value>(json).ok()
        })
        .find(|v| v.get("id") == Some(&json!(id)));
    (status, message)
}

fn fixture(dir: &Path) {
    let mut wb = zavora_xlsx::Workbook::new();
    wb.worksheet(0).unwrap().set_name("Data").unwrap();
    wb.save(dir.join("input.xlsx")).unwrap();
}

#[tokio::test]
async fn workbook_handles_resolve_across_stateless_requests() {
    let root = tempfile::tempdir().unwrap();
    fixture(root.path());
    let server = start(root.path(), &[]).await;

    let (status, opened) = post(
        &server,
        1,
        "tools/call",
        Some("open_workbook"),
        json!({ "name": "open_workbook", "arguments": { "file_path": "input.xlsx" } }),
        &[],
    )
    .await;
    assert_eq!(status, 200);
    let opened = opened.expect("open_workbook response");
    let envelope = &opened["result"]["structuredContent"];
    assert_eq!(envelope["status"], "success", "{opened}");
    let id = envelope["data"]["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();

    // A separate request, served by a separate handler instance.
    let (status, listed) = post(
        &server,
        2,
        "tools/call",
        Some("list_sheets"),
        json!({ "name": "list_sheets", "arguments": { "workbook_id": id } }),
        &[],
    )
    .await;
    assert_eq!(status, 200);
    let listed = listed.expect("list_sheets response");
    assert_eq!(
        listed["result"]["structuredContent"]["data"][0]["name"], "Data",
        "{listed}"
    );
}

#[tokio::test]
async fn browser_origins_are_refused_unless_allowed() {
    let root = tempfile::tempdir().unwrap();
    let server = start(root.path(), &[]).await;
    let list = json!({});

    let (status, _) = post(
        &server,
        1,
        "tools/list",
        None,
        list.clone(),
        &[("Origin", "https://attacker.example")],
    )
    .await;
    assert_eq!(status, 403);

    let (status, message) = post(&server, 2, "tools/list", None, list.clone(), &[]).await;
    assert_eq!(status, 200);
    assert!(message.unwrap()["result"]["tools"].is_array());
    drop(server);

    let allowed = start(
        root.path(),
        &[("EXCEL_MCP_ALLOWED_ORIGINS", "https://app.example:443")],
    )
    .await;
    let (status, _) = post(
        &allowed,
        3,
        "tools/list",
        None,
        list,
        &[("Origin", "https://app.example")],
    )
    .await;
    assert_eq!(status, 200);
}

#[tokio::test]
async fn a_configured_bearer_token_is_required() {
    let root = tempfile::tempdir().unwrap();
    let server = start(root.path(), &[("EXCEL_MCP_AUTH_TOKEN", "s3cret-token")]).await;

    let (status, _) = post(&server, 1, "tools/list", None, json!({}), &[]).await;
    assert_eq!(status, 401);
    let (status, _) = post(
        &server,
        2,
        "tools/list",
        None,
        json!({}),
        &[("Authorization", "Bearer wrong-token!")],
    )
    .await;
    assert_eq!(status, 401);
    let (status, message) = post(
        &server,
        3,
        "tools/list",
        None,
        json!({}),
        &[("Authorization", "Bearer s3cret-token")],
    )
    .await;
    assert_eq!(status, 200);
    assert!(message.unwrap()["result"]["tools"].is_array());
    // The scheme is case-insensitive (RFC 9110).
    let (status, _) = post(
        &server,
        4,
        "tools/list",
        None,
        json!({}),
        &[("Authorization", "bearer s3cret-token")],
    )
    .await;
    assert_eq!(status, 200);
}

#[tokio::test]
async fn listening_beyond_loopback_requires_a_token() {
    let root = tempfile::tempdir().unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_excel-mcp-server"))
        .arg("http")
        .arg("--root")
        .arg(root.path())
        .env("BIND_ADDRESS", "0.0.0.0:0")
        .env_remove("EXCEL_MCP_AUTH_TOKEN")
        .output()
        .await
        .unwrap();
    assert!(!output.status.success());
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stderr.contains("EXCEL_MCP_AUTH_TOKEN"), "{stderr}");
}
