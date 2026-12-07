use std::net::SocketAddr;
use std::path::PathBuf;
use std::sync::Arc;
use tokio::sync::RwLock;

use excel_mcp_server::files::FileAccess;
use excel_mcp_server::server::ExcelMcpServer;
use excel_mcp_server::store::WorkbookStore;

const USAGE: &str = "\
Usage: excel-mcp-server [http] [--root DIR]...

Serves the Excel MCP tools over stdio, or over Streamable HTTP with `http`.

Options:
  --root DIR   A directory the tools may read and write. Repeat for several.
               Defaults to EXCEL_MCP_ROOTS (a PATH-style list), then the
               current working directory. Started from / with neither,
               the server allows no directory and file tools refuse.
  -h, --help   Show this help.
  -V, --version

Environment:
  EXCEL_MCP_ROOTS            Root directories when no --root is given.
  EXCEL_MCP_MAX_FILE_BYTES   Largest workbook or image read (default 104857600).
  RUST_LOG                   Log level written to stderr (default info).
  BIND_ADDRESS               HTTP listen address (default 127.0.0.1:8080).
  EXCEL_MCP_AUTH_TOKEN       Bearer token every HTTP request must carry. Required
                             when BIND_ADDRESS is not a loopback address.
  EXCEL_MCP_ALLOWED_ORIGINS  Comma-separated browser origins allowed over HTTP,
                             e.g. https://app.example.com:443. Requests from any
                             other Origin are refused with 403.
  EXCEL_MCP_ALLOWED_HOSTS    Comma-separated Host values accepted over HTTP
                             (default: localhost, 127.0.0.1, ::1).
  WEB_CLIENT_DIR             Static files served next to /mcp (default ./web-client).
";

struct Args {
    http: bool,
    roots: Vec<PathBuf>,
}

fn parse_args() -> Result<Option<Args>, String> {
    let mut args = Args {
        http: false,
        roots: Vec::new(),
    };
    let mut iter = std::env::args().skip(1);
    while let Some(arg) = iter.next() {
        match arg.as_str() {
            "http" | "--http" => args.http = true,
            "stdio" | "--stdio" => args.http = false,
            "--root" => {
                let dir = iter.next().ok_or("--root needs a directory")?;
                args.roots.push(PathBuf::from(dir));
            }
            "-h" | "--help" => {
                print!("{USAGE}");
                return Ok(None);
            }
            "-V" | "--version" => {
                println!("{} {}", env!("CARGO_PKG_NAME"), env!("CARGO_PKG_VERSION"));
                return Ok(None);
            }
            other => match other.strip_prefix("--root=") {
                Some(dir) => args.roots.push(PathBuf::from(dir)),
                None => return Err(format!("unknown argument '{other}'\n\n{USAGE}")),
            },
        }
    }
    Ok(Some(args))
}

#[tokio::main]
async fn main() {
    // RUST_LOG picks the level (e.g. RUST_LOG=warn); info by default.
    let filter = tracing_subscriber::EnvFilter::try_from_default_env()
        .unwrap_or_else(|_| tracing_subscriber::EnvFilter::new("info"));
    tracing_subscriber::fmt()
        .with_env_filter(filter)
        .with_writer(std::io::stderr)
        .with_ansi(false)
        .init();

    let args = match parse_args() {
        Ok(Some(args)) => args,
        Ok(None) => return,
        Err(message) => {
            eprintln!("{message}");
            std::process::exit(2);
        }
    };

    if let Err(e) = run(args).await {
        tracing::error!("Fatal error: {:?}", e);
        std::process::exit(1);
    }
}

async fn run(args: Args) -> anyhow::Result<()> {
    let files = if args.roots.is_empty() {
        FileAccess::from_env()
    } else {
        FileAccess::new(&args.roots).and_then(FileAccess::with_limits_from_env)
    };
    match &files {
        Ok(files) => tracing::info!(roots = %files.describe_roots(), "file access confined"),
        // Started anyway: in-memory workbooks still work, and every file tool explains how to
        // name a root, which a client that launched the server from `/` can act on.
        Err(e) => tracing::warn!(error = %e, "no directory is allowed; file tools will fail"),
    }
    let store = Arc::new(RwLock::new(WorkbookStore::from_file_access_result(files)));

    if args.http {
        run_http(store).await
    } else {
        run_stdio(store).await
    }
}

/// Stdio transport — for CLI-based MCP clients (Claude Desktop, Cursor, Kiro, etc.)
async fn run_stdio(store: Arc<RwLock<WorkbookStore>>) -> anyhow::Result<()> {
    use rmcp::{ServiceExt, transport::stdio};

    tracing::info!("Excel MCP Server starting on stdio");

    let service = ExcelMcpServer::new(store)
        .serve(stdio())
        .await
        .inspect_err(|e| tracing::error!("Failed to start MCP service: {:?}", e))?;

    service.waiting().await?;
    Ok(())
}

fn env_list(name: &str) -> Vec<String> {
    std::env::var(name)
        .map(|value| {
            value
                .split(',')
                .map(str::trim)
                .filter(|v| !v.is_empty())
                .map(str::to_string)
                .collect()
        })
        .unwrap_or_default()
}

/// Rejects requests that do not carry `Authorization: Bearer <token>`.
async fn require_bearer(
    axum::extract::State(token): axum::extract::State<Arc<str>>,
    request: axum::extract::Request,
    next: axum::middleware::Next,
) -> axum::response::Response {
    use axum::http::{StatusCode, header};
    use axum::response::IntoResponse;

    let presented = request
        .headers()
        .get(header::AUTHORIZATION)
        .and_then(|v| v.to_str().ok())
        // The auth scheme is case-insensitive (RFC 9110 section 11.1).
        .and_then(|v| v.split_once(' '))
        .filter(|(scheme, _)| scheme.eq_ignore_ascii_case("bearer"))
        .map(|(_, token)| token.trim().as_bytes())
        .unwrap_or_default();
    // Compared without an early exit so response timing does not reveal the token.
    let expected = token.as_bytes();
    let matches = presented.len() == expected.len()
        && presented
            .iter()
            .zip(expected)
            .fold(0u8, |acc, (a, b)| acc | (a ^ b))
            == 0;
    if matches {
        next.run(request).await
    } else {
        (
            StatusCode::UNAUTHORIZED,
            [(header::WWW_AUTHENTICATE, "Bearer")],
            "missing or invalid bearer token",
        )
            .into_response()
    }
}

/// Streamable HTTP transport — for web-based MCP clients
async fn run_http(store: Arc<RwLock<WorkbookStore>>) -> anyhow::Result<()> {
    use rmcp::transport::streamable_http_server::{
        StreamableHttpServerConfig, StreamableHttpService, session::local::LocalSessionManager,
    };

    let bind = std::env::var("BIND_ADDRESS").unwrap_or_else(|_| "127.0.0.1:8080".to_string());
    let addr: SocketAddr = bind
        .parse()
        .map_err(|e| anyhow::anyhow!("BIND_ADDRESS '{bind}' is not an address: {e}"))?;
    let token = std::env::var("EXCEL_MCP_AUTH_TOKEN")
        .ok()
        .filter(|t| !t.trim().is_empty());
    if !addr.ip().is_loopback() && token.is_none() {
        anyhow::bail!(
            "refusing to listen on {addr} without authentication: set EXCEL_MCP_AUTH_TOKEN, \
             or bind to a loopback address"
        );
    }
    let origins = env_list("EXCEL_MCP_ALLOWED_ORIGINS");
    let hosts = env_list("EXCEL_MCP_ALLOWED_HOSTS");

    let ct = tokio_util::sync::CancellationToken::new();
    let mut config = StreamableHttpServerConfig::default()
        .with_cancellation_token(ct.child_token())
        // A present Origin must be on the allowlist (empty by default), so a web page the user
        // visits cannot drive the server; clients that send no Origin are unaffected.
        .with_allowed_origins(origins.clone())
        .enforce_origin_validation();
    if !hosts.is_empty() {
        config = config.with_allowed_hosts(hosts);
    }

    // One store for the process: under the 2026-07-28 protocol every request is served by a
    // fresh handler instance, and a workbook_id must still resolve in later requests.
    let server = ExcelMcpServer::new(store);
    let mcp_service = StreamableHttpService::new(
        move || Ok(server.clone()),
        LocalSessionManager::default().into(),
        config,
    );

    let mut router = axum::Router::new().nest_service("/mcp", mcp_service);
    if let Some(token) = token {
        router = router.layer(axum::middleware::from_fn_with_state(
            Arc::<str>::from(token),
            require_bearer,
        ));
    }

    // Serve static web client from ./web-client/ if it exists
    let web_dir = std::path::PathBuf::from(
        std::env::var("WEB_CLIENT_DIR").unwrap_or_else(|_| "./web-client".to_string()),
    );
    if web_dir.exists() {
        tracing::info!("Serving web client from {}", web_dir.display());
        router = router.fallback_service(
            tower_http::services::ServeDir::new(&web_dir).append_index_html_on_directories(true),
        );
    }

    if !origins.is_empty() {
        use tower_http::cors::{AllowHeaders, AllowOrigin, CorsLayer};
        let allowed: Vec<axum::http::HeaderValue> =
            origins.iter().filter_map(|o| o.parse().ok()).collect();
        router = router.layer(
            CorsLayer::new()
                .allow_origin(AllowOrigin::list(allowed))
                .allow_methods([
                    axum::http::Method::GET,
                    axum::http::Method::POST,
                    axum::http::Method::DELETE,
                ])
                .allow_headers(AllowHeaders::mirror_request())
                .expose_headers([axum::http::HeaderName::from_static("mcp-session-id")]),
        );
    }

    let listener = tokio::net::TcpListener::bind(addr).await?;
    tracing::info!(
        "Excel MCP Server listening on http://{}/mcp",
        listener.local_addr()?
    );

    axum::serve(listener, router)
        .with_graceful_shutdown(async move {
            let _ = tokio::signal::ctrl_c().await;
            tracing::info!("Shutting down...");
            ct.cancel();
        })
        .await?;

    Ok(())
}
