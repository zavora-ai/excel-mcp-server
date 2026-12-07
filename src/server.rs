//! ExcelMcpServer — 93 MCP tools and workbook resources backed by zavora-xlsx.

use std::sync::{Arc, LazyLock};
use tokio::sync::RwLock;

use rmcp::{
    ErrorData, RoleServer, ServerHandler,
    handler::server::wrapper::Parameters,
    model::{
        CacheScope, CallToolResult, Implementation, JsonObject, ListResourceTemplatesResult,
        ListResourcesResult, ListToolsResult, PaginatedRequestParams, ProtocolVersion,
        ReadResourceRequestParams, ReadResourceResponse, ServerCapabilities, ServerConfig,
    },
    service::RequestContext,
    tool, tool_handler, tool_router,
};

use crate::store::WorkbookStore;
use crate::tools;
use crate::types::inputs::*;
use crate::types::responses::{ErrorCategory, error};

/// How long a client may cache the tool list. The list is fixed for the life of the process.
const TOOL_LIST_TTL_MS: u64 = 60 * 60 * 1000;

#[derive(Debug, Clone)]
pub struct ExcelMcpServer {
    store: Arc<RwLock<WorkbookStore>>,
    /// Store settings as shown in the server instructions, read once at construction.
    roots: Option<String>,
    capacity: usize,
    ttl_minutes: u64,
}

impl ExcelMcpServer {
    /// A server over `store`. HTTP deployments share one store across every request, because
    /// a workbook handle must resolve in calls that arrive on different connections.
    pub fn new(store: Arc<RwLock<WorkbookStore>>) -> Self {
        let (roots, capacity, ttl) = match store.try_read() {
            Ok(s) => (
                s.files().ok().map(crate::files::FileAccess::describe_roots),
                s.max_capacity(),
                s.ttl(),
            ),
            Err(_) => (
                None,
                crate::store::DEFAULT_MAX_CAPACITY,
                crate::store::DEFAULT_TTL,
            ),
        };
        Self {
            store,
            roots,
            capacity,
            ttl_minutes: ttl.as_secs() / 60,
        }
    }

    fn instructions(&self) -> String {
        let roots = self.roots.as_deref().map_or_else(
            || {
                " (none is configured yet, so file tools refuse until the server is restarted \
                 with --root DIR or EXCEL_MCP_ROOTS)"
                    .to_string()
            },
            |r| format!(" ({r})"),
        );
        format!(
            "Excel workbook server powered by zavora-xlsx.\n\
             Workflow: create_workbook or open_workbook returns a workbook_id; pass it to every \
             other tool; save_workbook writes the file; close_workbook frees the slot. Handles \
             live only in this server process: at most {cap} workbooks are open at once, and a \
             workbook untouched for {ttl} minutes is discarded with its unsaved changes.\n\
             Files are read and written only inside the server's root directories{roots}; \
             relative paths resolve against the first root. Saving over an existing file needs \
             overwrite: true, except when saving back to the file the workbook came from.\n\
             Strings starting with '=' are written as formulas, and formulas are recalculated \
             on save. Every tool returns a JSON envelope {{status, message, data}} as \
             structured content; failed calls set isError and explain how to recover.\n\
             Open workbooks and their sheets are also resources: \
             excel://workbooks/{{workbook_id}} (JSON) and \
             excel://workbooks/{{workbook_id}}/sheets/{{sheet_index}} (CSV).",
            cap = self.capacity,
            ttl = self.ttl_minutes,
        )
    }
}

/// JSON Schema of the envelope every tool returns as structured content.
pub fn envelope_schema() -> Arc<JsonObject> {
    static SCHEMA: LazyLock<Arc<JsonObject>> = LazyLock::new(|| {
        let schema = serde_json::json!({
            "type": "object",
            "properties": {
                "status": {
                    "type": "string",
                    "enum": ["success", "error"],
                    "description": "Whether the call succeeded."
                },
                "message": {
                    "type": "string",
                    "description": "One-line summary of what happened."
                },
                "data": {
                    "description": "On success, the tool's result. On error, an object with \
                        category, description and suggestion."
                }
            },
            "required": ["status", "message"]
        });
        match schema {
            serde_json::Value::Object(map) => Arc::new(map),
            _ => Arc::new(JsonObject::new()),
        }
    });
    Arc::clone(&SCHEMA)
}

fn unexpected_error(e: anyhow::Error) -> String {
    error(
        ErrorCategory::InvalidInput,
        &format!("The call could not be completed: {e}"),
        "Check the arguments against the tool's input schema and retry.",
    )
}

/// Turn a tool's JSON envelope into a result: structured content, a text copy for older
/// clients, and `isError` when the envelope reports a failure.
fn into_result(json: String) -> CallToolResult {
    match serde_json::from_str::<serde_json::Value>(&json) {
        Ok(value) if value["status"] == "error" => CallToolResult::structured_error(value),
        Ok(value) => CallToolResult::structured(value),
        Err(_) => CallToolResult::success(vec![rmcp::model::ContentBlock::text(json)]),
    }
}

/// Run a synchronous tool body, converting a panic into an error result.
///
/// A panic would otherwise leave the request unanswered; the workbook it was editing may be
/// partly changed, which the error says.
fn run_tool(body: impl FnOnce() -> anyhow::Result<String>) -> CallToolResult {
    match std::panic::catch_unwind(std::panic::AssertUnwindSafe(body)) {
        Ok(Ok(json)) => into_result(json),
        Ok(Err(e)) => into_result(unexpected_error(e)),
        Err(panic) => {
            let detail = panic
                .downcast_ref::<&str>()
                .map(|s| (*s).to_string())
                .or_else(|| panic.downcast_ref::<String>().cloned())
                .unwrap_or_default();
            tracing::error!(panic = %detail, "tool panicked");
            into_result(error(
                ErrorCategory::IoError,
                &format!("Internal error while running the tool: {detail}"),
                "The workbook may be partly modified. Re-read it before continuing, or close \
                 and reopen it.",
            ))
        }
    }
}

macro_rules! tool_fn {
    ($store:expr, $module:path, $input:expr) => {{
        let mut store = $store.write().await;
        let input = $input;
        run_tool(|| $module(&mut store, input))
    }};
}

/// Like `tool_fn!`, for a tool that changes a workbook: a workbook opened read-only is
/// refused before the tool runs, rather than accepting edits it can never save.
macro_rules! edit_fn {
    ($store:expr, $module:path, $input:expr) => {
        edit_fn!($store, $module, $input, false)
    };
    // `$reads`: this call only reads (a tool's "list" or "read" action), so it is allowed.
    ($store:expr, $module:path, $input:expr, $reads:expr) => {{
        let reads: bool = $reads;
        let mut store = $store.write().await;
        let input = $input;
        if !reads && let Some(refusal) = read_only_refusal(&mut store, &input.workbook_id) {
            return into_result(refusal);
        }
        run_tool(|| $module(&mut store, input))
    }};
}

/// The error for an edit to a workbook opened with `read_only: true`, if `id` is one.
fn read_only_refusal(store: &mut WorkbookStore, id: &str) -> Option<String> {
    store.get(id).filter(|e| e.read_only).map(|_| {
        error(
            ErrorCategory::EngineUnsupported,
            "This workbook was opened read-only, so it cannot be changed",
            "Reopen the file with open_workbook and read_only: false to edit and save it.",
        )
    })
}

#[tool_router]
impl ExcelMcpServer {
    // ── Workbook lifecycle (4) ──

    #[tool(
        description = "Create a new empty workbook in memory and return its workbook_id. The workbook is discarded after 30 minutes without use unless saved; at most 10 are open at once.",
        title = "Create Workbook",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn create_workbook(&self, _p: Parameters<CreateWorkbookInput>) -> CallToolResult {
        let mut store = self.store.write().await;
        run_tool(|| tools::workbook::create_workbook(&mut store))
    }

    #[tool(
        description = "Open an .xlsx/.xlsm file inside the server's root directories and return a workbook_id for the other tools. read_only opens faster but cannot be saved. Open workbooks expire after 30 minutes without use; at most 10 are open at once.",
        title = "Open Workbook",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn open_workbook(&self, Parameters(i): Parameters<OpenWorkbookInput>) -> CallToolResult {
        tool_fn!(self.store, tools::workbook::open_workbook, i)
    }

    #[tool(
        description = "Save a workbook to a file inside the server's root directories; the extension (.xlsx, .xlsm, .xltx, .xltm) picks the file type. Recalculates formulas first. Replacing an existing file requires overwrite: true unless it is the file the workbook was opened from or last saved to.",
        title = "Save Workbook",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn save_workbook(&self, Parameters(i): Parameters<SaveWorkbookInput>) -> CallToolResult {
        tool_fn!(self.store, tools::workbook::save_workbook, i)
    }

    #[tool(
        description = "Close a workbook and free its slot. Unsaved changes are discarded.",
        title = "Close Workbook",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn close_workbook(
        &self,
        Parameters(i): Parameters<CloseWorkbookInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::workbook::close_workbook, i)
    }

    // ── Workbook configuration (1) ──

    #[tool(
        description = "Configure workbook: set calc mode (auto/manual), active sheet, document properties (title, author, company)",
        title = "Configure Workbook",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn configure_workbook(
        &self,
        Parameters(i): Parameters<ConfigureWorkbookInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::configure_workbook, i)
    }

    // ── Sheet management (7) ──

    #[tool(
        description = "List all sheet names in a workbook",
        title = "List Sheets",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn list_sheets(&self, Parameters(i): Parameters<ListSheetsInput>) -> CallToolResult {
        tool_fn!(self.store, tools::sheets::list_sheets, i)
    }

    #[tool(
        description = "Get the dimensions of a sheet (used range, row count, column count)",
        title = "Get Sheet Dimensions",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn get_sheet_dimensions(
        &self,
        Parameters(i): Parameters<GetSheetDimensionsInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::sheets::get_sheet_dimensions, i)
    }

    #[tool(
        description = "Describe a workbook's structure including sheet names, dimensions, and sample data",
        title = "Describe Workbook",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn describe_workbook(
        &self,
        Parameters(i): Parameters<DescribeWorkbookInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::sheets::describe_workbook, i)
    }

    #[tool(
        description = "Add a new empty worksheet to a workbook",
        title = "Add Sheet",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_sheet(&self, Parameters(i): Parameters<AddSheetInput>) -> CallToolResult {
        edit_fn!(self.store, tools::sheets::add_sheet, i)
    }

    #[tool(
        description = "Rename an existing worksheet",
        title = "Rename Sheet",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn rename_sheet(&self, Parameters(i): Parameters<RenameSheetInput>) -> CallToolResult {
        edit_fn!(self.store, tools::sheets::rename_sheet, i)
    }

    #[tool(
        description = "Delete a worksheet from a workbook",
        title = "Delete Sheet",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn delete_sheet(&self, Parameters(i): Parameters<DeleteSheetInput>) -> CallToolResult {
        edit_fn!(self.store, tools::sheets::delete_sheet, i)
    }

    #[tool(
        description = "Move a worksheet to a different position in the workbook",
        title = "Move Sheet",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn move_worksheet(
        &self,
        Parameters(i): Parameters<MoveWorksheetInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::move_worksheet, i)
    }

    // ── Read (4) ──

    #[tool(
        description = "Read data from a worksheet with optional range and pagination",
        title = "Read Sheet",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn read_sheet(&self, Parameters(i): Parameters<ReadSheetInput>) -> CallToolResult {
        tool_fn!(self.store, tools::read::read_sheet, i)
    }

    #[tool(
        description = "Read a single cell's value, type, and formula",
        title = "Read Cell",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn read_cell(&self, Parameters(i): Parameters<ReadCellInput>) -> CallToolResult {
        tool_fn!(self.store, tools::read::read_cell, i)
    }

    #[tool(
        description = "Search for cells matching a value or pattern across sheets",
        title = "Search Cells",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn search_cells(&self, Parameters(i): Parameters<SearchCellsInput>) -> CallToolResult {
        tool_fn!(self.store, tools::read::search_cells, i)
    }

    #[tool(
        description = "Export a sheet as a CSV-formatted string",
        title = "Export Sheet as CSV",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn sheet_to_csv(&self, Parameters(i): Parameters<SheetToCsvInput>) -> CallToolResult {
        tool_fn!(self.store, tools::read::sheet_to_csv, i)
    }

    // ── Write (4) ──

    #[tool(
        description = "Write values to multiple cells. Strings starting with '=' are written as formulas with relative reference support. Numbers, booleans, ISO dates auto-detected. Use this for batch writes instead of write_formula for individual cells.",
        title = "Write Cells",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_cells(&self, Parameters(i): Parameters<WriteCellsInput>) -> CallToolResult {
        edit_fn!(self.store, tools::write::write_cells, i)
    }

    #[tool(
        description = "Write a row of values starting from a cell, filling rightward",
        title = "Write Row",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_row(&self, Parameters(i): Parameters<WriteRowInput>) -> CallToolResult {
        edit_fn!(self.store, tools::write::write_row, i)
    }

    #[tool(
        description = "Write a column of values starting from a cell, filling downward",
        title = "Write Column",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_column(&self, Parameters(i): Parameters<WriteColumnInput>) -> CallToolResult {
        edit_fn!(self.store, tools::write::write_column, i)
    }

    #[tool(
        description = "Write rich text (mixed bold/italic/color runs) to a cell",
        title = "Write Rich Text",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_rich_text(
        &self,
        Parameters(i): Parameters<WriteRichTextInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::write_rich_text, i)
    }

    // ── Formulas (1) ──

    #[tool(
        description = "Write a formula. Set formula_type to 'array' for CSE array formulas (cell = range), 'dynamic' for Excel 365 spill formulas, or omit for regular. Optional cached_result. For single formulas needing array or dynamic behavior. For regular formulas, prefer write_cells which auto-detects formulas.",
        title = "Write Formula",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_formula(
        &self,
        Parameters(i): Parameters<WriteFormulaConsolidatedInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::write_formula_consolidated, i)
    }

    // ── Cell operations (1) ──

    #[tool(
        description = "Manage a cell: action='blank' writes a formatted blank cell, action='clear' removes content and formatting",
        title = "Blank or Clear Cell",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn manage_cell(&self, Parameters(i): Parameters<ManageCellInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::manage_cell, i)
    }

    // ── Formatting (2) ──

    #[tool(
        description = "Apply formatting (bold, italic, colors, borders, number format, alignment) to a range of cells",
        title = "Format Cells",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_cell_format(
        &self,
        Parameters(i): Parameters<SetCellFormatInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::format::set_cell_format, i)
    }

    #[tool(
        description = "Merge a range of cells into a single cell",
        title = "Merge Cells",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn merge_cells(&self, Parameters(i): Parameters<MergeCellsInput>) -> CallToolResult {
        edit_fn!(self.store, tools::format::merge_cells, i)
    }

    // ── High-level formatting (7) ──

    #[tool(
        description = "Apply multiple formatting operations in one call. Each operation targets a range with formatting properties. Continues on failure and reports failures.",
        title = "Batch Format",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn batch_format(&self, Parameters(i): Parameters<BatchFormatInput>) -> CallToolResult {
        edit_fn!(self.store, tools::format::batch_format, i)
    }

    #[tool(
        description = "Apply a complete professional theme to a sheet. Themes: 'financial_professional' (dark blue headers, alternating rows), 'corporate' (gray headers, subtle borders), 'minimal' (bold headers, no colors). Specify header_rows and total_rows.",
        title = "Apply Theme",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn apply_theme(&self, Parameters(i): Parameters<ApplyThemeInput>) -> CallToolResult {
        edit_fn!(self.store, tools::format::apply_theme, i)
    }

    #[tool(
        description = "Copy formatting from a source range to one or more target ranges. Tiles source formatting if target is larger.",
        title = "Copy Format",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn copy_format(&self, Parameters(i): Parameters<CopyFormatInput>) -> CallToolResult {
        edit_fn!(self.store, tools::format::copy_format, i)
    }

    #[tool(
        description = "Apply a named style preset to a range. Presets: 'header' (bold white on blue), 'title' (bold 14pt), 'currency', 'percentage', 'date', 'number', 'text', 'accounting', 'total' (bold + top border). Supports comma-separated ranges.",
        title = "Apply Style Preset",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn apply_style(&self, Parameters(i): Parameters<ApplyStyleInput>) -> CallToolResult {
        edit_fn!(self.store, tools::format::apply_style, i)
    }

    #[tool(
        description = "Format a row as a table header: bold, white font, dark blue background, center alignment, freeze panes below, autofilter. Optional header_row, background_color, font_color overrides.",
        title = "Format Table Header",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn format_as_table_header(
        &self,
        Parameters(i): Parameters<FormatAsTableHeaderInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::format::format_as_table_header, i)
    }

    #[tool(
        description = "Apply table-like formatting to a range: header styling on first row, alternating row shading, thin borders. Styles: 'blue' (default), 'green', 'gray', 'orange'. Autofits columns.",
        title = "Format Range as Table",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn format_as_table_range(
        &self,
        Parameters(i): Parameters<FormatAsTableRangeInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::format::format_as_table_range, i)
    }

    #[tool(
        description = "Read formatting properties for cells in a range. Groups cells with identical formatting and reports ranges sharing each format. Returns bold, italic, font size/color, background, number format, alignment, borders.",
        title = "Describe Formatting",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn describe_formatting(
        &self,
        Parameters(i): Parameters<DescribeFormattingInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::read::describe_formatting, i)
    }

    // ── High-level writing (3) ──

    #[tool(
        description = "Write a 2D grid of data starting at a cell, filling rightward and downward. Auto-detects types: '=' prefix → formula, numbers, booleans, ISO dates. Continues on cell write failure and reports failures.",
        title = "Write Grid",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_grid(&self, Parameters(i): Parameters<WriteGridInput>) -> CallToolResult {
        edit_fn!(self.store, tools::write::write_grid, i)
    }

    #[tool(
        description = "Write a formula at a start cell and fill it rightward to an end column, adjusting relative column references. Accepts formula with or without leading '='. Preserves absolute ($) references. Returns error if start column >= end column.",
        title = "Fill Formula Across Row",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_row_range(
        &self,
        Parameters(i): Parameters<WriteRowRangeInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::write::write_row_range, i)
    }

    #[tool(
        description = "Copy formulas from a source column to multiple target columns across a row range, adjusting relative column references. Skips non-formula cells. Returns count of formulas cloned and columns filled.",
        title = "Clone Column Formulas",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn clone_column_formulas(
        &self,
        Parameters(i): Parameters<CloneColumnFormulasInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::write::clone_column_formulas, i)
    }

    // ── Row/column format (1) ──

    #[tool(
        description = "Apply formatting to an entire row or column. Set target='row' with identifier='5' or target='column' with identifier='B'.",
        title = "Format Row or Column",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_row_column_format(
        &self,
        Parameters(i): Parameters<SetRowColumnFormatInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_row_column_format, i)
    }

    // ── Dimensions (1) ──

    #[tool(
        description = "Set dimensions: target='column_width' (column+value), 'row_height' (row+value), 'column_range_width' (first_column+last_column+value), 'default_row_height' (value)",
        title = "Set Row and Column Sizes",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_dimensions(
        &self,
        Parameters(i): Parameters<SetDimensionsInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_dimensions, i)
    }

    // ── Layout (4) ──

    #[tool(
        description = "Freeze panes at a cell position so rows above and columns left remain visible while scrolling",
        title = "Freeze Panes",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn freeze_panes(&self, Parameters(i): Parameters<FreezePanesInput>) -> CallToolResult {
        edit_fn!(self.store, tools::layout::freeze_panes, i)
    }

    #[tool(
        description = "Auto-fit all column widths based on cell content",
        title = "Autofit Columns",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn autofit_columns(
        &self,
        Parameters(i): Parameters<AutofitColumnsInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::autofit_columns, i)
    }

    #[tool(
        description = "Set the selected/active cell in a sheet",
        title = "Set Selection",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_selection(&self, Parameters(i): Parameters<SetSelectionInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_selection, i)
    }

    #[tool(
        description = "Hide or unhide a row or column. Set target='row' or 'column', identifier='5' or 'B'.",
        title = "Hide or Show Rows and Columns",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_visibility(
        &self,
        Parameters(i): Parameters<SetVisibilityInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_visibility, i)
    }

    // ── Sheet settings (1) ──

    #[tool(
        description = "Configure sheet display: hidden, very_hidden, zoom, hide_gridlines, hide_headings, tab_color, right_to_left",
        title = "Sheet Display Settings",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_sheet_settings(
        &self,
        Parameters(i): Parameters<SetSheetSettingsInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_sheet_settings, i)
    }

    // ── Charts (1) ──

    #[tool(
        description = "Add a chart with full control: type (bar/column/line/pie/scatter/area/doughnut), multiple series with colors/labels/trendlines/markers, pivot source, position cell",
        title = "Add Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_chart(&self, Parameters(i): Parameters<AddChartEnhancedInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_chart_enhanced, i)
    }

    // ── Tables, CF, DV, Sparklines (4) ──

    #[tool(
        description = "Create an Excel Table with headers, autofilter, and style",
        title = "Add Table",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_table(&self, Parameters(i): Parameters<AddTableInput>) -> CallToolResult {
        edit_fn!(self.store, tools::tables::add_table, i)
    }

    #[tool(
        description = "Add conditional formatting: cell_value, color_scale_2, color_scale_3, data_bar, or icon_set",
        title = "Add Conditional Format",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_conditional_format(
        &self,
        Parameters(i): Parameters<AddConditionalFormatInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::conditional::add_conditional_format, i)
    }

    #[tool(
        description = "Add data validation: list, list_range, whole_number, decimal, date_range, text_length, or custom_formula",
        title = "Add Data Validation",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_data_validation(
        &self,
        Parameters(i): Parameters<AddDataValidationInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::validation::add_data_validation, i)
    }

    #[tool(
        description = "Add a sparkline (line, column, or win/loss) to a cell",
        title = "Add Sparkline",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_sparkline(&self, Parameters(i): Parameters<AddSparklineInput>) -> CallToolResult {
        edit_fn!(self.store, tools::sparklines::add_sparkline, i)
    }

    // ── Images (1) ──

    #[tool(
        description = "Embed a PNG or JPEG image into a worksheet at a specified cell",
        title = "Add Image",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_image(&self, Parameters(i): Parameters<AddImageInput>) -> CallToolResult {
        edit_fn!(self.store, tools::images::add_image, i)
    }

    // ── Pivot tables (1) ──

    #[tool(
        description = "Create a pivot table with row/column/value/filter fields, aggregation (sum/count/average/max/min), layout (compact/outline/tabular)",
        title = "Add Pivot Table",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_pivot_table(
        &self,
        Parameters(i): Parameters<AddPivotTableInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_pivot_table, i)
    }

    // ── Page setup (1) ──

    #[tool(
        description = "Configure page setup: landscape, paper_size, margins, fit_to_pages, print_scale, print_area, repeat_rows, header, footer, print_gridlines, center, page_breaks",
        title = "Page Setup",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_page_setup(&self, Parameters(i): Parameters<SetPageSetupInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_page_setup, i)
    }

    // ── Comments & links (2) ──

    #[tool(
        description = "Manage comments: action='add' (cell, text, author) or action='read' to list all comments",
        title = "Add or List Comments",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn manage_comments(
        &self,
        Parameters(i): Parameters<ManageCommentsInput>,
    ) -> CallToolResult {
        edit_fn!(
            self.store,
            tools::expanded::manage_comments,
            i,
            i.action == "read"
        )
    }

    #[tool(
        description = "Add a link: link_type='url' for external URLs, link_type='internal' for sheet references (e.g. 'Sheet2!A1')",
        title = "Add Hyperlink",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_link(&self, Parameters(i): Parameters<AddLinkInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_link, i)
    }

    // ── Named ranges (1) ──

    #[tool(
        description = "Manage defined names: action='add' (name, formula) or action='list' to show all",
        title = "Add or List Defined Names",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn manage_defined_names(
        &self,
        Parameters(i): Parameters<ManageDefinedNamesInput>,
    ) -> CallToolResult {
        edit_fn!(
            self.store,
            tools::expanded::manage_defined_names,
            i,
            i.action == "list"
        )
    }

    // ── Row/column manipulation (2) ──

    #[tool(
        description = "Insert or delete rows: action='insert' or 'delete', at_row (1-based), count",
        title = "Insert or Delete Rows",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn modify_rows(&self, Parameters(i): Parameters<ModifyRowsInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::modify_rows, i)
    }

    #[tool(
        description = "Insert or delete columns: action='insert' or 'delete', at_column (letter), count",
        title = "Insert or Delete Columns",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn modify_columns(
        &self,
        Parameters(i): Parameters<ModifyColumnsInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::modify_columns, i)
    }

    // ── Grouping (1) ──

    #[tool(
        description = "Group rows or columns into expandable outlines. target='rows' (start/end as numbers) or 'columns' (start/end as letters)",
        title = "Group Rows or Columns",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn group(&self, Parameters(i): Parameters<GroupInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::group_consolidated, i)
    }

    // ── Protection (1) ──

    #[tool(
        description = "Protect: target='sheet' (sheet_name, password), 'workbook' (password), or 'unprotect_range' (sheet_name, range, range_title, password)",
        title = "Protect Sheet or Workbook",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn protect(&self, Parameters(i): Parameters<ProtectInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::protect_consolidated, i)
    }

    // ── Autofilter (1) ──

    #[tool(
        description = "Set autofilter on a range. Optionally filter a specific column with filter_column and filter_values.",
        title = "Set Autofilter",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn manage_autofilter(
        &self,
        Parameters(i): Parameters<ManageAutofilterInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::manage_autofilter, i)
    }

    // ── Error suppression (1) ──

    #[tool(
        description = "Suppress Excel error indicators (green triangles) on a range for a specific error type",
        title = "Ignore Error Indicators",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn ignore_error(&self, Parameters(i): Parameters<IgnoreErrorInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::ignore_error, i)
    }

    // ── ChartEx charts (3) ──

    #[tool(
        description = "Add a waterfall chart (Excel 2016+ ChartEx). Points have category, value, and point_type (increase/decrease/total).",
        title = "Add Waterfall Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_waterfall_chart(
        &self,
        Parameters(i): Parameters<AddWaterfallChartInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_waterfall_chart, i)
    }

    #[tool(
        description = "Add a funnel chart (Excel 2016+ ChartEx). Points have category and value, rendered as a narrowing funnel.",
        title = "Add Funnel Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_funnel_chart(
        &self,
        Parameters(i): Parameters<AddFunnelChartInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_funnel_chart, i)
    }

    #[tool(
        description = "Add a treemap chart (Excel 2016+ ChartEx). Points have category, value, and optional color.",
        title = "Add Treemap Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_treemap_chart(
        &self,
        Parameters(i): Parameters<AddTreemapChartInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_treemap_chart, i)
    }

    // ── Shapes (1) ──

    #[tool(
        description = "Add a drawing shape (rectangle, rounded_rectangle, ellipse, triangle, diamond, arrow, callout, text_box) with optional text, fill, outline, and font settings.",
        title = "Add Shape",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_shape(&self, Parameters(i): Parameters<AddShapeInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_shape, i)
    }

    // ── Document properties (1) ──

    #[tool(
        description = "Set document properties: title, author, subject, description, keywords, category, company",
        title = "Set Document Properties",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_doc_properties(
        &self,
        Parameters(i): Parameters<SetDocPropertiesInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_doc_properties, i)
    }

    // ── New chart types (4) ──

    #[tool(
        description = "Add a sunburst chart (Excel 2016+ ChartEx). Hierarchical data with category labels and values.",
        title = "Add Sunburst Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_sunburst_chart(
        &self,
        Parameters(i): Parameters<AddSunburstChartInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_sunburst_chart, i)
    }

    #[tool(
        description = "Add a histogram chart (Excel 2016+ ChartEx). Raw data values with optional bin_count, bin_width, and pareto overlay.",
        title = "Add Histogram Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_histogram_chart(
        &self,
        Parameters(i): Parameters<AddHistogramChartInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_histogram_chart, i)
    }

    #[tool(
        description = "Add a box & whisker chart (Excel 2016+ ChartEx). Data sets with outliers, mean markers, and inner points options.",
        title = "Add Box and Whisker Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_box_whisker_chart(
        &self,
        Parameters(i): Parameters<AddBoxWhiskerChartInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_box_whisker_chart, i)
    }

    #[tool(
        description = "Add a filled map chart (Excel 2016+ ChartEx) from location names and values. map_level: 'country' or 'region'. The file carries no map shapes (no geography cache): Excel draws the regions from its online map service.",
        title = "Add Map Chart",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_map_chart(&self, Parameters(i): Parameters<AddMapChartInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_map_chart, i)
    }

    // ── Interactive controls (3) ──

    #[tool(
        description = "Not supported yet: always returns an engine_unsupported error, because the server cannot write a slicer Excel shows. Filter the source data, or add the slicer in Excel.",
        title = "Add Slicer",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_slicer(&self, Parameters(i): Parameters<AddSlicerInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_slicer, i)
    }

    #[tool(
        description = "Not supported yet: always returns an engine_unsupported error, because the server cannot write a timeline Excel shows. Group dates with add_pivot_table date_groups instead.",
        title = "Add Timeline",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_timeline(&self, Parameters(i): Parameters<AddTimelineInput>) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_timeline, i)
    }

    #[tool(
        description = "Add a legacy form control: control_type 'button', 'checkbox', 'spinner', 'dropdown', 'radio', 'scroll_bar', 'group_box' or 'label'. cell_link links the control's value to a cell; a dropdown takes its items from input_range (e.g. Sheet1!$A$2:$A$6).",
        title = "Add Form Control",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_form_control(
        &self,
        Parameters(i): Parameters<AddFormControlInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_form_control, i)
    }

    // ── Advanced save/open (2) ──

    #[tool(
        description = "Save workbook in different formats: 'xlsx' (default), 'template' (.xltx), 'encrypted' (password-protected), 'parallel' (fast compression). Formulas are recalculated before save.",
        title = "Save Workbook As",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn save_workbook_advanced(
        &self,
        Parameters(i): Parameters<SaveWorkbookAdvancedInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::expanded::save_workbook_advanced, i)
    }

    #[tool(
        description = "Open a password-protected (encrypted) Excel workbook",
        title = "Open Encrypted Workbook",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn open_workbook_encrypted(
        &self,
        Parameters(i): Parameters<OpenWorkbookEncryptedInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::expanded::open_workbook_encrypted, i)
    }

    // ── Named ranges CRUD (1) ──

    #[tool(
        description = "Manage named ranges: action='add' (name, formula), 'add_scoped' (name, formula, sheet_index), 'update' (name, formula), 'remove' (name, sheet_index), 'list'",
        title = "Manage Named Ranges",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn manage_named_ranges(
        &self,
        Parameters(i): Parameters<ManageNamedRangesInput>,
    ) -> CallToolResult {
        edit_fn!(
            self.store,
            tools::expanded::manage_named_ranges,
            i,
            i.action == "list"
        )
    }

    // ── Sheet metadata (1) ──

    #[tool(
        description = "Read sheet metadata: info='used_range', 'hyperlinks', 'merge_ranges', 'charts', or 'all'",
        title = "Read Sheet Metadata",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn read_sheet_metadata(
        &self,
        Parameters(i): Parameters<ReadSheetMetadataInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::expanded::read_sheet_metadata, i)
    }

    // ── Chart sheet (1) ──

    #[tool(
        description = "Add a dedicated chart-only sheet (no cells, just a chart). Specify chart_type, series or data_range, title.",
        title = "Add Chart Sheet",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_chart_sheet(
        &self,
        Parameters(i): Parameters<AddChartSheetInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_chart_sheet, i)
    }

    // ── Threaded comments (1) ──

    #[tool(
        description = "Not supported yet: always returns an engine_unsupported error, because Excel does not show the threads the server can write. Use manage_comments (action 'add') for a note.",
        title = "Add Threaded Comment",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_threaded_comment(
        &self,
        Parameters(i): Parameters<AddThreadedCommentInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_threaded_comment, i)
    }

    // ── Granular protection (1) ──

    #[tool(
        description = "Protect a sheet with granular options: allow_insert_rows, allow_delete_rows, allow_format_cells, allow_sort, etc. Optional password.",
        title = "Protect Sheet (Granular)",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn protect_sheet_advanced(
        &self,
        Parameters(i): Parameters<ProtectSheetAdvancedInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::protect_sheet_advanced, i)
    }

    // ── Custom properties (1) ──

    #[tool(
        description = "Set a custom document property. value_type: 'text' (default), 'number', 'integer', 'bool', 'datetime'.",
        title = "Set Custom Property",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_custom_property(
        &self,
        Parameters(i): Parameters<SetCustomPropertyInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_custom_property, i)
    }

    // ── Read enhancements (2) ──

    #[tool(
        description = "Read a single cell's comment (author and text). Returns null if no comment exists.",
        title = "Read Cell Comment",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn read_cell_comment(
        &self,
        Parameters(i): Parameters<ReadCellCommentInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::expanded::read_cell_comment, i)
    }

    #[tool(
        description = "Read a cell's format (bold, italic, colors, number format, etc.)",
        title = "Read Cell Format",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn read_cell_format(
        &self,
        Parameters(i): Parameters<ReadCellFormatInput>,
    ) -> CallToolResult {
        tool_fn!(self.store, tools::expanded::read_cell_format, i)
    }

    // ── Custom XML (1) ──

    #[tool(
        description = "Manage custom XML parts: action='add' (namespace, content) or action='read' (namespace)",
        title = "Add or Read Custom XML",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn manage_custom_xml(
        &self,
        Parameters(i): Parameters<ManageCustomXmlInput>,
    ) -> CallToolResult {
        edit_fn!(
            self.store,
            tools::expanded::manage_custom_xml,
            i,
            i.action == "read"
        )
    }

    // ── External connections (1) ──

    #[tool(
        description = "Add an external data connection (connection_string, command)",
        title = "Add Data Connection",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn add_connection(
        &self,
        Parameters(i): Parameters<AddConnectionInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::add_connection, i)
    }

    // ── SST optimization (1) ──

    #[tool(
        description = "Set the shared string table threshold for optimization. Lower values use more memory but faster writes.",
        title = "Set Shared String Threshold",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn set_sst_threshold(
        &self,
        Parameters(i): Parameters<SetSstThresholdInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::set_sst_threshold, i)
    }

    // ── JSON rows (1) ──

    #[tool(
        description = "Write JSON objects as rows. Each object's keys become column headers (if write_headers=true), values become cells. Auto-detects types.",
        title = "Write JSON Rows",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn write_json_rows(
        &self,
        Parameters(i): Parameters<WriteJsonRowsInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::expanded::write_json_rows, i)
    }

    // ── Data operations (9) ──

    #[tool(
        description = "Sort a range by one or more columns. Supports ascending/descending, numeric and string comparison, multi-key sorting. Note: formatting stays on cell positions — it does not move with the sorted data. Apply formatting after sorting if needed.",
        title = "Sort Range",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn sort_range(&self, Parameters(i): Parameters<SortRangeInput>) -> CallToolResult {
        edit_fn!(self.store, tools::data::sort_range, i)
    }

    #[tool(
        description = "Find and replace text in a sheet or range. Matches against displayed cell values (not formulas). Supports case-insensitive matching via match_case flag. Returns replacement count.",
        title = "Find and Replace",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn find_replace(&self, Parameters(i): Parameters<FindReplaceInput>) -> CallToolResult {
        edit_fn!(self.store, tools::data::find_replace, i)
    }

    #[tool(
        description = "Fill a series from seed values. Types: 'linear' (arithmetic progression from numeric seeds), 'date' (date interval continuation), 'copy' (cyclic repetition). Direction: 'down' (default) or 'right'.",
        title = "Fill Series",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn fill_series(&self, Parameters(i): Parameters<FillSeriesInput>) -> CallToolResult {
        edit_fn!(self.store, tools::data::fill_series, i)
    }

    #[tool(
        description = "Delete rows matching a condition. Operators: equals, not_equals, contains, greater_than, less_than, starts_with, ends_with, is_empty. Skips header row if has_header is true.",
        title = "Delete Matching Rows",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn delete_rows_where(
        &self,
        Parameters(i): Parameters<DeleteRowsWhereInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::data::delete_rows_where, i)
    }

    #[tool(
        description = "Copy a sheet with all values, formulas, and formatting. Returns new sheet name. Error if source not found or new name already exists.",
        title = "Copy Sheet",
        annotations(
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn copy_sheet(&self, Parameters(i): Parameters<CopySheetInput>) -> CallToolResult {
        edit_fn!(self.store, tools::sheets::copy_sheet, i)
    }

    #[tool(
        description = "Copy values, formulas, and formatting from a source range to a destination cell. Supports cross-sheet copy via destination_sheet parameter.",
        title = "Copy Range",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn copy_range(&self, Parameters(i): Parameters<CopyRangeInput>) -> CallToolResult {
        edit_fn!(self.store, tools::data::copy_range, i)
    }

    #[tool(
        description = "Transpose a range: rows become columns and columns become rows. If no destination_cell specified, writes back to source range origin. Returns original and transposed dimensions.",
        title = "Transpose Range",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn transpose_range(
        &self,
        Parameters(i): Parameters<TransposeRangeInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::data::transpose_range, i)
    }

    #[tool(
        description = "Remove duplicate rows keeping first occurrence. Compare specified columns, or all columns if none specified. Skips header row if has_header is true.",
        title = "Remove Duplicates",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn remove_duplicates(
        &self,
        Parameters(i): Parameters<RemoveDuplicatesInput>,
    ) -> CallToolResult {
        edit_fn!(self.store, tools::data::remove_duplicates, i)
    }

    #[tool(
        description = "Split each cell in a column by a delimiter, writing parts into consecutive columns to the right. Default delimiter is comma. Skips header row if has_header is true.",
        title = "Split Column",
        annotations(
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = false
        ),
        output_schema = envelope_schema()
    )]
    async fn split_column(&self, Parameters(i): Parameters<SplitColumnInput>) -> CallToolResult {
        edit_fn!(self.store, tools::data::split_column, i)
    }
}

#[tool_handler]
impl ServerHandler for ExcelMcpServer {
    fn get_info(&self) -> ServerConfig {
        ServerConfig::new(
            ServerCapabilities::builder()
                .enable_tools()
                .enable_resources()
                .build(),
        )
        .with_server_info(
            Implementation::new(env!("CARGO_PKG_NAME"), env!("CARGO_PKG_VERSION"))
                .with_title("Excel MCP Server")
                .with_description(env!("CARGO_PKG_DESCRIPTION"))
                .with_website_url(env!("CARGO_PKG_REPOSITORY")),
        )
        .with_instructions(self.instructions())
    }

    async fn list_tools(
        &self,
        _request: Option<PaginatedRequestParams>,
        context: RequestContext<RoleServer>,
    ) -> Result<ListToolsResult, ErrorData> {
        let mut result = ListToolsResult::with_all_items(Self::tool_router().list_all());
        // Cache hints exist only from 2026-07-28; older peers get the plain list.
        if context
            .protocol_version()
            .is_some_and(|version| version >= ProtocolVersion::V_2026_07_28)
        {
            result = result
                .with_ttl_ms(TOOL_LIST_TTL_MS)
                .with_cache_scope(CacheScope::Public);
        }
        Ok(result)
    }

    async fn list_resources(
        &self,
        _request: Option<PaginatedRequestParams>,
        _context: RequestContext<RoleServer>,
    ) -> Result<ListResourcesResult, ErrorData> {
        let mut store = self.store.write().await;
        Ok(ListResourcesResult::with_all_items(crate::resources::list(
            &mut store,
        )))
    }

    async fn list_resource_templates(
        &self,
        _request: Option<PaginatedRequestParams>,
        _context: RequestContext<RoleServer>,
    ) -> Result<ListResourceTemplatesResult, ErrorData> {
        Ok(ListResourceTemplatesResult::with_all_items(
            crate::resources::templates(),
        ))
    }

    async fn read_resource(
        &self,
        request: ReadResourceRequestParams,
        _context: RequestContext<RoleServer>,
    ) -> Result<ReadResourceResponse, ErrorData> {
        let mut store = self.store.write().await;
        crate::resources::read(&mut store, &request.uri).map(Into::into)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn error_envelopes_become_error_results_with_structured_content() {
        let result = into_result(error(ErrorCategory::NotFound, "missing", "open it first"));
        assert_eq!(result.is_error, Some(true));
        let envelope = result.structured_content.unwrap();
        assert_eq!(envelope["data"]["category"], "not_found");

        let ok = into_result(crate::types::responses::success_no_data("done"));
        assert_eq!(ok.is_error, Some(false));
        assert_eq!(ok.structured_content.unwrap()["status"], "success");
    }

    #[test]
    fn a_panicking_tool_returns_an_error_result_instead_of_no_answer() {
        let result = run_tool(|| panic!("index out of bounds"));
        assert_eq!(result.is_error, Some(true));
        let envelope = result.structured_content.unwrap();
        assert!(
            envelope["message"]
                .as_str()
                .unwrap()
                .contains("index out of bounds"),
            "{envelope}"
        );
    }

    #[test]
    fn the_envelope_schema_accepts_success_and_error_envelopes() {
        let schema = envelope_schema();
        assert_eq!(schema["required"], serde_json::json!(["status", "message"]));
        assert_eq!(
            schema["properties"]["status"]["enum"],
            serde_json::json!(["success", "error"])
        );
    }
}
