# Excel MCP Server

A high-performance [Model Context Protocol](https://modelcontextprotocol.io/) (MCP) server that gives AI assistants full control over Excel spreadsheets. Built in Rust with [zavora-xlsx](https://github.com/zavora-ai/zavora-xlsx) for native xlsx read/write and [rmcp](https://github.com/modelcontextprotocol/rust-sdk) for the MCP protocol layer.

**93 tools** covering the complete Excel feature set — cell I/O, formatting, 14 chart types, pivot tables with calculated fields, slicers, timelines, form controls, conditional formatting, data validation, images, shapes, threaded comments, formula recalculation, encrypted save/open, and more.

## Install

```bash
cargo install excel-mcp-server
```

This compiles and installs the binary to `~/.cargo/bin/excel-mcp-server`.

> Requires [Rust](https://rustup.rs/) 1.89+. If you don't have Rust: `curl --proto '=https' --tlsv1.2 -sSf https://sh.rustup.rs | sh`

## Client Configuration

The server reads and writes files only inside its **root directories**. Name them with
`--root` (repeatable) or `EXCEL_MCP_ROOTS`; without either, the working directory the client
starts the server in is the only root — unless that is `/` (Claude Desktop starts servers
there), in which case no directory is allowed and every file tool refuses until a root is
named. A host that embeds or spawns the server without arguments sets `EXCEL_MCP_ROOTS` in the
server's environment. See [File Access](#file-access).

### Claude Desktop

Add to `claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "excel": {
      "command": "excel-mcp-server",
      "args": ["--root", "/Users/you/Documents/Spreadsheets"]
    }
  }
}
```

### Kiro

Add to `.kiro/settings/mcp.json`:

```json
{
  "mcpServers": {
    "excel": {
      "command": "excel-mcp-server",
      "args": ["--root", "/Users/you/Documents/Spreadsheets"],
      "autoApprove": []
    }
  }
}
```

### Cursor

Add to `.cursor/mcp.json`:

```json
{
  "mcpServers": {
    "excel": {
      "command": "excel-mcp-server",
      "env": { "EXCEL_MCP_ROOTS": "/Users/you/Documents/Spreadsheets:/Users/you/Downloads" }
    }
  }
}
```

### HTTP Mode

For web-based MCP clients:

```bash
excel-mcp-server http --root ~/Documents/Spreadsheets
```

Starts a Streamable HTTP server on `127.0.0.1:8080`. Point your client at `http://localhost:8080/mcp`.

| Setting | Default | Effect |
|---|---|---|
| `BIND_ADDRESS` | `127.0.0.1:8080` | Listen address. A non-loopback address is refused unless `EXCEL_MCP_AUTH_TOKEN` is set. |
| `EXCEL_MCP_AUTH_TOKEN` | unset | Every request must send `Authorization: Bearer <token>`; others get `401`. |
| `EXCEL_MCP_ALLOWED_ORIGINS` | empty | Browser origins allowed to call the server, e.g. `https://app.example.com:443`. A request with any other `Origin` gets `403`; requests without `Origin` (non-browser clients) are unaffected. CORS headers are sent only for these origins. |
| `EXCEL_MCP_ALLOWED_HOSTS` | `localhost`, `127.0.0.1`, `::1` | Accepted `Host` values, the DNS-rebinding guard. Set it when serving under a real hostname. |
| `WEB_CLIENT_DIR` | `./web-client` | Static files served next to `/mcp` when the directory exists. |

```bash
BIND_ADDRESS=0.0.0.0:3000 EXCEL_MCP_AUTH_TOKEN="$(openssl rand -hex 32)" \
  EXCEL_MCP_ALLOWED_HOSTS=sheets.internal.example:3000 excel-mcp-server http --root /srv/sheets
```

Workbook handles live in one store for the whole process, so a `workbook_id` returned by one
request resolves in later requests — including `2026-07-28` requests, which carry no session.

## File Access

| Rule | Behaviour |
|---|---|
| Roots | `--root DIR` (repeatable), else `EXCEL_MCP_ROOTS` (a `PATH`-style list), else the working directory. Started from `/` with neither, no directory is allowed: file tools return `permission_denied` naming `--root` and `EXCEL_MCP_ROOTS`, and in-memory workbooks still work. A configured root that is not an existing directory disables file access the same way, with the reason. |
| Containment | A path is accepted only when its canonical form — `..` collapsed, symbolic links followed — is inside a root. A symlink inside a root that points outside is refused. Missing paths outside the roots are reported as refused, not missing. |
| Relative paths | Resolve against the first root, not the server's working directory. |
| File size | Workbooks and images larger than `EXCEL_MCP_MAX_FILE_BYTES` (default 100 MiB) are refused. zavora-xlsx further caps decompression at 200 MiB per part and 1 GiB per workbook. |
| Save targets | Must end in `.xlsx`, `.xlsm`, `.xltx` or `.xltm`; the extension picks the file type. The directory must exist. |
| Overwrite | An existing file is replaced only with `overwrite: true`, except the file the workbook was opened from or last saved to. |
| Atomic writes | Saves go to a temporary file in the same directory and are renamed into place, so a failed save leaves the old file intact. |
| Macros | VBA projects are carried through unchanged and never run. A workbook holding one cannot be saved as `.xlsx`/`.xltx`; save it as `.xlsm`/`.xltm`. |
| Formulas | Evaluated by zavora-xlsx's built-in engine on save and before reads; no function performs I/O. See [Formula results](#formula-results). |

## Features

- **Create, open, edit, and save** xlsx files through natural language
- **Read and analyze** spreadsheets with pagination, search, and CSV export
- **Full formatting** — bold, italic, colors, borders, number formats, alignment, merge
- **14 chart types** — bar, column, line, pie, scatter, area, doughnut, waterfall, funnel, treemap, sunburst, histogram (with Pareto), box & whisker, map (Excel draws the map regions from its online map service)
- **Chart enhancements** — data tables, 3D views, error bars, axis formatting/bounds/log scale, drop lines, high-low lines, gradients, bubble sizes, alt text, preset styles
- **Pivot tables** — calculated fields, date/range grouping, subtotals, grand totals, value formats, row stripes, layout options
- **Form controls** — legacy buttons, checkboxes, dropdowns, spinners, option buttons, scroll bars, group boxes and labels
- **Conditional formatting** — cell value rules, 2/3-color scales, data bars, icon sets
- **Data validation** — dropdowns, number/date ranges, text length, custom formulas
- **Tables, sparklines, images, shapes** — full Excel feature coverage
- **Notes** — legacy comments with author
- **Formula recalculation** — 54-function engine with cross-sheet references, defined names and a dependency graph; formulas it cannot compute are left for Excel and reported, never cached as 0
- **Multiple save formats** — xlsx, template (.xltx), encrypted (password-protected), parallel compression
- **Open encrypted** — password-protected workbook support
- **Named ranges** — full CRUD with workbook and sheet-level scoping
- **Sheet metadata** — read used range, hyperlinks, merged ranges, embedded charts
- **Custom XML parts** — add and read custom XML by namespace
- **Custom document properties** — text, number, integer, boolean, datetime
- **Two transports** — stdio for CLI clients, Streamable HTTP (origin checks, optional bearer token) for web clients
- **In-memory workbook store** — 10-workbook capacity with 30-minute TTL eviction
- **Confined file access** — root directories, symlink-safe paths, size limits, overwrite protection
- **Current MCP** — tool annotations, structured results with an output schema, `isError` failures, and workbooks/sheets as resources

### Not supported

| Feature | What happens |
|---|---|
| Slicers (`add_slicer`), timelines (`add_timeline`) | Refused with `engine_unsupported`: the server cannot write the parts that make Excel show them. |
| Threaded comments (`add_threaded_comment`) | Refused with `engine_unsupported`; use `manage_comments` to add a note. |
| Encrypted save, opening encrypted files | `save_workbook_advanced` with `encrypted` and `open_workbook_encrypted` on an encrypted file return errors. |
| Dynamic arrays | `write_formula` with `formula_type: "dynamic"` writes a single-cell array formula; it does not spill in Excel. |
| Map geography | Map charts carry no geography cache; Excel needs its online map service to draw them. |

## Tools Reference (93 tools)

### Workbook Lifecycle (4)

| Tool | Description |
|---|---|
| `create_workbook` | Create a new empty workbook in memory |
| `open_workbook` | Open a workbook inside the roots (edit or read-only mode) |
| `save_workbook` | Save inside the roots as .xlsx/.xlsm/.xltx/.xltm (formulas recalculated); `overwrite: true` to replace another existing file |
| `close_workbook` | Close and free the slot; unsaved changes are discarded |

### Workbook Configuration (1)

| Tool | Description |
|---|---|
| `configure_workbook` | Set calc mode (auto/manual), active sheet, document properties |

### Sheet Management (7)

| Tool | Description |
|---|---|
| `list_sheets` | List all sheet names |
| `get_sheet_dimensions` | Get used range, row count, column count |
| `describe_workbook` | Sheet names, dimensions, and sample data |
| `add_sheet` | Add a new worksheet |
| `rename_sheet` | Rename a worksheet |
| `delete_sheet` | Delete a worksheet |
| `move_worksheet` | Reorder a worksheet |

### Reading (4)

| Tool | Description |
|---|---|
| `read_sheet` | Read data with optional range and pagination |
| `read_cell` | Read a cell's value, type, and formula |
| `search_cells` | Search by value or pattern across sheets |
| `sheet_to_csv` | Export as CSV string |

### Writing (6)

| Tool | Description |
|---|---|
| `write_cells` | Batch write to multiple cells (auto-detects types) |
| `write_row` | Write values rightward from a cell |
| `write_column` | Write values downward from a cell |
| `write_rich_text` | Write mixed bold/italic/color text runs |
| `write_json_rows` | Write JSON objects as rows with auto headers and type detection |
| `write_grid` | Write a 2D block of values from a start cell; `=` makes a formula |

### Formulas (3)

| Tool | Description |
|---|---|
| `write_formula` | Regular or array (CSE) formulas; `dynamic` writes a single-cell array formula that does not spill |
| `write_row_range` | Write a formula at a start cell and fill it rightward, adjusting relative column references |
| `clone_column_formulas` | Copy a column's formulas to other columns over a row range, adjusting references |

### Cell Operations (1)

| Tool | Description |
|---|---|
| `manage_cell` | Write formatted blank or clear content/formatting |

### Formatting (11)

| Tool | Description |
|---|---|
| `set_cell_format` | Bold, italic, colors, borders, number format, alignment on a range |
| `merge_cells` | Merge a range into one cell |
| `set_row_column_format` | Format an entire row or column |
| `set_dimensions` | Column width, row height, column range width, default row height |
| `batch_format` | Several formatting operations in one call; failures per operation are reported |
| `apply_style` | Named preset: header, title, currency, percentage, date, number, text, accounting, total |
| `apply_theme` | Sheet theme: financial_professional, corporate or minimal, with header and total rows |
| `copy_format` | Copy formatting from a source range (or cell) to target ranges, tiling it |
| `format_as_table_header` | Style a header row, freeze below it and add an autofilter |
| `format_as_table_range` | Table-like look (header, banded rows, borders) without an Excel Table |
| `describe_formatting` | Formatting of a range, grouped by identical formats |

### Layout (5)

| Tool | Description |
|---|---|
| `freeze_panes` | Freeze rows/columns for scrolling |
| `autofit_columns` | Auto-fit widths based on content |
| `set_selection` | Set the active cell |
| `set_visibility` | Hide/unhide rows or columns |
| `set_sheet_settings` | Hidden, zoom, gridlines, tab color, right-to-left |

### Charts (8)

| Tool | Description |
|---|---|
| `add_chart` | Bar/column/line/pie/scatter/area/doughnut with series, trendlines, markers, error bars, gradients, axis formatting, data tables, 3D views, alt text, preset styles |
| `add_waterfall_chart` | Waterfall (ChartEx) with increase/decrease/total points |
| `add_funnel_chart` | Funnel (ChartEx) |
| `add_treemap_chart` | Treemap (ChartEx) with per-point colors |
| `add_sunburst_chart` | Sunburst (ChartEx) for hierarchical data |
| `add_histogram_chart` | Histogram with bin count or bin width and Pareto overlay |
| `add_box_whisker_chart` | Box & whisker with outliers, mean markers, inner points |
| `add_map_chart` | Filled map from location names, `map_level` `country` or `region`; Excel draws the regions from its online map service |

### Interactive Controls (3)

| Tool | Description |
|---|---|
| `add_slicer` | **Not supported**: returns `engine_unsupported` |
| `add_timeline` | **Not supported**: returns `engine_unsupported` |
| `add_form_control` | Legacy button, checkbox, spinner, dropdown, radio, scroll_bar, group_box or label |

### Tables & Data Features (4)

| Tool | Description |
|---|---|
| `add_table` | Excel Table with headers, autofilter, style |
| `add_conditional_format` | Cell value, color scales, data bars, icon sets |
| `add_data_validation` | Dropdowns, number/date ranges, custom formulas |
| `add_sparkline` | Line, column, or win/loss sparkline |

### Images & Shapes (2)

| Tool | Description |
|---|---|
| `add_image` | Embed a PNG or JPEG file from inside the roots |
| `add_shape` | Rectangle, ellipse, arrow, callout, text box with fill and outline |

### Pivot Tables (1)

| Tool | Description |
|---|---|
| `add_pivot_table` | Row/column/value/filter fields, aggregation, calculated fields, date/range grouping, subtotals, grand totals, value formats, layout |

### Page Setup (1)

| Tool | Description |
|---|---|
| `set_page_setup` | Landscape, paper size, margins, fit-to-page, print area, headers/footers, gridlines |

### Comments & Links (3)

| Tool | Description |
|---|---|
| `manage_comments` | Add or read legacy comments/notes |
| `add_threaded_comment` | **Not supported**: returns `engine_unsupported`; use `manage_comments` |
| `add_link` | External URLs or internal sheet references |

### Named Ranges (2)

| Tool | Description |
|---|---|
| `manage_defined_names` | Add or list defined names |
| `manage_named_ranges` | Full CRUD: add, add_scoped, update, remove, list with scope. A leading `=` on the formula is accepted and not stored; names Excel would reject (spaces, cell-like names such as `A1`, duplicates) are refused |

### Row/Column Manipulation (2)

| Tool | Description |
|---|---|
| `modify_rows` | Insert or delete rows |
| `modify_columns` | Insert or delete columns |

### Data Operations (9)

| Tool | Description |
|---|---|
| `sort_range` | Sort by one or more columns, ascending or descending |
| `find_replace` | Find and replace text in displayed values |
| `fill_series` | Continue a linear, date or copy series from seed cells |
| `delete_rows_where` | Delete rows matching a condition |
| `remove_duplicates` | Remove duplicate rows, keeping the first |
| `split_column` | Split a column by a delimiter into the columns to its right |
| `transpose_range` | Swap rows and columns of a range |
| `copy_range` | Copy values, formulas and formats, also across sheets |
| `copy_sheet` | Copy a sheet with values, formulas and formats |

### Protection (3)

| Tool | Description |
|---|---|
| `group` | Group rows/columns into outlines |
| `protect` | Protect sheet/workbook or unprotect ranges |
| `protect_sheet_advanced` | Granular protection (allow/deny insert, delete, format, sort per feature) |

### Autofilter & Errors (2)

| Tool | Description |
|---|---|
| `manage_autofilter` | Set autofilter with optional column filtering |
| `ignore_error` | Suppress green-triangle indicators of one kind on a range: `number_stored_as_text`, `formula`, `formula_range`, `unlocked_formula`, `empty_cell_reference`, `list_data_validation`, `calculated_column`, `eval_error`, `two_digit_text_year` |

### Document Properties (2)

| Tool | Description |
|---|---|
| `set_doc_properties` | Title, author, subject, description, keywords, category, company |
| `set_custom_property` | Custom properties (text, number, integer, bool, datetime) |

### Advanced Save/Open (2)

| Tool | Description |
|---|---|
| `save_workbook_advanced` | Save with an explicit format: `xlsx`, `xlsm`, `template`, `template_macro`, `parallel` (encrypted save is not supported yet and returns an error). Same file rules as `save_workbook`. |
| `open_workbook_encrypted` | Open a workbook with a password; decryption is not implemented yet, so unencrypted files open and encrypted ones return an error |

### Read Enhancements (3)

| Tool | Description |
|---|---|
| `read_cell_comment` | Read a single cell's comment |
| `read_cell_format` | Read a cell's formatting |
| `read_sheet_metadata` | Used range, hyperlinks, merged ranges, charts — individually or all |

### Workbook Features (4)

| Tool | Description |
|---|---|
| `add_chart_sheet` | Dedicated chart-only sheet |
| `manage_custom_xml` | Add or read custom XML parts by namespace |
| `add_connection` | Add external data connection |
| `set_sst_threshold` | Shared string table optimization threshold |

## Example Workflow

```
1. create_workbook {}
   → { workbook_id: "abc-123", sheets: ["Sheet1"] }

2. write_row { workbook_id: "abc-123", sheet_name: "Sheet1",
     start_cell: "A1", values: ["Product", "Q1", "Q2", "Q3", "Q4"] }

3. write_row { ..., start_cell: "A2", values: ["Widget", 150, 200, 180, 220] }

4. set_cell_format { ..., range: "A1:E1", bold: true,
     background_color: "#4472C4", font_color: "#FFFFFF" }

5. add_chart { ..., chart_type: "column",
     series: [{ values: "Sheet1!$B$2:$E$2",
                categories: "Sheet1!$B$1:$E$1", name: "Widget" }],
     title: "Quarterly Sales", cell: "A5",
     style: 26, show_data_table: true }

6. save_workbook { ..., file_path: "quarterly_report.xlsx" }
   → saved inside the first root
```

## Architecture

```
src/
├── main.rs            Entry point — stdio or HTTP transport
├── server.rs          MCP tool router — 93 tools registered
├── store.rs           In-memory workbook store with TTL eviction
├── files.rs           Root directories, path confinement, atomic writes
├── resources.rs       Open workbooks and sheets as MCP resources
├── lib.rs             Crate root
├── error.rs           Error types
├── cell_ref.rs        A1 notation parsing
├── engines/
│   └── zavora.rs      zavora-xlsx engine adapter + recalculate
├── tools/
│   ├── workbook.rs    create, open, save, close
│   ├── read.rs        read_sheet, read_cell, search, CSV
│   ├── write.rs       write_cells, write_row, write_column
│   ├── format.rs      set_cell_format, merge_cells
│   ├── charts.rs      Basic chart support
│   ├── tables.rs      Excel Tables
│   ├── conditional.rs Conditional formatting
│   ├── validation.rs  Data validation
│   ├── sparklines.rs  Sparklines
│   ├── images.rs      Image embedding
│   ├── layout.rs      Freeze panes
│   ├── sheets.rs      Sheet management
│   └── expanded.rs    All advanced tools (charts, pivots, controls, etc.)
└── types/
    ├── inputs.rs      Input structs for all 93 tools
    ├── enums.rs       Chart types, formats, validation rules
    └── responses.rs   JSON response builders
```

### Workbook Store

- **Capacity**: 10 concurrent workbooks
- **TTL**: 30-minute inactivity timeout with automatic eviction
- **Thread-safe**: `Arc<RwLock<WorkbookStore>>`
- Every `create_workbook` or `open_workbook` returns a `workbook_id` handle
- All operations reference this handle
- `save_workbook` recalculates all formulas before writing and reports the ones it could not compute

### Response Format

Every tool returns the same JSON envelope as `structuredContent`, described by the tool's
`outputSchema`, with a serialized copy in a text block for clients that read only text.

Success:
```json
{ "status": "success", "message": "...", "data": { ... } }
```

Error — the result also sets `isError: true`, so the model sees the failure and can retry:
```json
{ "status": "error", "message": "...",
  "data": { "category": "not_found", "description": "...", "suggestion": "..." } }
```

Error categories: `not_found`, `invalid_input`, `permission_denied`, `io_error`,
`parse_error`, `engine_unsupported`, `capacity_exceeded`, `evicted`.

| Field | Content |
|---|---|
| `status` | `"error"` |
| `message` | The same text as `data.description` |
| `data.category` | One of the categories above; stable, for programs to branch on |
| `data.description` | What failed, naming the path, sheet, cell or value |
| `data.suggestion` | What to do next, e.g. the arguments to change or, for `permission_denied`, the roots and how to widen them (`--root DIR` or `EXCEL_MCP_ROOTS`) |

A host embedding several office servers can rely on `isError` and on these five fields for
this server; the other servers' shapes are documented in their own READMEs.

### Formula results

`save_workbook` (and `save_workbook_advanced`) recalculate every formula of the sheets created
or edited in this session, and `read_cell`, `read_sheet`, `sheet_to_csv` and
`describe_workbook` compute formulas written since the last save before reading them.

| Case | What is written and reported |
|---|---|
| Supported functions, cross-sheet references, defined names | The result is cached in the file with its type (number, text, boolean or error) |
| Unsupported function (e.g. `SUMPRODUCT`, `TODAY`, `INDIRECT`), unknown sheet or name, structured reference, array formula | No cached value is written; the save response lists the cell under `data.formulas.not_computed` with the reason |
| A formula depending on one of those, or on a circular reference | No cached value; listed with the cell it depends on; circular references are listed under `data.formulas.circular_references` |
| Reading a formula with no value | `{"formula": "...", "cached": null, "computed": false}`, and `read_cell`'s message gives the reason; `sheet_to_csv` leaves the field empty and lists the cell under `data.not_computed` |

Every saved workbook asks Excel for a full calculation on load (`fullCalcOnLoad`), so Excel
shows correct results for all formulas.

### Tool Annotations

Every tool carries a `title` and all four hints. `openWorldHint` is `false` throughout: tools
touch only open workbooks and files inside the roots.

| Kind | readOnly | destructive | idempotent | Examples |
|---|---|---|---|---|
| Reads | true | false | true | `read_sheet`, `read_cell`, `search_cells`, `describe_workbook` |
| Additions | false | false | false | `create_workbook`, `open_workbook`, `add_chart`, `add_sheet` |
| Settings and formatting | false | false | true | `set_cell_format`, `freeze_panes`, `rename_sheet` |
| Overwrites and deletions | false | true | varies | `write_cells`, `delete_sheet`, `sort_range`, `save_workbook`, `close_workbook` |

`destructiveHint: true` marks tools that can overwrite or remove cell values, formulas, sheets
or files, or discard unsaved work.

### Resources

| URI | Content |
|---|---|
| `excel://workbooks/{workbook_id}` | JSON summary of an open workbook: file, mode, sheets |
| `excel://workbooks/{workbook_id}/sheets/{sheet_index}` | The sheet as CSV (up to 1 MiB; use `read_sheet` for more) |

`resources/list` lists every open workbook and its sheets.

### Limits

| Limit | Value |
|---|---|
| Open workbooks | 10, each discarded after 30 minutes without use |
| File read | 100 MiB (`EXCEL_MCP_MAX_FILE_BYTES`) |
| `sheet_to_csv` output | 1 MiB, cut at a row boundary with `truncated: true` |
| `fill_series` | Must end inside the sheet |
| `clone_column_formulas` | Rows within the sheet, at most 1,000,000 cells per call |

## Development

```bash
git clone https://github.com/zavora-ai/excel-mcp-server.git
cd excel-mcp-server
cargo build --release    # Binary at target/release/excel-mcp-server
cargo test               # Run all tests
cargo clippy             # Lint
cargo fmt                # Format
```

## License

Apache 2.0 — see [LICENSE](LICENSE).

Copyright 2025 Zavora Technologies Ltd.

## rmcp and MCP compatibility

Built with [`rmcp` 3.12.1](https://github.com/modelcontextprotocol/rust-sdk/releases/tag/rmcp-v3.12.1)
and requires Rust 1.89 or newer. The server speaks MCP `2026-07-28` (stateless requests,
`server/discover`) and still answers the `initialize` handshake of `2025-11-25` and earlier
clients.

| Capability | Status |
|---|---|
| Tools with titles, annotations and output schema | Yes |
| Structured content and `isError` results | Yes |
| Resources and resource templates | Yes (open workbooks and sheets) |
| Tool-list cache hints (`ttlMs`, `cacheScope`) | One hour, public |
| Prompts, completions, sampling, roots, logging | Not used; roots and logging are deprecated in `2026-07-28`, and server logs go to stderr |
