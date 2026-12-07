# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.3.0] - Unreleased

### Security

- File access is confined to root directories, set with `--root DIR` (repeatable) or
  `EXCEL_MCP_ROOTS`, defaulting to the working directory. Paths are canonicalized, so `..`,
  absolute paths and symbolic links cannot reach files outside the roots; relative paths
  resolve against the first root. This applies to `open_workbook`, `open_workbook_encrypted`,
  `save_workbook`, `save_workbook_advanced` and `add_image`.
- Saving no longer replaces an existing file unless `overwrite: true` is passed or the file is
  the one the workbook was opened from or last saved to. Saves are written to a temporary file
  and renamed into place.
- Workbooks and images larger than `EXCEL_MCP_MAX_FILE_BYTES` (default 100 MiB) are refused.
- Streamable HTTP validates the `Origin` header: a browser origin not listed in
  `EXCEL_MCP_ALLOWED_ORIGINS` gets `403`. The permissive CORS layer is gone; CORS headers are
  sent only for allowed origins. `EXCEL_MCP_AUTH_TOKEN` requires a bearer token, and binding to
  a non-loopback address without one is refused. `EXCEL_MCP_ALLOWED_HOSTS` sets the accepted
  `Host` values.
- Depend on zavora-xlsx 0.2, which moves to zip 9 (RUSTSEC-2026-0367, -0368, -0369, -0429,
  -0545, -0546, -0547, -0548) and bounds decompression of hostile workbooks.
- A workbook containing a VBA project cannot be saved under a macro-free extension.
- `fill_series` and `clone_column_formulas` reject ranges that run past the sheet, which
  previously looped for billions of iterations; `sheet_to_csv` output is capped at 1 MiB.
- Long column letters in cell references are rejected instead of overflowing.

### Changed

- **Breaking:** tool results carry the `{status, message, data}` envelope as
  `structuredContent`, described by each tool's `outputSchema`, with a text copy; failures set
  `isError: true`. Error responses gain the `permission_denied` category.
- **Breaking:** library API — `WorkbookEntry` has a `source_path` field and a `new` constructor,
  `ExcelMcpError` has a `PermissionDenied` variant, and `WorkbookStore` holds the file-access
  policy (`from_file_access`, `with_file_access`, `set_file_access`, `files`).
- Upgrade rmcp from 3.1.2 to 3.12.1 and target MCP `2026-07-28`, keeping the `initialize`
  handshake for older clients. rmcp's default features are off, which drops the unmaintained
  `chrono` (RUSTSEC-2026-0543). Rust 1.89 or newer is required.
- Upgrade tower-http to 0.7 and drop the unused `base64` dependency.
- The server identifies itself as `excel-mcp-server` with its own version, title,
  description and repository URL; it previously reported the SDK's name and version.
- Instructions describe the workflow, handle lifetime, roots and overwrite rule.
- `save_workbook` returns `file_path`, `bytes` and `replaced_existing`; the extension picks
  the file type. `save_workbook_advanced` rejects unknown formats and extensions that do not
  match the format, and reports `encrypted` as unsupported.

### Added

- Titles and `readOnlyHint`, `destructiveHint`, `idempotentHint` and `openWorldHint` on all
  93 tools.
- Resources: `excel://workbooks/{workbook_id}` (JSON summary) and
  `excel://workbooks/{workbook_id}/sheets/{sheet_index}` (CSV), with resource templates.
- The tool list carries a one-hour public cache hint for `2026-07-28` clients.
- `--help`, `--version` and `--root`.
- A tool that panics returns an error result instead of leaving the request unanswered.

### Fixed

- Over Streamable HTTP, workbook handles now resolve across requests. `2026-07-28` requests
  are served statelessly, and each request previously got a fresh, empty store.

Workbooks that Microsoft Excel opened only through a repair prompt (zavora-xlsx 0.2 fixes the
writer side):

| Tool | Before | Now |
|---|---|---|
| `add_conditional_format` `data_bar` | `<x14:dataBar>` without its namespace; Excel replaced the sheet and its data was lost | Excel 2010 data bar written in the sheet's extension list with its namespaces declared |
| `add_chart_sheet` with a chart on a later sheet | Save failed: "Duplicate filename drawing2.xml" | Saved |
| `manage_named_ranges`, `manage_defined_names` | A formula given with `=` was stored with it and Excel removed the name; invalid and duplicate names were accepted; `update`/`remove` reported success when nothing matched | `=` is dropped; names Excel rejects and duplicates are refused; `update`/`remove` report a missing name |
| `add_histogram_chart` | Written with a `histogram` layout Excel does not know; Excel removed the drawing | A binned column series (and a Pareto line) |
| `add_map_chart` | Geography written as unknown elements; Excel removed the drawing | Schema-valid geography; Excel keeps the chart. An unknown `map_level` is refused |
| `add_chart` `gradient` | `position: 100` written as 10,000,000%; Excel repaired the chart | `position` is a percentage, 0–100 |
| `protect` `unprotect_range` | Range and title swapped (`sqref="Inputs"`); Excel repaired the sheet | Written as given; the range is checked |
| `ignore_error` | Snake-case attribute (`number_stored_as_text="1"`) after the sheet's extension list | Excel's attribute name in schema order; unknown kinds and bad ranges are refused |
| `add_form_control` alone on a sheet | A relationship to a comments part that did not exist | Only the drawing relationship |
| `add_form_control` on a sheet with notes | The form controls were dropped | Notes and controls share the sheet's legacy drawing |
| Cell text with a control character (`U+0007`) | The sheet's XML was not well-formed | Written as Excel writes it (`_x0007_`) |
| `add_connection`, `manage_custom_xml`, `set_custom_property` | Parts written but never linked, so Excel ignored them | Linked from the workbook or package |

Formula results:

- Cross-sheet references (`=Sheet1!B2`, `SUM(Sheet1!B2:B4)`) and defined names (`SUM(Amounts)`)
  are computed. They were evaluated on the formula's own sheet and as `A1`, so they cached 0;
  two cross-sheet `SUMIF`s formed a false circular reference and every formula in the
  workbook cached 0.
- A formula the engine cannot compute — unsupported function, unknown sheet or name, array
  formula, or one depending on such a cell or on a circular reference — is saved with no cached
  value instead of 0. Text, boolean and error results are cached as such; a text result used to
  replace the formula with a constant.
- `save_workbook` and `save_workbook_advanced` report the recalculation in
  `data.formulas` (`computed`, `not_computed` with reasons, `circular_references`) and say so in
  the message; the recalculation error was discarded.
- `read_cell`, `read_sheet`, `sheet_to_csv` and `describe_workbook` compute formulas written
  since the last save, mark a formula without a value `"computed": false` (with the reason in
  `read_cell`'s message), and `sheet_to_csv` lists such cells under `data.not_computed`.
- Text cells read as empty after a save, and a second save computed text criteria as empty.

Other:

- `describe_workbook`, `list_sheets` and `open_workbook` report dimensions and sample rows for a
  workbook just opened; they reported every sheet as empty until it was read.
- Started from `/` with no `--root` or `EXCEL_MCP_ROOTS`, the server allowed the whole file
  system. It now allows no directory: file tools return `permission_denied` naming `--root` and
  `EXCEL_MCP_ROOTS`, and in-memory workbooks still work. An invalid configured root disables file
  access with the reason instead of stopping the server.
- `permission_denied` suggestions name `--root` and `EXCEL_MCP_ROOTS`; size-limit, missing
  directory and extension errors carry specific suggestions.
- A workbook opened with `read_only: true` refuses every editing tool; it accepted edits it
  could never save. `list`/`read` actions of `manage_named_ranges`, `manage_defined_names`,
  `manage_comments` and `manage_custom_xml` still work on it.
- `read_cell_format` and `describe_formatting` return formats set in the same session, and
  `read_cell_format` returns JSON fields instead of a Rust debug string.
- A format set on cells that hold no value (`set_cell_format` on an empty range) was lost on
  save; ranges of up to 100,000 cells keep it.
- Editing an opened workbook lost formats: a cell written with a new value lost its own, and
  every formatted blank cell of an edited sheet lost its borders and fills.
- `copy_format` and other range arguments accept a single cell (`A1`).
- `write_row`, `write_column`, `write_grid` and `write_json_rows` describe their items (string,
  number, boolean or null) instead of `items: true`, which strict schema validators reject.
- `batch_format`'s `border_style` description lists the styles it accepts; it named presets
  (`box`, `bottom_thick`) that were refused.
- `fill_series` says when no cell was filled.
- `RUST_LOG` sets the log level; `INFO` was always written.
- Over HTTP, the bearer scheme is matched case-insensitively (`bearer` was refused).

### Removed

- `add_slicer`, `add_timeline` and `add_threaded_comment` return `engine_unsupported`. The parts
  they wrote were never linked into the workbook, so Excel showed nothing. Use
  `manage_comments` for a note.

## [0.2.2] - 2026-08-25

### Fixed

- Upgrade the published MCP transport from rmcp 1.x to rmcp 3.1.2 so
  `server/discover` works with the `2026-07-28` lifecycle while legacy
  `initialize` clients remain compatible.
- Depend on zavora-xlsx 0.1.2 so edits to existing cells and workbook formatting
  survive read-edit-save round trips without a local path patch.

### Added

- Exercise both the 2026 auto-discovery handshake and the legacy initialize
  handshake against the packaged stdio binary.

## [0.2.1] - 2025-07-25

Major release: full feature parity with zavora-xlsx 0.1.1. Tool count increased from 43 to 74.

### Critical Fix

- **Formula recalculation**: `save_workbook` and `save_workbook_advanced` now call `Workbook::recalculate()` before writing to disk. All formula cells are evaluated using a dependency graph with topological ordering, circular reference detection, and volatile function support (58 built-in functions: SUM, IF, VLOOKUP, XLOOKUP, INDEX, MATCH, and more). Previously, formula cells saved with cached value 0.

### New Chart Types (4 new tools)

- `add_sunburst_chart` — hierarchical sunburst chart (Excel 2016+ ChartEx) with levels and values
- `add_histogram_chart` — histogram with bin_count, bin_width, and Pareto overlay option
- `add_box_whisker_chart` — box & whisker with outlier, mean marker, and inner point toggles
- `add_map_chart` — geographic map chart with country/region levels

### Chart Enhancements (extended `add_chart`)

The existing `add_chart` tool now supports:
- `show_data_table` — data table below chart
- `view_3d` — 3D perspective rotation (rot_x, rot_y, perspective)
- `style` — preset chart style number (1-48)
- `alt_text` — accessibility title and description
- `y_axis_min` / `y_axis_max` — axis bounds
- `y_axis_log_base` — logarithmic scale
- `x_axis_reverse` / `y_axis_reverse` — reverse axis direction
- `x_axis_format` / `y_axis_format` — number format on axes
- `drop_lines` / `high_low_lines` — line chart overlays
- `plot_area_fill` — background fill color

Per-series enhancements:
- `line_width` — line thickness in points
- `dash_style` — solid, dash, dot, dash_dot, long_dash, long_dash_dot
- `gradient` — gradient fill with color stops
- `bubble_sizes` — bubble chart size range
- `error_bars` — fixed value, percentage, standard deviation, or standard error

### Pivot Table Enhancements (extended `add_pivot_table`)

- `calculated_fields` — custom formula fields in the pivot table
- `date_groups` — group date fields by years, quarters, months, days, hours, minutes, seconds
- `range_groups` — group numeric fields into ranges (start, end, interval)
- `value_formats` — number format per value field
- `subtotals` — toggle subtotals per field
- `grand_total_rows` / `grand_total_cols` — toggle grand totals
- `show_row_headers` / `show_column_headers` — toggle headers
- `show_row_stripes` — banded rows

### Interactive Controls (3 new tools)

- `add_slicer` — interactive filter connected to a pivot table field
- `add_timeline` — date-based filter connected to a pivot table date field
- `add_form_control` — button, checkbox, dropdown, or spinner with cell link support

### Threaded Comments (1 new tool)

- `add_threaded_comment` — modern threaded comments with author, text, timestamp, and replies (replaces legacy notes for conversation-style commenting)

### Protection Enhancements (1 new tool)

- `protect_sheet_advanced` — granular sheet protection with per-feature allow/deny: insert_rows, delete_rows, insert_columns, delete_columns, format_cells, format_columns, format_rows, sort, insert_hyperlinks, select_locked_cells, select_unlocked_cells, pivot_tables

### Advanced Save/Open (2 new tools)

- `save_workbook_advanced` — save as template (.xltx), encrypted (password-protected), or with parallel compression. Formulas recalculated before save.
- `open_workbook_encrypted` — open password-protected Excel workbooks

### Named Ranges (1 new tool)

- `manage_named_ranges` — full CRUD operations: add (workbook-scoped), add_scoped (sheet-scoped), update, remove, list with scope information

### Read Enhancements (3 new tools)

- `read_sheet_metadata` — read used_range, hyperlinks, merged ranges, embedded charts, or all at once
- `read_cell_comment` — read a single cell's comment (author and text)
- `read_cell_format` — read a cell's formatting properties

### Document Properties (1 new tool)

- `set_custom_property` — set custom document properties with typed values (text, number, integer, bool, datetime)

### Workbook Features (4 new tools)

- `add_chart_sheet` — dedicated chart-only sheet (no cells, full-page chart)
- `manage_custom_xml` — add or read custom XML parts by namespace
- `add_connection` — add external data connections
- `set_sst_threshold` — tune shared string table threshold for write performance

### Data Import (1 new tool)

- `write_json_rows` — write JSON objects as spreadsheet rows with automatic header generation and type detection

### Changed

- Upgraded zavora-xlsx from 0.1.0 to 0.1.1 (adds `Workbook::recalculate()`)
- Upgraded Rust edition from 2021 to 2024 (requires Rust 1.85+)
- Updated repository URL to `zavora-ai/excel-mcp-server`
- Rewrote README with comprehensive tool reference and architecture docs
- Tool count: 43 → 74

## [0.1.1] - 2025-07-25

### Changed

- Upgraded to Rust edition 2024 (requires Rust 1.85+)
- Updated repository URL to `zavora-ai/excel-mcp-server`
- Rewrote README to lead with `cargo install` instead of build-from-source
- Updated minimum Rust version in docs from 1.75+ to 1.85+

### Added

- CHANGELOG.md

## [0.1.0] - 2025-07-25

Initial public release.

### Core

- MCP server with 43 tools for Excel spreadsheet manipulation
- Two transports: stdio and streamable HTTP
- In-memory workbook store with 10-workbook capacity and 30-minute TTL
- Thread-safe architecture using `Arc<RwLock<WorkbookStore>>`
- Built on zavora-xlsx for native xlsx read/write
- Built on rmcp for MCP protocol compliance

### Tools (43)

Workbook lifecycle (4), sheet management (7), reading (4), writing (4), formulas (1), cell operations (1), formatting (4), layout (5), charts — bar, column, line, pie, scatter, area, doughnut, waterfall, funnel, treemap (4), tables (1), conditional formatting (1), data validation (1), sparklines (1), images (1), shapes (1), pivot tables (1), page setup (1), comments (1), links (1), named ranges (1), row/column manipulation (2), grouping (1), protection (1), autofilter (1), error suppression (1), document properties (1).

[0.2.1]: https://github.com/zavora-ai/excel-mcp-server/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/zavora-ai/excel-mcp-server/compare/v0.1.1...v0.2.0
[0.1.1]: https://github.com/zavora-ai/excel-mcp-server/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/zavora-ai/excel-mcp-server/releases/tag/v0.1.0
