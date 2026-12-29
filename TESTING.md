# Testing

## Quick start

From the repository root:

```powershell
go test ./...
python tests/test_excel_e2e.py
```

Or run everything, including a fresh build, with one command:

```powershell
python tests/run_all.py
```

`run_all.py` builds `excel-mcp-server.exe`, runs the Go tests, then runs the
Python MCP stdio end-to-end suite.

## Test layout

```
internal/excel/formula_refs_test.go            pure formula helpers
internal/excel/excel_excelize_features_test.go excelize backend operations
internal/excel/excel_excelize_p1_test.go       CF colors/dxf, AutoFilter part targeting, chart refs + cached values, pivot attribute escaping
internal/excel/ole_integration_test.go         live Excel via OLE (skips if unavailable)
internal/excel/lock_test.go                    per-file serialization
internal/tools/helpers_test.go                 tool helpers
internal/tools/excel_read_cells_test.go        read_cells coordinates/merged ranges
tests/mcp_stdio_client.py                      newline-delimited JSON-RPC client
tests/test_excel_e2e.py                        full MCP stdio scenario
tests/subagent_edge_cases.py                   independent edge-case suite
tests/run_all.py                               build + all tests
```

## What is covered

### Pure helpers (Go)

- `ParseCellList`: single cells, ranges, comma lists, mixed, dedupe, `$` absolute
  refs, reversed ranges, invalid/sheet-qualified input.
- `ConvertR1C1ToA1`: relative/absolute rows and columns, ranges, current cell,
  function names, string literals, quoted sheet names, out-of-bounds `#REF!`.
- `ApplyFormulaTemplate`: `{row}`, `{col}`, `{colNum}`, `{cell}`, auto `=`.
- `ShiftFormula`: Ctrl+D shifting, absolute `$` preservation, both axes, strings,
  quoted/external sheet names, full-column/full-row ranges, out-of-bounds.
- `RewriteSheetReferences`: bare/quoted/case-insensitive/3D refs, apostrophes,
  strings, external workbook refs, defined names, delete-to-`#REF!`.
- `FormulaReferencesSheet`: positive/negative cases including strings/external.

### excelize backend (Go)

- Stale dimension repair (`A1` stored, real data at `C5` → `A1:C5`).
- Insert/delete rows and columns shift data.
- Merge/unmerge/list.
- Rename rewrites formulas and defined names.
- Rename/delete rewrite `Location` hyperlinks.
- Delete modes: `error` refuses, `ref` rewrites to `#REF!`.
- Reference search finds formulas, defined names and hyperlinks.
- Row-preserving sort: values keep type, formulas shift relative refs, styles
  follow the row, merged-cell intersections refused.
- Conditional format set/list/clear, including fill/font color and bold round-trip.
- Cell type + calculation, including formulas stored with a leading `=`.
- Concurrent access to one workbook is serialized (12 parallel updates are counted).
- Package-level edits: `ClearAutoFilter` strips `<autoFilter>`/`_FilterDatabase`
  from the saved package; chart series references are found and rewritten on
  rename (to the new name) and delete (to `#REF!`).
- `excel_read_cells`: row/column indexes per cell, merged ranges in the response,
  missing sheet and missing target return tool-level errors.

### OLE backend (Go, live Excel)

`internal/excel/ole_integration_test.go` runs when Excel is installed (Windows):

- backend name is `ole` and sheets are listed;
- writing values and `=A1+A2`, reading the calculated value (42) and the formula,
  saving through Excel, then re-reading the saved file offline;
- used-range dimension covers written cells.

Tests skip on non-Windows, when Excel/OLE is unavailable, or when
`EXCEL_MCP_SKIP_OLE_TESTS` is set.

### MCP end-to-end (Python, stdio)

Forced `EXCEL_MCP_BACKEND=excelize`, real `.xlsx` files in a temp directory:

1. `initialize` + `tools/list`; asserts every expected tool is registered and
   `excel_screen_capture` is not.
2. Stale dimension: writes a workbook, rewrites `<dimension ref="A1"/>` directly
   inside the xlsx zip, then verifies `excel_describe_sheets` reports `A1:C3` and
   `excel_read_sheet` returns the data.
3. Main workflow:
   - create workbook, write scattered cells
   - fill with source anchor (Ctrl+D), R1C1 and `{row}` templates, including a
     non-contiguous target
   - read formulas back and evaluate them with `excel_calculate`
   - insert/delete rows and columns (including on a second sheet)
   - merge/unmerge, sort, AutoFilter, conditional formatting
   - find references, rename sheet and verify rewritten formulas
   - delete a sheet with `error` and `ref` modes, verify `#REF!`, force-delete

## Manual smoke test of the binary

```powershell
$env:EXCEL_MCP_BACKEND="excelize"
.\excel-mcp-server.exe
```

Then send newline-delimited JSON on stdin, for example:

```json
{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"manual","version":"1.0"}}}
```

## OLE tests

The Go OLE integration tests require Windows with Excel installed and run
automatically as part of `go test ./...` (see above). To run the whole Python
MCP suite against a live Excel instance instead of the offline backend:

```powershell
$env:EXCEL_MCP_BACKEND="ole"
python tests/test_excel_e2e.py
```

The workbook must be open in Excel for the `ole` backend. Expected differences:

- `excel_find_references` returns no rows (Excel maintains references itself).
- `excel_sort_range` returns `valuesOnly: false`; the offline backend also moves
  formulas and styles now, so results should match the native sort.
- `excel_auto_filter` clear works natively.
- Conditional formatting set/clear works via COM; `action=list` returns an error
  because listing COM conditions is not implemented.

## Environment variables

| Variable | Purpose |
|---|---|
| `EXCEL_MCP_BACKEND` | `auto` (default), `excelize`, or `ole` |
| `EXCEL_MCP_PAGING_CELLS_LIMIT` | cells per read page (default 4000) |
| `EXCEL_MCP_SKIP_OLE_TESTS` | set to any value to skip the live-Excel Go tests |
| `EXCEL_MCP_SERVER_EXE` | override the binary path used by the Python E2E harness |
