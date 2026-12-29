# Excel MCP Server — Design

Status: P0 implementation in progress
Base: fork of `negokaz/excel-mcp-server` (Go + mcp-go)
Location: this repository

## 1. Goals

1. Single Windows `.exe`, no Node/npm/npx required at runtime.
2. Two Excel backends:
   - `excelize` (pure Go): works on closed files, cross-platform.
   - `ole` (go-ole): works on the live Excel instance when the workbook is open.
3. AI-friendly bulk operations: one tool call should edit many cells or fill many formulas.
4. Gateway-ready: standard MCP stdio server that any MCP gateway can spawn and index.
5. Regression safety: automated tests for every new feature.

## 2. Runtime architecture

```
AI / Gateway
    │ MCP (stdio or later Streamable HTTP)
    ▼
mcp-go server (internal/server)
    │
    ├── tools/*.go           MCP tool schemas + handlers
    │
    └── excel/*.go           backend abstraction
            ├── excel_excelize.go   closed files
            └── excel_ole.go        live Excel via COM
```

`excel.OpenFile(path)` chooses:
- `EXCEL_MCP_BACKEND=excelize` → force excelize.
- `EXCEL_MCP_BACKEND=ole` → force OLE.
- default `auto`: try OLE, fall back to excelize.

## 3. Backend parity rules

- New features must be implemented in the interface and both backends.
- OLE-specific behavior (live recalc, native reference updates) is allowed to differ,
  but the tool contract must stay the same.
- Tests run with `EXCEL_MCP_BACKEND=excelize` so they are deterministic and do not
  require Excel to be installed/open.

## 4. Tool catalog (target)

### Existing
- `excel_describe_sheets`
- `excel_read_sheet`
- `excel_write_to_sheet`
- `excel_create_table`
- `excel_copy_sheet`
- `excel_format_range`

### P0 added in this batch
- `excel_create_workbook` — create a new workbook with an optional sheet name
- `excel_read_cells` — direct cell read (value, formula, type, row/column index, optional style; includes merged ranges)
- `excel_write_cells` — scattered multi-cell write in one call
- `excel_fill_range` — Ctrl+D/Ctrl+R style fill (Mode A/C/D, non-contiguous)
- `excel_insert_rows_or_columns` / `excel_delete_rows_or_columns`
- `excel_merge_cells` — merge or unmerge
- `excel_rename_sheet` — rename + reference rewrite
- `excel_delete_sheet` — safe delete (refs list / `#REF!` / force)
- `excel_find_references` — list cells/objects that use a sheet
- `excel_calculate` — evaluate formulas offline, report uncalculated
- `excel_sort_range` — row-preserving sort offline (values, types, formulas and styles move together), native sort via OLE
- `excel_auto_filter` — set or clear an AutoFilter
- `excel_conditional_format` — set, list or clear conditional formats

### Disabled
- `excel_screen_capture` — registration commented out; code kept.

## 5. Bulk formula fill

`excel_fill_range` supports:

| Mode | Input | Behavior |
|---|---|---|
| A (anchor) | `sourceRange` + `targetRange` + `direction` | Read source formula, shift relative refs per target (Ctrl+D) |
| C (R1C1) | `formulaR1C1` + `targetRange` | Convert R1C1 to A1 relative to each target cell |
| D (placeholder) | `formula` with `{row}`, `{col}`, `{colNum}`, `{cell}` | Replace placeholders per target cell |

`targetRange` accepts comma-separated cells/ranges:

```
B1:B100
B1, B3, B5, B15, B19
B1:B5, D1:D5, F1
```

Example:

```json
{
  "targetRange": "B1, B3, B5, B15, B19",
  "formulaR1C1": "=VLOOKUP(RC[3],R2C1:R10C3,2,FALSE)"
}
```

Produces `=VLOOKUP(E1,$A$2:$C$10,2,FALSE)` in B1, `E3` in B3, etc.

## 6. Formula engine

- Offline: `excelize.CalcCellValue` (497 functions in the pinned excelize version).
- OLE: `Range.Calculate()` then read the value.
- Unsupported formulas are returned in `uncalculated` with a reason, never silently dropped.
- Dynamic arrays, external links, `WEBSERVICE`/DDE and volatile functions have gaps offline.

Conditional formatting on OLE supports set/clear for cell-value and formula rules;
listing remains unsupported because the COM collection is expensive to enumerate.

## 7. Sheet rename / delete / reference search

`excel_find_references` scans:
- cell formulas
- defined names
- data validation formulas
- conditional formatting formulas
- hyperlinks
- chart XML and pivot cache parts (at the package level; excelize has no API for them)

`excel_rename_sheet`:
- OLE: sets `Worksheet.Name`; Excel updates references natively.
- excelize: calls `SetSheetName`, rewrites formulas (and supported objects) that
  reference the old name, and queues chart/pivot-cache rewrites applied at save
  time. Anything not rewritable is returned as a warning.

`excel_delete_sheet` modes:
- `error` (default): refuse to delete if references exist; return the list.
- `ref`: replace references with `#REF!`, then delete.
- `force`: delete without rewriting.

## 8. Error and response style

- Tool handlers return MCP text results containing JSON for new tools.
- Invalid arguments return an MCP invalid-argument result, not a panic.
- Every write tool calls `Save()` exactly once.
- Warnings are returned alongside success data.

## 9. Known limitations

- `excelize.SetSheetName` does not rewrite cell formulas; this server does it itself.
- Chart and pivot-cache references are rewritten textually at save time (best-effort);
  unusual chart XML layouts may still be reported as a warning.
- Hyperlinks attached to empty cells outside the used range are not discovered during
  reference scans (excelize has no public hyperlink listing API in the pinned version).
- Sorting a range that intersects merged cells is refused; unmerge first.
- Sort moves formulas with their rows by shifting relative references, but
  shared/array formulas and cross-range references inside the sorted block are
  best-effort.
- Concurrent writes to the same file are serialized by a per-file mutex in
  `excel.OpenFile`; the gateway may also serialize calls.
