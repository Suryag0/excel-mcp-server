# Plan

Status as of 2026-12-11: P0 and all P1 items implemented and covered by automated tests.

## P0 — implemented in this batch

| Area | Deliverable | Status |
|---|---|---|
| Packaging | Single `excel-mcp-server.exe`, no npx | done |
| Backend selection | `EXCEL_MCP_BACKEND=auto\|excelize\|ole` | done |
| Stale dimension | Repair single-cell/empty `<dimension>` from real rows | done |
| Bulk cells | `excel_write_cells`, `excel_read_cells` | done |
| Bulk formulas | `excel_fill_range` modes A/C/D, non-contiguous targets | done |
| Rows/columns | insert / delete rows and columns | done |
| Merging | merge / unmerge / list | done |
| Sheet rename | rename + formula/validation/CF rewrite offline | done |
| Sheet delete | `error`, `ref`, `force` reference modes | done |
| Reference search | `excel_find_references` | done |
| Formula evaluation | offline `CalcCellValue`, OLE `Calculate` | done |
| Transforms | sort (row-preserving offline), AutoFilter, conditional formatting | done |
| Workbook creation | `excel_create_workbook` | done |
| Screen capture | unregistered, code retained | done |
| Tests | Go unit/integration + Python MCP stdio E2E | done |

## P1 — next

1. **OLE integration tests on a machine with Excel** — DONE (2026-12-11)
   - `internal/excel/ole_integration_test.go` drives a real Excel instance
     through `NewExcelOleWithNewObject`: backend/sheets, value+formula write and
     calculation, and dimension coverage. The tests skip when Excel/OLE is not
     available (or `EXCEL_MCP_SKIP_OLE_TESTS` is set); they pass on this machine.
2. **Concurrency safety** — DONE
   - Per-file mutex in `excel.OpenFile` (gateway may run tools in parallel).
3. **Better sort for excelize** — DONE (2026-12-11)
   - Sort now moves whole rows: values keep their type, formulas shift relative
     references with the row, and styles follow the row. Returns
     `valuesOnly: false`. Ranges intersecting merged cells are refused.
4. **AutoFilter clear for excelize** — DONE (2026-12-11)
   - excelize has no public clear API, so `ClearAutoFilter` records the sheet and
     `Save` rewrites the xlsx package: the `<autoFilter>` element and
     `filterMode` are stripped and `_xlnm._FilterDatabase` is deleted.
5. **Conditional format parity** — DONE (2026-12-11)
   - Listing now resolves each rule's dxf style ID via `GetStyle` and returns
     fill/font colors and bold, so the rule round-trips.
6. **Reference coverage** — DONE (2026-12-11)
   - Chart parts and pivot caches are invisible to excelize; `FindSheetReferences`
     scans them at the package level and rename/delete queue a package rewrite
     applied by `Save` (chart series formulas and pivot-cache `sheet="..."`).
7. **More read ergonomics** — DONE (2026-12-11)
   - `excel_read_cells` now returns `row`, `column` and the sheet's
     `mergedCells` alongside each cell.

## P2 — later

- CSV import/export, named-range tools, sheet protection.
- Images/charts insertion and export.
- Streamable HTTP transport option for the gateway.
- Optional tool filtering with `EXCEL_MCP_TOOLS`.
- Read-only vs destructive tool annotations are already present; audit them.

## Out of scope for now

- Images and charts.
- CSV import/export.
- Named range creation/editing (listing works).
- Sheet protection.
