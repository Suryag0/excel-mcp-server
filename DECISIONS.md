# Decisions

Chronological record of design decisions and why they were made. Add new entries
at the bottom; do not rewrite history unless a decision is explicitly reversed.

## D001 — Base project

Use the `negokaz/excel-mcp-server` Go server as the base. It already ships a
single binary, MCP stdio, excelize and OLE backends. Fork `Suryag0/excel-mcp-server`.

## D002 — Backend selection

Default is `auto` (OLE first, then excelize). Add `EXCEL_MCP_BACKEND` so tests can
force `excelize` and avoid depending on a running Excel instance.

## D003 — Formula fill modes

Support three modes, because each solves a different AI failure mode:

- **Mode A — source anchor** (`sourceRange`): true Ctrl+D. Works with any formula
  already in the sheet and copies styles optionally.
- **Mode C — R1C1** (`formulaR1C1`): compact, unambiguous relative references.
  R1C1 is only a transport format; the sheet always stores A1 formulas.
- **Mode D — placeholders** (`formula` with `{row}`, `{col}`, `{colNum}`, `{cell}`):
  easiest for LLMs that already think in A1.

Rejected: letting the caller pass a per-cell formula list. It is verbose and the
caller can already use `excel_write_cells` for that.

## D004 — R1C1 conversion is pure and parser-based

`ConvertR1C1ToA1` is implemented without evaluating the formula. It skips string
literals, quoted sheet names, function names and identifiers so `ROUND(` and
`"R1C1"` are not rewritten.

## D005 — Sheet rename strategy (offline)

`excelize.SetSheetName` only updates defined names. The server therefore:

1. Calls `SetSheetName`.
2. Scans the workbook for the old name.
3. Rewrites cell formulas, data validations and conditional formats.
4. Returns warnings for objects excelize cannot rewrite (charts/pivots/hyperlinks).

OLE does not need this: Excel rewrites references natively when `Name` changes.

## D006 — Sheet delete modes

- `error` (default): refuse and return the reference list. Safest for agents.
- `ref`: write `#REF!` in dependent formulas first, matching Excel's own
  behavior, then delete.
- `force`: delete without rewriting. Explicit escape hatch.

## D007 — Reference search scans everything cheap

`excel_find_references` scans cell formulas, defined names, data validations,
conditional formats and pivot sources. The scan is capped at 200,000 cells and
returns `truncated: true` instead of blocking on huge workbooks.

## D008 — Formula evaluation is offline-first

`CalcCellValue` is the default: fast, no Excel install, 497 functions in the
pinned excelize. The OLE backend uses native `Range.Calculate()`. Formulas the
offline engine cannot evaluate are reported with a reason instead of returning
an empty string.

## D009 — Sort offline is values-only

**Superseded by D020 (2026-12-11).** Originally: excelize has no row-move API
that preserves formulas and styles, so the excelize implementation sorted cell
values and returned `valuesOnly: true` plus a warning, while the OLE
implementation called native `Range.Sort` and preserved everything. The
row-preserving snapshot sort described in D020 replaced the values-only
behavior; `valuesOnly` is now always `false`.

## D010 — Stale `<dimension>`

`GetSheetDimension` can report `A1` for a sheet that contains formulas or values
written by other tools. `GetDimention` now:

- uses the stored dimension when it spans more than one cell,
- otherwise recomputes `A1:<last used cell>` from `GetRows`,
- counts rows that only contain formulas (they appear as empty values).

`updateDimension` uses the repaired dimension so the fix is persisted after a
write.

## D011 — Response format for new tools

New mutation tools return pretty-printed JSON with `backend`, counts, samples and
`warnings`. Legacy tools keep their HTML/text responses for compatibility.

## D012 — Screen capture is disabled, not deleted

`excel_screen_capture` is commented out in `internal/server/server.go`. The code
stays in `internal/tools/excel_screen_capture.go` so it can be re-enabled later.

## D013 — Tests force the excelize backend

Python E2E tests set `EXCEL_MCP_BACKEND=excelize`. They must run on any machine,
with or without Excel. OLE tests are a separate P1 layer and require a live
Excel instance.

## D014 — Tool annotations

Read-only tools set `readOnlyHint` (`excel_read_cells`, `excel_find_references`,
`excel_calculate`, plus the legacy describe/read tools). Destructive tools set
`destructiveHint` so gateways can prompt the user before running them.

## D015 — Per-file serialization

`excel.OpenFile` and `excel.CreateWorkbook` take a per-path mutex (case-insensitive
on Windows). This makes concurrent gateway tool calls safe for the same workbook.
The mutex is released by the existing `release` callback, so every tool that uses
`defer release()` is covered.

## D016 — Hyperlink references

`excel_find_references` checks every scanned cell with `GetCellHyperLink` and only
reports `Location` targets that point at the searched sheet. Rename rewrites those
targets; delete (`ref` mode) changes them to `#REF!`. Limitation: the pinned
excelize version has no hyperlink listing API, so hyperlinks on empty cells that
fall outside the used range are not scanned.

## D017 — `excel_calculate` default target

When neither `range` nor `cells` is supplied, `excel_calculate` uses the sheet's
used range (capped at 5000 cells). This avoids an extra round trip for the common
"calculate this sheet" case.

## D019 — OLE conditional formatting scope

The OLE backend implements set/clear for cell-value and formula rules using
`FormatConditions.Add` and maps colors from `#RRGGBB` to Excel's BGR integer.
Listing COM conditions (`action=list`) stays unsupported to avoid enumerating
large collections; the excelize backend provides listing offline.

## D020 — Row-preserving offline sort

The excelize `SortRange` snapshots the range (value + type + formula + styleID),
sorts row indexes stably, then writes rows back. Formulas are rewritten with
`ShiftFormula(formula, deltaRow, 0)` so relative references follow the row;
absolute `$` references stay fixed. Values are written back through
`SetCellFloat`/`SetCellBool`/`SetCellStr` based on the snapshotted cell type so
numbers stay numeric and text like `001` keeps its zeros. Sort refuses ranges
that intersect merged cells because row moves would corrupt the merge layout.
Validation failures (bad range, key column outside range, merged intersection)
are returned as tool-level invalid-argument results, not protocol errors.

## D021 — Tool-level vs protocol errors

Caller mistakes detected after opening the workbook (overlapping merge, sort
validation) are returned as `isError` tool results with a readable message.
Only transport/I/O failures (file cannot be opened, save fails) are propagated
as JSON-RPC protocol errors.

## D022 — Package-level edits for what excelize cannot do

Some workbook parts have no public excelize API: clearing an AutoFilter,
reading/rewriting chart XML, and pivot-cache sources. Instead of forking
excelize or giving up, `Save` serializes the workbook and rewrites the xlsx zip
in memory (`rewritePackage`):

- `ClearAutoFilter` marks the sheet; Save strips `<autoFilter>` and
  `filterMode` from that sheet's part and deletes `_xlnm._FilterDatabase`.
- Sheet rename/delete queues a rewrite; Save applies reference rewrites to
  chart parts and rewrites `sheet="Old"` attributes in pivot caches.
- Worksheet parts are resolved through `xl/workbook.xml` + its relationships
  (`worksheetPartNames`), because the part number is the sheet ID (an
  append-only counter) and differs from the tab position after
  `MoveSheet`/`DeleteSheet`/`CopySheet`.
- Chart parts are rewritten only inside `<f>` reference elements
  (`rewriteChartPartReferences`), so cached values (`<v>`) and titles that
  merely contain the sheet name as text are left intact.
- Pivot-cache `sheet="..."` attributes are decoded and re-encoded with full XML
  entity escaping, so names like `R&D` or `Sales<2025>` stay valid.
- Save writes to a temporary file in the same directory and renames it over the
  original, so a failed write cannot truncate the workbook. It serializes with
  `WriteTo` (not `WriteToBuffer`) so excelize's content-type fix-up still runs
  for macro-enabled extensions.

This keeps the binary self-contained and the file a normal xlsx; the risk is
that the XML is edited textually, so the helpers are covered by round-trip
tests that reopen the saved package.

## D023 — OLE integration tests use a real Excel instance

`ole_integration_test.go` creates a temp workbook, opens it in Excel via
`NewExcelOleWithNewObject`, exercises the OLE worksheet API, saves through
Excel, and verifies the saved file with the offline backend. Tests skip when
Excel/OLE is unavailable (non-Windows, no Excel, or
`EXCEL_MCP_SKIP_OLE_TESTS`), so `go test ./...` stays runnable everywhere while
still testing the live path on this machine.

## D024 — `excel_read_cells` returns addresses and merged ranges

Each cell entry now carries `row` and `column` (1-based) next to the A1 name so
callers can index results programmatically without parsing the name. The
response also includes the sheet's `mergedCells` list, which makes it clear why
non-top-left cells of a merge may read as empty. The OLE backend has no merged
cell API and returns `ErrNotSupported`, which is reported as an empty list
rather than an error.

## D018 — Structural safety guards

- Renaming to an existing sheet name is refused (case-insensitive) instead of
  creating duplicate names.
- Deleting the only worksheet is refused, because Excel requires at least one
  visible sheet.
- Merging a range that overlaps an existing merged range is refused; merging the
  exact same range is a no-op.
- `excel_write_cells` accepts single cells only; callers use
  `excel_write_to_sheet` for rectangular ranges.
- Ctrl+D of a plain value keeps the source cell type: numbers stay numeric and
  text such as `001` keeps its leading zeros.

