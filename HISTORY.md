# History

## 2026-12-11 — P0 implementation batch

### Research

- Cloned and indexed the base repo plus six reference projects: haris-musa
  MCP server, sbroenne COM MCP, qax-os/excelize, go-ole, and the original
  negokaz server.
- Confirmed excelize APIs used by the implementation: `InsertRows`,
  `InsertCols`, `RemoveRow`, `RemoveCol`, `MergeCell`, `UnmergeCell`,
  `GetMergeCells`, `SetSheetName`, `DeleteSheet`, `GetDefinedName`,
  `SetDefinedName`, `GetDataValidations`, `DeleteDataValidation`,
  `AddDataValidation`, `GetConditionalFormats`, `SetConditionalFormat`,
  `UnsetConditionalFormat`, `CalcCellValue`, `AutoFilter`.
- Confirmed `SetSheetName` only rewrites defined names, not cell formulas.
- Confirmed `GetRows` includes formula-only cells as empty values, which matters
  when repairing a stale `<dimension>`.

### Added

- `internal/excel/formula_refs.go`
  - `ParseCellList` (comma-separated cells/ranges, dedupe, 100k cap)
  - `ParseA1Range`
  - `ConvertR1C1ToA1` (string/quoted-sheet safe)
  - `ApplyFormulaTemplate` (`{row}`, `{col}`, `{colNum}`, `{cell}`)
  - `ShiftFormula` (Ctrl+D relative-reference shifting)
  - `RewriteSheetReferences` (formula rewriter, `#REF!` support)
  - `FormulaReferencesSheet` (reference detector)
- `internal/excel/excel_excelize_features.go`
  - sheet rename/delete/find references
  - cell type, calculate
  - insert/delete rows and columns
  - merge/unmerge/list
  - sort (values-only), AutoFilter, conditional formats
- `internal/excel/excel_ole_features.go`
  - native COM rename/delete (Excel updates references)
  - calculate, insert/delete, merge/unmerge
  - native sort, AutoFilter, clear AutoFilter
- `internal/excel/excel.go`
  - `EXCEL_MCP_BACKEND` selection
  - `CreateWorkbook`
  - expanded `Excel`/`Worksheet` interfaces and shared types
- Stale-dimension repair in `excel_excelize.go` (`GetDimention`,
  `scanUsedRange`, `updateDimension`).
- New tools under `internal/tools/`:
  - `excel_create_workbook`
  - `excel_read_cells`
  - `excel_write_cells`
  - `excel_fill_range`
  - `excel_insert_rows_or_columns`
  - `excel_delete_rows_or_columns`
  - `excel_merge_cells`
  - `excel_rename_sheet`
  - `excel_delete_sheet`
  - `excel_find_references`
  - `excel_calculate`
  - `excel_sort_range`
  - `excel_auto_filter`
  - `excel_conditional_format`
- `internal/tools/helpers.go` for shared JSON/argument helpers.
- `internal/server/server.go`: registered the new tools, commented out
  `excel_screen_capture`.
- Tests:
  - `internal/excel/formula_refs_test.go`
  - `internal/excel/excel_excelize_features_test.go`
  - `tests/mcp_stdio_client.py`
  - `tests/test_excel_e2e.py`
  - `tests/run_all.py`

### Verification

- `go build ./...` and `go vet ./...` pass.
- Go tests pass.
- `python tests/test_excel_e2e.py`: 88 checks, 0 failures.
- Built `excel-mcp-server.exe` with version `0.12.0`.

### Known gaps filed for P1

- No automated OLE tests yet (requires Excel installed/open).
- excelize AutoFilter cannot be cleared with the public API.
- Conditional-format colors are not round-tripped when listing.
- OLE conditional formats support set/clear but not list.

## 2026-12-11 — P1 hardening follow-up

- Upgraded offline `excel_sort_range` from values-only to a row-preserving sort:
  numeric/bool/text types are kept, formulas move with their row and relative
  references shift, cell styles follow the row, and ranges intersecting merged
  cells are refused. Covered by `TestSortRangeValues` and shared-formula style
  assertions in the excelize feature tests.
- Added per-file mutex serialization in `excel.OpenFile` / `excel.CreateWorkbook`,
  plus a concurrency test (`internal/excel/lock_test.go`).
- Added hyperlink reference discovery/rewrite for rename and delete (`Location`
  hyperlinks), with a Go test.
- `excel_calculate` now defaults to the sheet's used range when no target is given.
- Added `readOnlyHint` / `destructiveHint` / title annotations to the legacy tools.
- Added `EXCEL_MCP_SERVER_EXE` override to the Python E2E harness so an isolated
  binary can be tested without rebuilding the main artifact.
- Added the full test runner `tests/run_all.py`.
- Added structural guards: refuse rename-to-existing, refuse deleting the only
  sheet, refuse overlapping merges, and require single cells in `excel_write_cells`.
- Docs sync after the independent test pass: stale "values-only" sort text fixed,
  D009 marked superseded by D020, and the new tool-level error policy documented
  as D021.
- `excel_sort_range` and `excel_merge_cells` now return caller mistakes
  (key column outside range, merged-cell intersection, overlapping merge) as
  tool-level invalid-argument results instead of JSON-RPC protocol errors.
- `tests/run_all.py` also runs `tests/subagent_edge_cases.py` when present.

## 2026-12-11 — P1 completion

### Added / changed

- **OLE integration tests** (`internal/excel/ole_integration_test.go`): real
  Excel through `NewExcelOleWithNewObject` on a temp workbook; covers backend
  name + sheet listing, value/formula write + calculation (`=A1+A2` → 42) with
  an on-disk verification through the offline backend, and used-range dimension.
  Skips when Excel/OLE is unavailable or `EXCEL_MCP_SKIP_OLE_TESTS` is set.
- **AutoFilter clear (excelize)**: `ClearAutoFilter` no longer returns
  `ErrNotSupported`. It marks the sheet and deletes `_xlnm._FilterDatabase`;
  `Save` rewrites the package to strip `<autoFilter>` and `filterMode`.
- **Conditional-format parity**: `GetConditionalFormats` resolves each rule's dxf
  style ID with `GetStyle` and returns fill/font colors and bold.
- **Chart/pivot reference coverage**: `FindSheetReferences` scans chart and pivot
  cache parts; rename/delete queue a package rewrite applied by `Save`
  (chart series formulas and pivot-cache `sheet="..."` attributes).
- **Read ergonomics**: `excel_read_cells` returns `row`, `column` per cell and the
  sheet's `mergedCells`.
- Package-rewrite helpers in `excel_excelize.go`: `rewritePackage`,
  `applyPackageReferenceRewrites`, `rewritePivotCacheSheetAttributes`,
  `stripAutoFilters`, `findPackageReferences`.

### Tests

- `internal/excel/excel_excelize_p1_test.go` (CF round-trip, AutoFilter clear,
  chart rename/delete rewrite, merged cells/coordinates).
- `internal/excel/ole_integration_test.go` (3 OLE tests, run against Excel).
- `internal/tools/excel_read_cells_test.go` (coordinates + merged ranges,
  missing sheet, missing target).
- `go vet ./...` clean; `go test -count=1 ./...` passes (excel + tools).

### Notes

- Decisions D022 (package-level edits), D023 (OLE tests), D024 (read_cells
  output) recorded. All P1 items are complete.

## 2026-12-11 — Independent review fixes

A second subagent review of the P1 changes (model `kiraai_router/subq-savant-1.4`)
reported issues; all but the low-priority ones below were fixed.

### Fixed

- **AutoFilter could strip the wrong worksheet part.** The part number is the
  sheet ID (append-only), not the tab position, so after
  `MoveSheet`/`DeleteSheet`/`CopySheet` the old index-based mapping targeted
  another sheet. `stripAutoFilters` now resolves names through
  `worksheetPartNames` (workbook.xml + workbook rels).
- **Pivot-cache attribute rewriting produced invalid XML.** Values are now
  decoded (`&amp;` etc.) when matched and XML-escaped when written, including
  the active quote character.
- **Conditional-format styles were read from the wrong table.** `Format` is a
  dxf id; the writer now uses `NewConditionalStyle` and the reader
  `GetConditionalStyle` instead of the cellXfs APIs. Rules written by Excel (or
  by excelize itself) now round-trip correctly.
- **Chart rewriting touched cached values.** Rewrites are now limited to `<f>`
  reference elements (`rewriteChartPartReferences`), so cached `<v>` values and
  titles that contain the sheet name as text survive a rename.
- **Save could truncate the workbook on a failed write.** Save now writes to a
  temp file and renames it over the original, and serializes with `WriteTo` so
  the content-type fix-up for macro-enabled extensions still runs.
- **`FindSheetReferences` could waste its scan budget on a stale dimension.**
  It now iterates the concrete rows from `GetRows` instead of a possibly
  A1-anchored `<dimension>`.
- **Case-only renames queued a pointless chart/pivot rewrite.** No rewrite is
  queued when the names are equal ignoring case.
- `applyStyleToConditionalRule` now only sets `Bold` when the dxf style
  actually specifies bold.

### Tests

- New: `TestClearAutoFilterTargetsSheetPartAfterReorder`,
  `TestConditionalFormatReadsExcelizeDxfStyle`,
  `TestChartCachedValuesSurviveRename`, `TestPivotCacheSheetAttributeEscaping`,
  `TestReadCellsReturnsEmptyMergedListWhenNoMerges`.
- Strengthened: chart rename/delete assertions now inspect
  `xl/charts/chart1.xml` directly instead of the whole package.
- Removed unused helpers (`readSavedPackage`, `zipEntries`, `readFileBytes`,
  `writeFileBytes`).
- `go vet ./...` clean; `go test -count=1 ./...` passes; Python E2E 88 checks and
  edge cases 193 checks, 0 failed.

### Known limitations

- The pending chart/pivot rewrite queue is consumed by `Save`; any code path
  that serializes without calling `Save` would drop it.


