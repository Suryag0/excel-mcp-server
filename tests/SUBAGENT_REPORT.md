# Subagent test report

Date: 2026-12-11
Scope: independent edge-case testing of the P0 tools on the `excelize` backend,
using an isolated binary (`excel-mcp-server-subagent.exe`). No production Go code
and no existing test files were modified.

## Commands run

From the repository root (PowerShell):

```powershell
go build -o excel-mcp-server-subagent.exe ./cmd/excel-mcp-server
go test ./...
go test -count=1 ./...
$env:EXCEL_MCP_BACKEND="excelize"
$env:EXCEL_MCP_SERVER_EXE="<repo>\excel-mcp-server-subagent.exe"
python tests\test_excel_e2e.py
python tests\subagent_edge_cases.py
```

## Results

| Suite | Result |
|---|---|
| `go build` | OK |
| `go test ./...` | cached: all packages ok |
| `go test -count=1 ./...` | `internal/excel` ok (2.055s), `internal/tools` ok (1.316s); server/mcp/cmd have no test files |
| `python tests\test_excel_e2e.py` | 88 checks, 0 failed |
| `python tests\subagent_edge_cases.py` | 190 checks, 13 tests, 0 failed |

Edge-case coverage in `tests/subagent_edge_cases.py`:

1. invalid arguments (unknown sheet, bad target range, fill with no mode, fill
   with two modes, count 0 for insert/delete, invalid `onReferences`, bad sort
   column, sort key outside range)
2. absolute (`$A$1`) and sheet-qualified references in fill (modes A and C)
3. non-contiguous target list with duplicates (dedupe)
4. formula shifting out of range -> `#REF!` with a warning, tool still succeeds
5. rename to duplicate / illegal / over-long names fails cleanly
6. deleting the only remaining sheet is refused (JSON error, sheet intact)
7. overlapping merge refused; unmerging a non-merged range is a no-op
8. conditional format list on a sheet with no formats (`{}`)
9. read/write mixed types (number, bool, empty string, text, float)
10. `read_cells` with `calculate=true` (calculated == cached value)
11. `auto_filter` clear on excelize returns `cleared: false` + warning
12. `excel_calculate` with no range/cells (used-range default)
13. NEW sort behavior: whole rows move, numbers keep their type, `"001"` keeps
    leading zeros, formulas shift relative refs while `$B$1` stays fixed,
    `valuesOnly: false`; sort key outside the range is refused; range
    intersecting merged cells is refused

## Real bugs found

None. Every case above behaved as documented or as the code contract implies.

## Doc mismatches / confusing behavior

1. **`excel_sort_range` tool description is stale.** The MCP tool description
   (and `DECISIONS.md` D009) still say the excelize backend "sorts values only",
   but `DECISIONS.md` D020 / `PLAN.md` item 3 describe the upgraded
   row-preserving sort. D009 was not marked as superseded. The runtime behavior
   is the new one (`valuesOnly: false`); only the description text is outdated.
2. **Sort-key-outside-range is a protocol error, not a tool error.** The excelize
   backend returns a Go `error` from `SortRange`, and the handler propagates it
   (`return nil, err`), so MCP clients see a JSON-RPC error instead of an
   `isError` tool result with an "Invalid argument" message. It is a clean
   failure (server stays responsive), just a harsher error shape than other
   validation errors.
3. **Overlapping merge is also a protocol error** for the same reason
   (`MergeCells` returns a Go error, handler propagates it).

## Not tested

- OLE backend: requires Windows Excel installed and the workbook open; not
  available in this environment.
- `excel_screen_capture`: intentionally unregistered.
- Conditional-format color round-trip and AutoFilter clearing are known gaps
  (documented in `HISTORY.md`); only the warning behavior was verified here.

## Harness notes

- The `py` launcher is broken in this environment; `python` was used.
- The isolated binary `excel-mcp-server-subagent.exe` was used for every MCP
  test; `excel-mcp-server.exe` was not touched.
