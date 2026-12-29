# Excel CLI (no AI needed)

`excel_cli.py` is a thin command-line client for the Excel MCP server. It starts
the server binary, speaks MCP over stdio, calls one tool and prints the result.
No AI, no gateway, no npx.

## Prerequisites

- `excel-mcp-server.exe` built in the repo root:
  `go build -o excel-mcp-server.exe ./cmd/excel-mcp-server`
- Python 3
- Optional: `EXCEL_MCP_SERVER_EXE` to point at another binary,
  `EXCEL_MCP_BACKEND=excelize|ole|auto` (default here: `excelize`)

## Commands

```powershell
# list all tools the server exposes (name, description, arguments)
python cli\excel_cli.py list

# same, as the raw tools/list JSON payload
python cli\excel_cli.py list --json

# create a workbook
python cli\excel_cli.py create --file Book.xlsx --sheet Data --overwrite

# write a 2D array
python cli\excel_cli.py write --file Book.xlsx --sheet Data --range A1:B3 --values "[[1,2],[3,4],[5,6]]"

# write scattered cells
python cli\excel_cli.py cells --file Book.xlsx --sheet Data --set A1=1 B2='"hello"' C3=true

# read a range
python cli\excel_cli.py read --file Book.xlsx --sheet Data --range A1:C3

# fill formulas (R1C1 relative to each target cell)
python cli\excel_cli.py fill --file Book.xlsx --sheet Data --target "C1:C3" --r1c1 "RC[-2]+RC[-1]"

# fill with placeholders
python cli\excel_cli.py fill --file Book.xlsx --sheet Data --target "D1,D3,D5" --formula "=A{row}*2"

# evaluate formulas
python cli\excel_cli.py calculate --file Book.xlsx --sheet Data --range A1:C3

# any other tool with raw JSON arguments
python cli\excel_cli.py call excel_merge_cells --args "{\"fileAbsolutePath\": \"Book.xlsx\", \"sheetName\": \"Data\", \"range\": \"A1:B1\"}"
```

Relative paths are resolved against the current directory; `--file` is converted
to an absolute path automatically (the server requires one).

## Tool list

`list` asks the running server for `tools/list`, so it always shows exactly the
tools registered in `internal/server/server.go` (via the `AddExcel*Tool`
functions in `internal/tools/`). There is no separate list to keep in sync in
Python: add a tool in Go, rebuild the binary, and it appears here. Each entry
prints the tool name, its description and its arguments (`name:type!` required,
`name:type?` optional).

## Output

JSON tools print pretty JSON. Legacy tools (`excel_write_to_sheet`,
`excel_read_sheet`, ...) print their HTML/text response. The exit code is `0` on
success, `1` on a tool error and `2` on a protocol error.
