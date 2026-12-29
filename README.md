# Excel MCP Server

<img src="https://github.com/negokaz/excel-mcp-server/blob/main/docs/img/icon-800.png?raw=true" width="128">

<a href="https://glama.ai/mcp/servers/@negokaz/excel-mcp-server">
  <img width="380" height="200" src="https://glama.ai/mcp/servers/@negokaz/excel-mcp-server/badge" alt="Excel Server MCP server" />
</a>


A Model Context Protocol (MCP) server that reads and writes MS Excel data.

## Features

- Read/Write text values
- Read/Write formulas
- Bulk cell and formula editing in one call (`excel_write_cells`, `excel_fill_range`)
- Sheet, row, column, merge and reference operations
- Formula evaluation without Excel (`excel_calculate`)
- Sort, AutoFilter and conditional formatting
- Create new workbooks and sheets

**🪟Windows only:**
- Live editing through the running Excel instance
- Screen capture is **disabled** in this fork (code retained, not registered)

For more details, see the [tools](#tools) section and [DESIGN.md](DESIGN.md).

## Requirements

- Windows: the server ships as a standalone `excel-mcp-server.exe` (no Node.js, npm or npx required)
- Microsoft Excel is optional — only needed for live editing (`EXCEL_MCP_BACKEND=ole`)

## Supported file formats

- xlsx (Excel book)
- xlsm (Excel macro-enabled book)
- xltx (Excel template)
- xltm (Excel macro-enabled template)

## Installation

No package manager is needed. Download or build `excel-mcp-server.exe` and point
your MCP client at it:

```json
{
    "mcpServers": {
        "excel": {
            "command": "D:\\path\\to\\excel-mcp-server.exe",
            "env": {
                "EXCEL_MCP_PAGING_CELLS_LIMIT": "1000"
            }
        }
    }
}
```

<h2 id="tools">Tools</h2>

### `excel_describe_sheets`

List all sheet information of specified Excel file.

**Arguments:**
- `fileAbsolutePath`
    - Absolute path to the Excel file

### `excel_read_sheet`

Read values from Excel sheet with pagination.

**Arguments:**
- `fileAbsolutePath`
    - Absolute path to the Excel file
- `sheetName`
    - Sheet name in the Excel file
- `range`
    - Range of cells to read in the Excel sheet (e.g., "A1:C10"). [default: first paging range]
- `showFormula`
    - Show formula instead of value [default: false]
- `showStyle`
    - Show style information for cells [default: false]

### `excel_screen_capture`

**[Windows only] [DISABLED in this fork]** The implementation is kept in
`internal/tools/excel_screen_capture.go`, but the tool is intentionally not
registered, so it does not appear in `tools/list`.

**Arguments:**
- `fileAbsolutePath`
    - Absolute path to the Excel file
- `sheetName`
    - Sheet name in the Excel file
- `range`
    - Range of cells to read in the Excel sheet (e.g., "A1:C10"). [default: first paging range]

### `excel_write_to_sheet`

Write values to the Excel sheet.

**Arguments:**
- `fileAbsolutePath`
    - Absolute path to the Excel file
- `sheetName`
    - Sheet name in the Excel file
- `newSheet`
    - Create a new sheet if true, otherwise write to the existing sheet
- `range`
    - Range of cells to read in the Excel sheet (e.g., "A1:C10").
- `values`
    - Values to write to the Excel sheet. If the value is a formula, it should start with "="

### `excel_create_table`

Create a table in the Excel sheet

**Arguments:**
- `fileAbsolutePath`
    - Absolute path to the Excel file
- `sheetName`
    - Sheet name where the table is created
- `range`
    - Range to be a table (e.g., "A1:C10")
- `tableName`
    - Table name to be created

### `excel_copy_sheet`

Copy existing sheet to a new sheet

**Arguments:**
- `fileAbsolutePath`
    - Absolute path to the Excel file
- `srcSheetName`
    - Source sheet name in the Excel file
- `dstSheetName`
    - Sheet name to be copied

### `excel_format_range`

Format cells in the Excel sheet with style information

**Arguments:**
- `fileAbsolutePath`
    - Absolute path to the Excel file
- `sheetName`
    - Sheet name in the Excel file
- `range`
    - Range of cells in the Excel sheet (e.g., "A1:C3")
- `styles`
    - 2D array of style objects for each cell. If a cell does not change style, use null. The number of items of the array must match the range size.
    - Style object properties:
        - `border`: Array of border styles (type, color, style)
        - `font`: Font styling (bold, italic, underline, size, strike, color, vertAlign)
        - `fill`: Fill/background styling (type, pattern, color, shading)
        - `numFmt`: Custom number format string
        - `decimalPlaces`: Number of decimal places (0-30)

<h2 id="additional-tools">Additional tools in this fork</h2>

| Tool | Purpose |
|---|---|
| `excel_create_workbook` | Create a new `.xlsx` file |
| `excel_read_cells` | Read scattered cells with value/formula/type/style |
| `excel_write_cells` | Write many scattered cells in one call |
| `excel_fill_range` | Ctrl+D fill using an anchor, R1C1, or `{row}` templates |
| `excel_insert_rows_or_columns` | Insert rows/columns |
| `excel_delete_rows_or_columns` | Delete rows/columns |
| `excel_merge_cells` | Merge, unmerge or list merged cells |
| `excel_rename_sheet` | Rename a sheet and rewrite references |
| `excel_delete_sheet` | Delete a sheet (`error`, `ref`, `force`) |
| `excel_find_references` | List formulas/names/validations that use a sheet |
| `excel_calculate` | Evaluate formulas offline or via live Excel |
| `excel_sort_range` | Sort a range (values-only offline, native via OLE) |
| `excel_auto_filter` | Set or clear an AutoFilter |
| `excel_conditional_format` | Set, list or clear conditional formatting |

`excel_write_cells` also accepts an optional boolean `return_value`
(default `false`). With `false` the response contains only the written count;
with `true` it also returns every written cell. All cells are validated before
any write, so an invalid entry never leaves the sheet half-written.

See [DESIGN.md](DESIGN.md) for arguments, behavior and limitations, and
[TESTING.md](TESTING.md) for the test suite.

<h2 id="configuration">Configuration</h2>

You can change the MCP Server behaviors by the following environment variables:

### `EXCEL_MCP_PAGING_CELLS_LIMIT`

The maximum number of cells to read in a single paging operation.  
[default: 1000]

### `EXCEL_MCP_BACKEND`

Selects the Excel backend:

- `auto` (default): try the live Excel instance, then fall back to excelize
- `excelize`: always use the pure-Go backend (no Excel installation required)
- `ole`: only use the live Excel instance (the workbook must be open)

## License

Copyright (c) 2025 Kazuki Negoro

excel-mcp-server is released under the [MIT License](LICENSE)