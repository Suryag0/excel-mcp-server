# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is an Excel MCP (Model Context Protocol) Server that enables AI assistants to interact with Microsoft Excel files. It provides a bridge between AI models and Excel spreadsheets for programmatic data manipulation.

## Development Commands

### Build
```bash
go build -ldflags "-s -w -X main.version=0.12.0" -o excel-mcp-server.exe ./cmd/excel-mcp-server
```

### Testing
```bash
go test ./...                           # Run all Go tests
go test ./internal/tools -v             # Run specific package tests
go test -run TestReadSheetData ./internal/tools  # Run specific test
python tests/run_all.py                 # Build + Go tests + Python MCP E2E suite (see TESTING.md)
```

### Linting and Formatting
```bash
go fmt ./...      # Format Go code
go vet ./...      # Vet Go code for issues
```

## Architecture

### Core Components

**Dual Backend Architecture**: The server supports two Excel backends:
- **Windows**: OLE automation for live Excel interaction (`excel_ole.go`)  
- **Cross-platform**: Excelize library for file operations (`excel_excelize.go`)

**Key Interfaces**:
- `ExcelInterface` in `internal/excel/excel.go` - Unified Excel operations API
- `Tool` interface in `internal/tools/` - MCP tool implementations

**Entry Points**:
- `cmd/excel-mcp-server/main.go` - Go binary entry point

### Tool System

20 MCP tools are registered in `internal/server/server.go` and implemented in `internal/tools/`:
- `excel_describe_sheets` - List worksheets and metadata
- `excel_read_sheet` - Read sheet data with pagination
- `excel_write_to_sheet` - Write data to sheets
- `excel_create_table` - Create Excel tables
- `excel_copy_sheet` - Copy sheets between workbooks
- `excel_format_range` - Format cells with style information
- `excel_create_workbook` - Create a new workbook
- `excel_read_cells` - Read scattered cells
- `excel_write_cells` - Write scattered cells (optional `return_value`)
- `excel_fill_range` - Fill a range (Ctrl+D, R1C1 or templates)
- `excel_insert_rows_or_columns` - Insert rows/columns
- `excel_delete_rows_or_columns` - Delete rows/columns
- `excel_merge_cells` - Merge, unmerge or list merged cells
- `excel_rename_sheet` - Rename a sheet and rewrite references
- `excel_delete_sheet` - Delete a sheet
- `excel_find_references` - Find formulas/names/validations using a sheet
- `excel_calculate` - Evaluate formulas
- `excel_sort_range` - Sort a range
- `excel_auto_filter` - Set or clear an AutoFilter
- `excel_conditional_format` - Set, list or clear conditional formatting

`excel_screen_capture` is intentionally **disabled** in this fork: the code is
retained but the tool is not registered.

### Pagination System

Large datasets are handled through configurable pagination:
- Default limit: 1000 cells
- Configurable via `EXCEL_MCP_PAGING_CELLS_LIMIT` environment variable
- Implemented in `internal/excel/pagination.go`

## File Structure

```
cmd/excel-mcp-server/     # Main application entry point
internal/
  excel/                  # Excel abstraction layer
  server/                 # MCP server implementation  
  tools/                  # MCP tool implementations
tests/                    # Python MCP end-to-end tests (see TESTING.md)
```

## Build System

The fork is shipped as a standalone Windows executable:

```bash
go build -ldflags "-s -w -X main.version=0.12.0" -o excel-mcp-server.exe ./cmd/excel-mcp-server
```

No Node.js, npm or npx is needed to build or run it. `.goreleaser.yaml` is
kept from upstream for cross-platform releases.

## Platform Differences

**Windows-specific features**:
- Live Excel interaction via OLE automation (`EXCEL_MCP_BACKEND=ole`)
- Requires Excel to be installed
- Screen capture is **disabled** in this fork (code retained, not registered)

**Cross-platform features**:
- File-based Excel operations only via the excelize backend (`EXCEL_MCP_BACKEND=excelize`)
- No live editing capabilities
- Works with xlsx, xlsm, xltx, xltm formats

## Configuration

Environment variables:
- `EXCEL_MCP_PAGING_CELLS_LIMIT` - Maximum cells per page (default: 1000)
- `EXCEL_MCP_BACKEND` - Backend selection: `auto` (default), `excelize`, or `ole`
- `EXCEL_MCP_SKIP_OLE_TESTS` - Set to skip the live-Excel Go tests

## Dependencies

**Go**: Requires Go 1.23.0+ with Go 1.24.0 toolchain
**Key packages**: 
- `github.com/mark3labs/mcp-go` - MCP framework
- `github.com/xuri/excelize/v2` - Excel file operations
- `github.com/go-ole/go-ole` - Windows OLE automation