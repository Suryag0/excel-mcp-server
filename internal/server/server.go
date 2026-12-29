package server

import (
	"context"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"
	"github.com/negokaz/excel-mcp-server/internal/tools"
)

// excel_screen_capture is disabled on purpose. The implementation is kept in
// internal/tools/excel_screen_capture.go but it is not registered, so the tool
// never appears in tools/list.
//
// To re-enable it, restore the runtime.GOOS check and the
// tools.AddExcelScreenCaptureTool(s.server) call below.
//
// import "runtime"

type ExcelServer struct {
	server *server.MCPServer
}

// errorToToolResult converts a handler error into a readable tool error result
// so that failures reach the AI as tool output instead of protocol errors.
func errorToToolResult(next server.ToolHandlerFunc) server.ToolHandlerFunc {
	return func(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
		result, err := next(ctx, request)
		if err != nil {
			return mcp.NewToolResultError(err.Error()), nil
		}
		return result, nil
	}
}

func New(version string) *ExcelServer {
	s := &ExcelServer{}
	s.server = server.NewMCPServer(
		"excel-mcp-server",
		version,
		// The error converter is registered first so it wraps the recovery
		// middleware: panics recovered by WithRecovery() still come back to the
		// AI as tool errors.
		server.WithToolHandlerMiddleware(errorToToolResult),
		server.WithRecovery(),
	)
	tools.AddExcelDescribeSheetsTool(s.server)
	tools.AddExcelReadSheetTool(s.server)
	// Screen capture tool intentionally disabled (see comment above).
	tools.AddExcelWriteToSheetTool(s.server)
	tools.AddExcelCreateTableTool(s.server)
	tools.AddExcelCopySheetTool(s.server)
	tools.AddExcelFormatRangeTool(s.server)

	// P0 additions
	tools.AddExcelCreateWorkbookTool(s.server)
	tools.AddExcelReadCellsTool(s.server)
	tools.AddExcelWriteCellsTool(s.server)
	tools.AddExcelFillRangeTool(s.server)
	tools.AddExcelInsertRowsColumnsTool(s.server)
	tools.AddExcelDeleteRowsColumnsTool(s.server)
	tools.AddExcelMergeCellsTool(s.server)
	tools.AddExcelRenameSheetTool(s.server)
	tools.AddExcelDeleteSheetTool(s.server)
	tools.AddExcelFindReferencesTool(s.server)
	tools.AddExcelCalculateTool(s.server)
	tools.AddExcelSortRangeTool(s.server)
	tools.AddExcelAutoFilterTool(s.server)
	tools.AddExcelConditionalFormatTool(s.server)
	return s
}

func (s *ExcelServer) Start() error {
	return server.ServeStdio(s.server)
}
