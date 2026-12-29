package tools

import (
	"context"

	z "github.com/Oudwins/zog"
	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"

	"github.com/negokaz/excel-mcp-server/internal/excel"
	imcp "github.com/negokaz/excel-mcp-server/internal/mcp"
)

type ExcelCreateWorkbookArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	Overwrite        bool   `zog:"overwrite"`
}

var excelCreateWorkbookArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Default("Sheet1"),
	"overwrite":        z.Bool().Default(false),
})

func AddExcelCreateWorkbookTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_create_workbook",
		mcp.WithDescription("Create a new Excel workbook with one worksheet."),
		mcp.WithTitleAnnotation("Create workbook"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath",
			mcp.Required(),
			mcp.Description("Absolute path of the new .xlsx file"),
		),
		mcp.WithString("sheetName",
			mcp.Description("Name of the first worksheet"),
		),
		mcp.WithBoolean("overwrite",
			mcp.Description("Overwrite the file if it already exists"),
		),
	), handleCreateWorkbook)
}

func handleCreateWorkbook(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelCreateWorkbookArguments{}
	if issues := excelCreateWorkbookArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	workbook, release, err := excel.CreateWorkbook(args.FileAbsolutePath, args.SheetName, args.Overwrite)
	if err != nil {
		return newJSONErrorResult(map[string]any{"created": false, "error": err.Error()})
	}
	defer release()
	return newJSONResult(map[string]any{
		"created":   true,
		"backend":   workbook.GetBackendName(),
		"path":      args.FileAbsolutePath,
		"sheetName": args.SheetName,
	})
}
