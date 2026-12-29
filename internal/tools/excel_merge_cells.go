package tools

import (
	"context"
	"errors"
	"strings"

	z "github.com/Oudwins/zog"
	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"

	"github.com/negokaz/excel-mcp-server/internal/excel"
	imcp "github.com/negokaz/excel-mcp-server/internal/mcp"
)

type ExcelMergeCellsArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	Range            string `zog:"range"`
	Action           string `zog:"action"`
}

var excelMergeCellsArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"range":            z.String(),
	"action":           z.String().Default("merge"),
})

func AddExcelMergeCellsTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_merge_cells",
		mcp.WithDescription("Merge, unmerge or list merged cells in a worksheet."),
		mcp.WithTitleAnnotation("Merge cells"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name in the Excel file")),
		mcp.WithString("range", mcp.Description("Range to merge or unmerge, for example \"A1:C1\". Required unless action is list.")),
		mcp.WithString("action", mcp.Description("merge (default), unmerge or list")),
	), handleMergeCells)
}

func handleMergeCells(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelMergeCellsArguments{}
	if issues := excelMergeCellsArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	return mergeCells(args)
}

func mergeCells(args ExcelMergeCellsArguments) (*mcp.CallToolResult, error) {
	action := strings.ToLower(strings.TrimSpace(args.Action))
	if action == "" {
		action = "merge"
	}
	if action != "merge" && action != "unmerge" && action != "list" {
		return imcp.NewToolResultInvalidArgumentError("action must be merge, unmerge or list"), nil
	}
	if action != "list" && strings.TrimSpace(args.Range) == "" {
		return imcp.NewToolResultInvalidArgumentError("range is required for merge and unmerge"), nil
	}

	workbook, release, err := excel.OpenFile(args.FileAbsolutePath)
	if err != nil {
		return nil, err
	}
	defer release()
	worksheet, err := workbook.FindSheet(args.SheetName)
	if err != nil {
		return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
	}
	defer worksheet.Release()

	warnings := make([]string, 0)
	switch action {
	case "merge":
		if err := worksheet.MergeCells(args.Range); err != nil {
			return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
		}
	case "unmerge":
		if err := worksheet.UnmergeCells(args.Range); err != nil {
			return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
		}
	}
	if action != "list" {
		if err := workbook.Save(); err != nil {
			return nil, err
		}
	}

	merged, err := worksheet.GetMergedCells()
	if err != nil {
		if errors.Is(err, excel.ErrNotSupported) {
			merged = []string{}
			warnings = append(warnings, "this backend cannot list merged cells")
		} else {
			return nil, err
		}
	}
	return newJSONResult(map[string]any{
		"backend":     workbook.GetBackendName(),
		"sheet":       args.SheetName,
		"action":      action,
		"range":       args.Range,
		"mergedCells": merged,
		"warnings":    warnings,
	})
}
