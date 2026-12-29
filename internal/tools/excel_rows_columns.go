package tools

import (
	"context"
	"fmt"
	"strings"

	z "github.com/Oudwins/zog"
	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"

	"github.com/negokaz/excel-mcp-server/internal/excel"
	imcp "github.com/negokaz/excel-mcp-server/internal/mcp"
)

type ExcelRowsColumnsArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	Dimension        string `zog:"dimension"`
	Start            string `zog:"start"`
	Count            int    `zog:"count"`
}

var excelRowsColumnsArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"dimension":        z.String().Required(),
	"start":            z.String().Required(),
	"count":            z.Int().GT(0).Default(1),
})

func AddExcelInsertRowsColumnsTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_insert_rows_or_columns",
		mcp.WithDescription("Insert rows or columns into a worksheet. Data and formula references below/right of the insertion point are shifted."),
		mcp.WithTitleAnnotation("Insert rows or columns"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name in the Excel file")),
		mcp.WithString("dimension", mcp.Required(), mcp.Description("Either \"rows\" or \"columns\"")),
		mcp.WithString("start", mcp.Required(), mcp.Description("Row number (e.g. \"2\") or column letter (e.g. \"C\")")),
		mcp.WithNumber("count", mcp.Description("Number of rows/columns to insert (default 1)")),
	), handleInsertRowsColumns)
}

func AddExcelDeleteRowsColumnsTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_delete_rows_or_columns",
		mcp.WithDescription("Delete rows or columns from a worksheet. Formula references are adjusted by the backend."),
		mcp.WithTitleAnnotation("Delete rows or columns"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name in the Excel file")),
		mcp.WithString("dimension", mcp.Required(), mcp.Description("Either \"rows\" or \"columns\"")),
		mcp.WithString("start", mcp.Required(), mcp.Description("Row number (e.g. \"2\") or column letter (e.g. \"C\")")),
		mcp.WithNumber("count", mcp.Description("Number of rows/columns to delete (default 1)")),
	), handleDeleteRowsColumns)
}

func handleInsertRowsColumns(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelRowsColumnsArguments{}
	if issues := excelRowsColumnsArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	return changeRowsColumns(args, "insert")
}

func handleDeleteRowsColumns(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelRowsColumnsArguments{}
	if issues := excelRowsColumnsArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	return changeRowsColumns(args, "delete")
}

func changeRowsColumns(args ExcelRowsColumnsArguments, action string) (*mcp.CallToolResult, error) {
	dimension := strings.ToLower(strings.TrimSpace(args.Dimension))
	switch dimension {
	case "row", "rows":
		dimension = "rows"
	case "column", "columns", "col", "cols":
		dimension = "columns"
	default:
		return imcp.NewToolResultInvalidArgumentError("dimension must be rows or columns"), nil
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

	normalizedStart := args.Start
	if dimension == "rows" {
		row, err := parsePositiveInt(args.Start)
		if err != nil {
			return imcp.NewToolResultInvalidArgumentError(fmt.Sprintf("invalid row: %s", args.Start)), nil
		}
		normalizedStart = fmt.Sprint(row)
		if action == "insert" {
			err = worksheet.InsertRows(row, args.Count)
		} else {
			err = worksheet.DeleteRows(row, args.Count)
		}
		if err != nil {
			return nil, err
		}
	} else {
		column, err := parseColumnIndex(args.Start)
		if err != nil {
			return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
		}
		startName, err := columnNumberToName(column)
		if err != nil {
			return nil, err
		}
		normalizedStart = startName
		if action == "insert" {
			err = worksheet.InsertColumns(column, args.Count)
		} else {
			err = worksheet.DeleteColumns(column, args.Count)
		}
		if err != nil {
			return nil, err
		}
	}

	if err := workbook.Save(); err != nil {
		return nil, err
	}
	usedRange, _ := worksheet.GetDimention()
	return newJSONResult(map[string]any{
		"backend":   workbook.GetBackendName(),
		"sheet":     args.SheetName,
		"action":    action,
		"dimension": dimension,
		"start":     normalizedStart,
		"count":     args.Count,
		"usedRange": usedRange,
	})
}
