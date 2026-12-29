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

type ExcelAutoFilterArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	Range            string `zog:"range"`
	Clear            bool   `zog:"clear"`
}

var excelAutoFilterArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"range":            z.String(),
	"clear":            z.Bool().Default(false),
})

func AddExcelAutoFilterTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_auto_filter",
		mcp.WithDescription("Add an AutoFilter to a range. Optionally apply column filters, or clear the filter."),
		mcp.WithTitleAnnotation("AutoFilter"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name in the Excel file")),
		mcp.WithString("range", mcp.Description("Range for the AutoFilter, for example \"A1:C100\"")),
		mcp.WithBoolean("clear", mcp.Description("Remove the AutoFilter of the sheet")),
		mcp.WithArray("filters",
			mcp.Description("Column filters. Example: [{\"column\":\"C\",\"expression\":\"x > 100\"}]"),
			mcp.Items(map[string]any{
				"type": "object",
				"properties": map[string]any{
					"column":     map[string]any{"type": "string"},
					"expression": map[string]any{"type": "string"},
				},
				"required": []string{"column", "expression"},
			}),
		),
	), handleAutoFilter)
}

func handleAutoFilter(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelAutoFilterArguments{}
	if issues := excelAutoFilterArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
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

	if args.Clear {
		err := worksheet.ClearAutoFilter()
		if errors.Is(err, excel.ErrNotSupported) {
			return newJSONResult(map[string]any{
				"backend":  workbook.GetBackendName(),
				"sheet":    args.SheetName,
				"cleared":  false,
				"warnings": []string{"clearing an AutoFilter is not supported by the excelize backend"},
			})
		}
		if err != nil {
			return nil, err
		}
		if err := workbook.Save(); err != nil {
			return nil, err
		}
		return newJSONResult(map[string]any{
			"backend": workbook.GetBackendName(),
			"sheet":   args.SheetName,
			"cleared": true,
		})
	}

	if strings.TrimSpace(args.Range) == "" {
		return imcp.NewToolResultInvalidArgumentError("range is required unless clear is true"), nil
	}
	filters := make([]excel.FilterRule, 0)
	if rawFilters, ok := request.GetArguments()["filters"].([]any); ok {
		for _, raw := range rawFilters {
			entry, ok := raw.(map[string]any)
			if !ok {
				return imcp.NewToolResultInvalidArgumentError("filters must be objects with column and expression"), nil
			}
			column, _ := entry["column"].(string)
			expression, _ := entry["expression"].(string)
			if strings.TrimSpace(column) == "" || strings.TrimSpace(expression) == "" {
				return imcp.NewToolResultInvalidArgumentError("each filter needs column and expression"), nil
			}
			filters = append(filters, excel.FilterRule{Column: column, Expression: expression})
		}
	}

	if err := worksheet.SetAutoFilter(args.Range, filters); err != nil {
		return nil, err
	}
	if err := workbook.Save(); err != nil {
		return nil, err
	}
	return newJSONResult(map[string]any{
		"backend": workbook.GetBackendName(),
		"sheet":   args.SheetName,
		"range":   args.Range,
		"filters": filters,
		"applied": true,
	})
}
