package tools

import (
	"context"
	"strings"

	z "github.com/Oudwins/zog"
	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"

	"github.com/negokaz/excel-mcp-server/internal/excel"
	imcp "github.com/negokaz/excel-mcp-server/internal/mcp"
)

type ExcelSortRangeArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	Range            string `zog:"range"`
	SortColumn       string `zog:"sortColumn"`
	Order            string `zog:"order"`
	HasHeader        bool   `zog:"hasHeader"`
	CaseSensitive    bool   `zog:"caseSensitive"`
}

var excelSortRangeArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"range":            z.String().Required(),
	"sortColumn":       z.String().Required(),
	"order":            z.String().Default("asc"),
	"hasHeader":        z.Bool().Default(false),
	"caseSensitive":    z.Bool().Default(false),
})

func AddExcelSortRangeTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_sort_range",
		mcp.WithDescription("Sort a range by a column. Rows move together: values keep their type, formulas shift relative references, and styles follow the row. The OLE backend uses native Excel sort."),
		mcp.WithTitleAnnotation("Sort range"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name in the Excel file")),
		mcp.WithString("range", mcp.Required(), mcp.Description("Range to sort, for example \"A1:C100\"")),
		mcp.WithString("sortColumn", mcp.Required(), mcp.Description("Key column, for example \"C\" or \"3\"")),
		mcp.WithString("order", mcp.Description("asc (default) or desc")),
		mcp.WithBoolean("hasHeader", mcp.Description("Do not sort the first row")),
		mcp.WithBoolean("caseSensitive", mcp.Description("Case sensitive text comparison")),
	), handleSortRange)
}

func handleSortRange(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelSortRangeArguments{}
	if issues := excelSortRangeArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	order := strings.ToLower(strings.TrimSpace(args.Order))
	if order == "" {
		order = "asc"
	}
	if order != "asc" && order != "desc" {
		return imcp.NewToolResultInvalidArgumentError("order must be asc or desc"), nil
	}
	if _, err := parseColumnIndex(args.SortColumn); err != nil {
		return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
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

	valuesOnly, err := worksheet.SortRange(excel.SortOptions{
		Range:         args.Range,
		KeyColumn:     args.SortColumn,
		Ascending:     order == "asc",
		HasHeader:     args.HasHeader,
		CaseSensitive: args.CaseSensitive,
	})
	if err != nil {
		// Range/column/merge validation errors are caller mistakes; surface
		// them as tool-level errors so the client sees a readable message.
		if strings.Contains(err.Error(), "key column") ||
			strings.Contains(err.Error(), "merged cells") ||
			strings.Contains(err.Error(), "empty sort range") ||
			strings.Contains(err.Error(), "invalid range format") ||
			strings.Contains(err.Error(), "invalid cell reference") ||
			strings.Contains(err.Error(), "cell reference out of range") {
			return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
		}
		return nil, err
	}
	if err := workbook.Save(); err != nil {
		return nil, err
	}
	warnings := make([]string, 0)
	if valuesOnly {
		warnings = append(warnings, "the excelize backend sorts cell values only; formulas and styles do not move with the rows")
	}
	return newJSONResult(map[string]any{
		"backend":    workbook.GetBackendName(),
		"sheet":      args.SheetName,
		"range":      args.Range,
		"sortColumn": args.SortColumn,
		"order":      order,
		"valuesOnly": valuesOnly,
		"warnings":   warnings,
	})
}
