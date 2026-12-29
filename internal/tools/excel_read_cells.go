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

const maxReadCells = 10000

type ExcelReadCellsArguments struct {
	FileAbsolutePath string   `zog:"fileAbsolutePath"`
	SheetName        string   `zog:"sheetName"`
	Range            string   `zog:"range"`
	Cells            []string `zog:"cells"`
	IncludeStyle     bool     `zog:"includeStyle"`
	Calculate        bool     `zog:"calculate"`
}

var excelReadCellsArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"range":            z.String(),
	"cells":            z.Slice(z.String()),
	"includeStyle":     z.Bool().Default(false),
	"calculate":        z.Bool().Default(false),
})

type cellReadResult struct {
	Cell           string           `json:"cell"`
	Row            int              `json:"row"`
	Column         int              `json:"column"`
	Value          string           `json:"value"`
	Formula        string           `json:"formula,omitempty"`
	Type           string           `json:"type"`
	Calculated     string           `json:"calculated,omitempty"`
	CalculateError string           `json:"calculateError,omitempty"`
	Style          *excel.CellStyle `json:"style,omitempty"`
}

func AddExcelReadCellsTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_read_cells",
		mcp.WithDescription("Read individual cells (value, formula, type and optional style) in one call."),
		mcp.WithTitleAnnotation("Read cells"),
		mcp.WithReadOnlyHintAnnotation(true),
		mcp.WithString("fileAbsolutePath",
			mcp.Required(),
			mcp.Description("Absolute path to the Excel file"),
		),
		mcp.WithString("sheetName",
			mcp.Required(),
			mcp.Description("Sheet name in the Excel file"),
		),
		mcp.WithString("range",
			mcp.Description("A1 range to read, for example \"A1:C10\". Accepts comma separated cells and ranges."),
		),
		mcp.WithArray("cells",
			mcp.Description("List of individual cells or ranges, for example [\"B2\", \"D5\", \"A1:A3\"]"),
			mcp.Items(map[string]any{"type": "string"}),
		),
		mcp.WithBoolean("includeStyle",
			mcp.Description("Include style information for each cell"),
		),
		mcp.WithBoolean("calculate",
			mcp.Description("Evaluate formulas instead of reading the cached value"),
		),
	), handleReadCells)
}

func handleReadCells(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelReadCellsArguments{}
	if issues := excelReadCellsArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	return readCells(args)
}

func readCells(args ExcelReadCellsArguments) (*mcp.CallToolResult, error) {
	refs, err := collectCellRefs(args.Range, args.Cells, maxReadCells)
	if err != nil {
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

	results := make([]cellReadResult, 0, len(refs))
	for _, ref := range refs {
		cell := ref.Name()
		result := cellReadResult{Cell: cell, Row: ref.Row, Column: ref.Col}
		result.Value, err = worksheet.GetValue(cell)
		if err != nil {
			result.CalculateError = err.Error()
		}
		result.Type, err = worksheet.GetCellType(cell)
		if err != nil {
			result.Type = "unknown"
		}
		formula, formulaErr := worksheet.GetFormula(cell)
		if formulaErr == nil && strings.HasPrefix(formula, "=") {
			result.Formula = formula
		}
		if args.Calculate {
			calculated, err := worksheet.Calculate(cell)
			if err != nil {
				result.CalculateError = err.Error()
			} else {
				result.Calculated = calculated
			}
		}
		if args.IncludeStyle {
			style, err := worksheet.GetCellStyle(cell)
			if err == nil {
				result.Style = style
			}
		}
		results = append(results, result)
	}

	merged, mergedErr := worksheet.GetMergedCells()
	if mergedErr != nil && !errors.Is(mergedErr, excel.ErrNotSupported) {
		return nil, mergedErr
	}
	if merged == nil {
		merged = []string{}
	}
	return newJSONResult(map[string]any{
		"backend":     workbook.GetBackendName(),
		"sheet":       args.SheetName,
		"count":       len(results),
		"cells":       results,
		"mergedCells": merged,
	})
}
