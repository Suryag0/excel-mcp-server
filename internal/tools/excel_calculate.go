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

const maxCalculateCells = 5000

type ExcelCalculateArguments struct {
	FileAbsolutePath string   `zog:"fileAbsolutePath"`
	SheetName        string   `zog:"sheetName"`
	Range            string   `zog:"range"`
	Cells            []string `zog:"cells"`
}

var excelCalculateArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"range":            z.String(),
	"cells":            z.Slice(z.String()),
})

type calculatedCell struct {
	Cell    string `json:"cell"`
	Formula string `json:"formula,omitempty"`
	Value   string `json:"value,omitempty"`
	Reason  string `json:"reason,omitempty"`
}

func AddExcelCalculateTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_calculate",
		mcp.WithDescription("Evaluate formulas offline (excelize formula engine) or in the live Excel instance (OLE). Unsupported formulas are reported."),
		mcp.WithTitleAnnotation("Calculate formulas"),
		mcp.WithReadOnlyHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name in the Excel file")),
		mcp.WithString("range", mcp.Description("Range of cells to calculate, for example \"B1:B100\"")),
		mcp.WithArray("cells", mcp.Description("Individual cells to calculate"), mcp.Items(map[string]any{"type": "string"})),
	), handleCalculate)
}

func handleCalculate(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelCalculateArguments{}
	if issues := excelCalculateArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	refs, err := collectCellRefs(args.Range, args.Cells, maxCalculateCells)
	if err != nil && strings.TrimSpace(args.Range) == "" && len(args.Cells) == 0 {
		// No explicit target: calculate the whole used range of the sheet.
		workbook, release, openErr := excel.OpenFile(args.FileAbsolutePath)
		if openErr != nil {
			return nil, openErr
		}
		worksheet, findErr := workbook.FindSheet(args.SheetName)
		if findErr != nil {
			release()
			return imcp.NewToolResultInvalidArgumentError(findErr.Error()), nil
		}
		dimension, dimErr := worksheet.GetDimention()
		worksheet.Release()
		release()
		if dimErr != nil {
			return nil, dimErr
		}
		refs, err = collectCellRefs(dimension, nil, maxCalculateCells)
	}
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

	calculated := make([]calculatedCell, 0, len(refs))
	uncalculated := make([]calculatedCell, 0)
	for _, ref := range refs {
		cell := ref.Name()
		formula, _ := worksheet.GetFormula(cell)
		if !strings.HasPrefix(formula, "=") {
			formula = ""
		}
		value, err := worksheet.Calculate(cell)
		if err != nil {
			uncalculated = append(uncalculated, calculatedCell{
				Cell:    cell,
				Formula: formula,
				Reason:  err.Error(),
			})
			continue
		}
		calculated = append(calculated, calculatedCell{
			Cell:    cell,
			Formula: formula,
			Value:   value,
		})
	}
	return newJSONResult(map[string]any{
		"backend":           workbook.GetBackendName(),
		"sheet":             args.SheetName,
		"calculated":        calculated,
		"uncalculated":      uncalculated,
		"calculatedCount":   len(calculated),
		"uncalculatedCount": len(uncalculated),
	})
}
