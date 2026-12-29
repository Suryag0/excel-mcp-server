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

type ExcelWriteCellsArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	ReturnValue      bool   `zog:"return_value"`
}

var excelWriteCellsArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"returnValue":      z.Bool().Default(false),
})

type writtenCell struct {
	Cell    string `json:"cell"`
	Kind    string `json:"kind"`
	Content string `json:"content"`
}

func AddExcelWriteCellsTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_write_cells",
		mcp.WithDescription("Write scattered cells in one call. Each cell may hold a value or a formula."),
		mcp.WithTitleAnnotation("Write cells"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath",
			mcp.Required(),
			mcp.Description("Absolute path to the Excel file"),
		),
		mcp.WithString("sheetName",
			mcp.Required(),
			mcp.Description("Sheet name in the Excel file"),
		),
		mcp.WithArray("cells",
			mcp.Required(),
			mcp.Description("Cells to write. Example: [{\"cell\":\"B2\",\"value\":10},{\"cell\":\"D5\",\"formula\":\"=SUM(B2:B4)\"}]"),
			mcp.Items(map[string]any{
				"type": "object",
				"properties": map[string]any{
					"cell":    map[string]any{"type": "string"},
					"value":   map[string]any{"description": "Plain value (string, number, boolean or null)"},
					"formula": map[string]any{"type": "string"},
				},
				"required": []string{"cell"},
			}),
		),
		mcp.WithBoolean("return_value",
			mcp.Description("Echo every written cell back in the response (default false: only the count is returned)"),
		),
	), handleWriteCells)
}

type preparedWrite struct {
	cell    string
	kind    string
	content string
	value   any
}

func handleWriteCells(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelWriteCellsArguments{}
	if issues := excelWriteCellsArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	rawCells, ok := request.GetArguments()["cells"].([]any)
	if !ok || len(rawCells) == 0 {
		return imcp.NewToolResultInvalidArgumentError("cells must be a non-empty array"), nil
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

	// First pass: validate every entry before touching the sheet so an invalid
	// entry can never leave the sheet half-written.
	writes := make([]preparedWrite, 0, len(rawCells))
	for index, raw := range rawCells {
		entry, ok := raw.(map[string]any)
		if !ok {
			return imcp.NewToolResultInvalidArgumentError(fmt.Sprintf("cells[%d] must be an object", index)), nil
		}
		cell, _ := entry["cell"].(string)
		if strings.TrimSpace(cell) == "" {
			return imcp.NewToolResultInvalidArgumentError(fmt.Sprintf("cells[%d].cell is required", index)), nil
		}
		start, end, parseErr := excel.ParseA1Range(cell)
		if parseErr != nil {
			return imcp.NewToolResultInvalidArgumentError(fmt.Sprintf("cells[%d].cell: %v", index, parseErr)), nil
		}
		if start != end {
			return imcp.NewToolResultInvalidArgumentError(fmt.Sprintf("cells[%d].cell must be a single cell; use excel_write_to_sheet for ranges", index)), nil
		}
		cell = start.Name()
		formula, hasFormula := entry["formula"].(string)
		value, hasValue := entry["value"]
		if hasFormula && strings.TrimSpace(formula) != "" {
			if !strings.HasPrefix(strings.TrimSpace(formula), "=") {
				formula = "=" + formula
			}
			writes = append(writes, preparedWrite{cell: cell, kind: "formula", content: formula})
			continue
		}
		if !hasValue {
			return imcp.NewToolResultInvalidArgumentError(fmt.Sprintf("cells[%d] must have value or formula", index)), nil
		}
		writes = append(writes, preparedWrite{cell: cell, kind: "value", content: fmt.Sprint(value), value: value})
	}

	// Second pass: apply the validated writes.
	written := make([]writtenCell, 0, len(writes))
	for _, write := range writes {
		if write.kind == "formula" {
			if err := worksheet.SetFormula(write.cell, write.content); err != nil {
				return nil, err
			}
		} else {
			if err := worksheet.SetValue(write.cell, write.value); err != nil {
				return nil, err
			}
		}
		written = append(written, writtenCell{Cell: write.cell, Kind: write.kind, Content: write.content})
	}

	if err := workbook.Save(); err != nil {
		return nil, err
	}
	result := map[string]any{
		"backend": workbook.GetBackendName(),
		"sheet":   args.SheetName,
		"written": len(written),
	}
	if args.ReturnValue {
		result["cells"] = written
	}
	return newJSONResult(result)
}
