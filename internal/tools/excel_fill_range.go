package tools

import (
	"context"
	"fmt"
	"strconv"
	"strings"

	z "github.com/Oudwins/zog"
	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"

	"github.com/negokaz/excel-mcp-server/internal/excel"
	imcp "github.com/negokaz/excel-mcp-server/internal/mcp"
)

type ExcelFillRangeArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	TargetRange      string `zog:"targetRange"`
	FormulaR1C1      string `zog:"formulaR1C1"`
	Formula          string `zog:"formula"`
	SourceRange      string `zog:"sourceRange"`
	Direction        string `zog:"direction"`
	CopyStyles       bool   `zog:"copyStyles"`
}

var excelFillRangeArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"targetRange":      z.String().Required(),
	"formulaR1C1":      z.String(),
	"formula":          z.String(),
	"sourceRange":      z.String(),
	"direction":        z.String(),
	"copyStyles":       z.Bool().Default(false),
})

type fillSample struct {
	Cell    string `json:"cell"`
	Formula string `json:"formula,omitempty"`
	Value   string `json:"value,omitempty"`
}

func AddExcelFillRangeTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_fill_range",
		mcp.WithDescription("Fill a range or a list of cells with a formula template (R1C1 or {row} placeholders) or by copying an anchor cell, like Ctrl+D."),
		mcp.WithTitleAnnotation("Fill range"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath",
			mcp.Required(),
			mcp.Description("Absolute path to the Excel file"),
		),
		mcp.WithString("sheetName",
			mcp.Required(),
			mcp.Description("Sheet name in the Excel file"),
		),
		mcp.WithString("targetRange",
			mcp.Required(),
			mcp.Description("Cells to fill. Examples: \"B1:B100\", \"B1, B3, B5, B15\", \"A1:B5, D1:D5\""),
		),
		mcp.WithString("formulaR1C1",
			mcp.Description("R1C1 formula template, for example \"=VLOOKUP(RC[3],R2C1:R10C3,2,FALSE)\""),
		),
		mcp.WithString("formula",
			mcp.Description("A1 formula template with {row}, {col}, {colNum} or {cell} placeholders, for example \"=VLOOKUP(E{row},$A$2:$C$10,2,FALSE)\""),
		),
		mcp.WithString("sourceRange",
			mcp.Description("Anchor cell whose formula is copied with relative references (Ctrl+D behavior)"),
		),
		mcp.WithString("direction",
			mcp.Description("Optional hint: down, up, right or left (relative references are always adjusted from the anchor)"),
		),
		mcp.WithBoolean("copyStyles",
			mcp.Description("Copy the style of the anchor cell to every target cell (sourceRange mode only)"),
		),
	), handleFillRange)
}

func handleFillRange(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelFillRangeArguments{}
	if issues := excelFillRangeArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	return fillRange(args)
}

func fillRange(args ExcelFillRangeArguments) (*mcp.CallToolResult, error) {
	modes := 0
	if strings.TrimSpace(args.FormulaR1C1) != "" {
		modes++
	}
	if strings.TrimSpace(args.Formula) != "" {
		modes++
	}
	if strings.TrimSpace(args.SourceRange) != "" {
		modes++
	}
	if modes == 0 {
		return imcp.NewToolResultInvalidArgumentError("one of formulaR1C1, formula or sourceRange is required"), nil
	}
	if modes > 1 {
		return imcp.NewToolResultInvalidArgumentError("only one of formulaR1C1, formula or sourceRange may be used at a time"), nil
	}
	if args.CopyStyles && strings.TrimSpace(args.SourceRange) == "" {
		return imcp.NewToolResultInvalidArgumentError("copyStyles is only supported with sourceRange"), nil
	}

	targets, err := excel.ParseCellList(args.TargetRange)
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

	warnings := make([]string, 0)
	samples := make([]fillSample, 0, 6)
	refErrors := 0
	mode := "formula"
	var anchor excel.CellRef
	var sourceFormula string
	var sourceValue any
	var sourceStyle *excel.CellStyle

	switch {
	case strings.TrimSpace(args.FormulaR1C1) != "":
		mode = "r1c1"
	case strings.TrimSpace(args.Formula) != "":
		mode = "placeholder"
	default:
		mode = "source"
		start, end, err := excel.ParseA1Range(args.SourceRange)
		if err != nil {
			return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
		}
		if start != end {
			return imcp.NewToolResultInvalidArgumentError("sourceRange must be a single cell"), nil
		}
		anchor = start
		formula, err := worksheet.GetFormula(anchor.Name())
		if err != nil {
			return nil, err
		}
		if strings.HasPrefix(formula, "=") {
			sourceFormula = formula
		} else {
			value, err := worksheet.GetValue(anchor.Name())
			if err != nil {
				return nil, err
			}
			sourceValue = coerceFillValue(worksheet, anchor.Name(), value)
		}
		if args.CopyStyles {
			style, err := worksheet.GetCellStyle(anchor.Name())
			if err != nil {
				warnings = append(warnings, fmt.Sprintf("failed to read source style: %v", err))
			} else {
				sourceStyle = style
			}
		}
	}

	filled := 0
	for _, target := range targets {
		cell := target.Name()
		var formulaValue string
		var plainValue any
		hasFormula := false

		switch mode {
		case "r1c1":
			formulaValue, err = excel.ConvertR1C1ToA1(strings.TrimSpace(args.FormulaR1C1), cell)
			if err != nil {
				return nil, err
			}
			if !strings.HasPrefix(formulaValue, "=") {
				formulaValue = "=" + formulaValue
			}
			hasFormula = true
		case "placeholder":
			formulaValue, err = excel.ApplyFormulaTemplate(strings.TrimSpace(args.Formula), cell)
			if err != nil {
				return nil, err
			}
			hasFormula = true
		case "source":
			if sourceFormula == "" {
				plainValue = sourceValue
			} else {
				formulaValue, err = excel.ShiftFormula(sourceFormula, target.Row-anchor.Row, target.Col-anchor.Col)
				if err != nil {
					return nil, err
				}
				hasFormula = true
			}
		}

		if hasFormula {
			if strings.Contains(formulaValue, "#REF!") {
				refErrors++
			}
			if err := worksheet.SetFormula(cell, formulaValue); err != nil {
				return nil, err
			}
		} else {
			if err := worksheet.SetValue(cell, plainValue); err != nil {
				return nil, err
			}
		}
		if sourceStyle != nil && mode == "source" {
			if err := worksheet.SetCellStyle(cell, sourceStyle); err != nil {
				warnings = append(warnings, fmt.Sprintf("%s: failed to copy style: %v", cell, err))
			}
		}
		filled++
		if len(samples) < 5 || (len(samples) == 5 && filled == len(targets)) {
			sample := fillSample{Cell: cell}
			if hasFormula {
				sample.Formula = formulaValue
			} else {
				sample.Value = fmt.Sprint(plainValue)
			}
			samples = append(samples, sample)
		}
	}

	if err := workbook.Save(); err != nil {
		return nil, err
	}
	if refErrors > 0 {
		warnings = append(warnings, fmt.Sprintf("%d formula(s) produced #REF! because a relative reference went out of range", refErrors))
	}
	return newJSONResult(map[string]any{
		"backend":  workbook.GetBackendName(),
		"sheet":    args.SheetName,
		"mode":     mode,
		"target":   args.TargetRange,
		"filled":   filled,
		"samples":  samples,
		"warnings": warnings,
	})
}

// coerceFillValue converts a source cell value back to the type the cell
// actually has, so copying a numeric cell does not turn it into text and
// copying a text cell like "001" keeps its leading zeros.
func coerceFillValue(worksheet excel.Worksheet, cell string, value string) any {
	if value == "" {
		return ""
	}
	cellType, err := worksheet.GetCellType(cell)
	if err != nil {
		return value
	}
	switch cellType {
	case "number":
		if number, parseErr := strconv.ParseFloat(value, 64); parseErr == nil {
			return number
		}
	case "bool":
		return strings.EqualFold(value, "TRUE")
	}
	return value
}
