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

type ExcelFindReferencesArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
}

var excelFindReferencesArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
})

type ExcelRenameSheetArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	OldName          string `zog:"oldName"`
	NewName          string `zog:"newName"`
}

var excelRenameSheetArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"oldName":          z.String().Required(),
	"newName":          z.String().Required(),
})

type ExcelDeleteSheetArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	OnReferences     string `zog:"onReferences"`
}

var excelDeleteSheetArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"onReferences":     z.String().Default("error"),
})

func AddExcelFindReferencesTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_find_references",
		mcp.WithDescription("List cells, defined names, data validations, conditional formats and pivot sources that reference a sheet."),
		mcp.WithTitleAnnotation("Find sheet references"),
		mcp.WithReadOnlyHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name to search for")),
	), handleFindReferences)
}

func AddExcelRenameSheetTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_rename_sheet",
		mcp.WithDescription("Rename a sheet and rewrite formulas, defined names, data validations and conditional formats that reference it."),
		mcp.WithTitleAnnotation("Rename sheet"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("oldName", mcp.Required(), mcp.Description("Current sheet name")),
		mcp.WithString("newName", mcp.Required(), mcp.Description("New sheet name")),
	), handleRenameSheet)
}

func AddExcelDeleteSheetTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_delete_sheet",
		mcp.WithDescription("Delete a sheet. onReferences=error (default) refuses if the sheet is referenced, ref rewrites references to #REF!, force deletes anyway."),
		mcp.WithTitleAnnotation("Delete sheet"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet to delete")),
		mcp.WithString("onReferences", mcp.Description("error (default), ref or force")),
	), handleDeleteSheet)
}

func handleFindReferences(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelFindReferencesArguments{}
	if issues := excelFindReferencesArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	workbook, release, err := excel.OpenFile(args.FileAbsolutePath)
	if err != nil {
		return nil, err
	}
	defer release()
	if _, err := workbook.FindSheet(args.SheetName); err != nil {
		return imcp.NewToolResultInvalidArgumentError(err.Error()), nil
	}
	refs, truncated, err := workbook.FindSheetReferences(args.SheetName)
	if err != nil {
		return nil, err
	}
	warnings := make([]string, 0)
	if truncated {
		warnings = append(warnings, fmt.Sprintf("the scan stopped after %d cells; results may be incomplete", 200000))
	}
	if workbook.GetBackendName() == "ole" {
		warnings = append(warnings, "the OLE backend relies on Excel to keep references consistent and does not scan them")
	}
	return newJSONResult(map[string]any{
		"backend":    workbook.GetBackendName(),
		"sheet":      args.SheetName,
		"total":      len(refs),
		"truncated":  truncated,
		"references": refs,
		"warnings":   warnings,
	})
}

func handleRenameSheet(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelRenameSheetArguments{}
	if issues := excelRenameSheetArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	if strings.TrimSpace(args.NewName) == "" {
		return imcp.NewToolResultInvalidArgumentError("newName is required"), nil
	}
	workbook, release, err := excel.OpenFile(args.FileAbsolutePath)
	if err != nil {
		return nil, err
	}
	defer release()
	rewritten, warnings, err := workbook.RenameSheet(args.OldName, args.NewName)
	if err != nil {
		return newJSONErrorResult(map[string]any{
			"backend": workbook.GetBackendName(),
			"renamed": false,
			"error":   err.Error(),
		})
	}
	if err := workbook.Save(); err != nil {
		return nil, err
	}
	return newJSONResult(map[string]any{
		"backend":   workbook.GetBackendName(),
		"renamed":   true,
		"oldName":   args.OldName,
		"newName":   args.NewName,
		"rewritten": rewritten,
		"warnings":  warnings,
	})
}

func handleDeleteSheet(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelDeleteSheetArguments{}
	if issues := excelDeleteSheetArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	mode := excel.DeleteSheetMode(strings.ToLower(strings.TrimSpace(args.OnReferences)))
	if mode != excel.DeleteSheetModeError && mode != excel.DeleteSheetModeRef && mode != excel.DeleteSheetModeForce {
		return imcp.NewToolResultInvalidArgumentError("onReferences must be error, ref or force"), nil
	}
	workbook, release, err := excel.OpenFile(args.FileAbsolutePath)
	if err != nil {
		return nil, err
	}
	defer release()
	refs, err := workbook.DeleteSheet(args.SheetName, mode)
	if err != nil {
		return newJSONErrorResult(map[string]any{
			"backend":      workbook.GetBackendName(),
			"deleted":      false,
			"sheet":        args.SheetName,
			"onReferences": mode,
			"error":        err.Error(),
			"references":   refs,
		})
	}
	if err := workbook.Save(); err != nil {
		return nil, err
	}
	return newJSONResult(map[string]any{
		"backend":      workbook.GetBackendName(),
		"deleted":      true,
		"sheet":        args.SheetName,
		"onReferences": mode,
		"references":   refs,
	})
}
