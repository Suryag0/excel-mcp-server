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

type ExcelConditionalFormatArguments struct {
	FileAbsolutePath string `zog:"fileAbsolutePath"`
	SheetName        string `zog:"sheetName"`
	Range            string `zog:"range"`
	Action           string `zog:"action"`
}

var excelConditionalFormatArgumentsSchema = z.Struct(z.Shape{
	"fileAbsolutePath": z.String().Test(AbsolutePathTest()).Required(),
	"sheetName":        z.String().Required(),
	"range":            z.String(),
	"action":           z.String().Default("set"),
})

func AddExcelConditionalFormatTool(server *server.MCPServer) {
	server.AddTool(mcp.NewTool("excel_conditional_format",
		mcp.WithDescription("Apply, list or clear conditional formatting for a range."),
		mcp.WithTitleAnnotation("Conditional formatting"),
		mcp.WithDestructiveHintAnnotation(true),
		mcp.WithString("fileAbsolutePath", mcp.Required(), mcp.Description("Absolute path to the Excel file")),
		mcp.WithString("sheetName", mcp.Required(), mcp.Description("Sheet name in the Excel file")),
		mcp.WithString("range", mcp.Description("Range to format, for example \"A2:A100\"")),
		mcp.WithString("action", mcp.Description("set (default), list or clear")),
		mcp.WithArray("rules",
			mcp.Description("Rules to apply. Example: [{\"type\":\"cell\",\"criteria\":\">\",\"value\":\"100\",\"fillColor\":\"#FFC7CE\"}]"),
			mcp.Items(map[string]any{
				"type": "object",
				"properties": map[string]any{
					"type":      map[string]any{"type": "string"},
					"criteria":  map[string]any{"type": "string"},
					"operator":  map[string]any{"type": "string"},
					"value":     map[string]any{"type": "string"},
					"value2":    map[string]any{"type": "string"},
					"minValue":  map[string]any{"type": "string"},
					"maxValue":  map[string]any{"type": "string"},
					"fillColor": map[string]any{"type": "string"},
					"fontColor": map[string]any{"type": "string"},
					"bold":      map[string]any{"type": "boolean"},
				},
			}),
		),
	), handleConditionalFormat)
}

func handleConditionalFormat(ctx context.Context, request mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	args := ExcelConditionalFormatArguments{}
	if issues := excelConditionalFormatArgumentsSchema.Parse(request.Params.Arguments, &args); len(issues) != 0 {
		return imcp.NewToolResultZogIssueMap(issues), nil
	}
	action := strings.ToLower(strings.TrimSpace(args.Action))
	if action == "" {
		action = "set"
	}
	if action != "set" && action != "list" && action != "clear" {
		return imcp.NewToolResultInvalidArgumentError("action must be set, list or clear"), nil
	}
	if action != "list" && strings.TrimSpace(args.Range) == "" {
		return imcp.NewToolResultInvalidArgumentError("range is required for set and clear"), nil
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

	if action == "list" {
		formats, err := worksheet.GetConditionalFormats()
		if err != nil {
			return newJSONErrorResult(map[string]any{
				"backend": workbook.GetBackendName(),
				"error":   err.Error(),
			})
		}
		return newJSONResult(map[string]any{
			"backend": workbook.GetBackendName(),
			"sheet":   args.SheetName,
			"formats": formats,
		})
	}

	if action == "clear" {
		if err := worksheet.ClearConditionalFormats(args.Range); err != nil {
			return newJSONErrorResult(map[string]any{
				"backend": workbook.GetBackendName(),
				"cleared": false,
				"error":   err.Error(),
			})
		}
		if err := workbook.Save(); err != nil {
			return nil, err
		}
		return newJSONResult(map[string]any{
			"backend": workbook.GetBackendName(),
			"sheet":   args.SheetName,
			"range":   args.Range,
			"cleared": true,
		})
	}

	rawRules, ok := request.GetArguments()["rules"].([]any)
	if !ok || len(rawRules) == 0 {
		return imcp.NewToolResultInvalidArgumentError("rules must be a non-empty array for action=set"), nil
	}
	rules := make([]excel.ConditionalFormatRule, 0, len(rawRules))
	for index, raw := range rawRules {
		entry, ok := raw.(map[string]any)
		if !ok {
			return imcp.NewToolResultInvalidArgumentError(fmt.Sprintf("rules[%d] must be an object", index)), nil
		}
		rule := excel.ConditionalFormatRule{
			Type:      stringField(entry, "type"),
			Criteria:  stringField(entry, "criteria"),
			Value:     stringField(entry, "value"),
			Value2:    stringField(entry, "value2"),
			FillColor: stringField(entry, "fillColor"),
			FontColor: stringField(entry, "fontColor"),
		}
		if rule.Criteria == "" {
			rule.Criteria = stringField(entry, "operator")
		}
		if rule.Value == "" {
			rule.Value = stringField(entry, "minValue")
		}
		if rule.Value2 == "" {
			rule.Value2 = stringField(entry, "maxValue")
		}
		if value, ok := entry["bold"].(bool); ok {
			bold := value
			rule.Bold = &bold
		}
		if rule.Type == "" {
			rule.Type = "cell"
		}
		rules = append(rules, rule)
	}

	if err := worksheet.SetConditionalFormats(args.Range, rules); err != nil {
		return newJSONErrorResult(map[string]any{
			"backend": workbook.GetBackendName(),
			"applied": false,
			"error":   err.Error(),
		})
	}
	if err := workbook.Save(); err != nil {
		return nil, err
	}
	return newJSONResult(map[string]any{
		"backend": workbook.GetBackendName(),
		"sheet":   args.SheetName,
		"range":   args.Range,
		"applied": true,
		"rules":   rules,
	})
}

func stringField(entry map[string]any, key string) string {
	value, ok := entry[key]
	if !ok || value == nil {
		return ""
	}
	return fmt.Sprint(value)
}
