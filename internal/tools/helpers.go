package tools

import (
	"encoding/json"
	"fmt"
	"strconv"
	"strings"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/xuri/excelize/v2"

	"github.com/negokaz/excel-mcp-server/internal/excel"
)

// newJSONResult serializes a value as pretty printed JSON content.
func newJSONResult(value any) (*mcp.CallToolResult, error) {
	data, err := json.MarshalIndent(value, "", "  ")
	if err != nil {
		return nil, err
	}
	return mcp.NewToolResultText(string(data)), nil
}

// newJSONErrorResult returns JSON content with IsError set.
func newJSONErrorResult(value any) (*mcp.CallToolResult, error) {
	data, err := json.MarshalIndent(value, "", "  ")
	if err != nil {
		return nil, err
	}
	return &mcp.CallToolResult{
		Content: []mcp.Content{mcp.NewTextContent(string(data))},
		IsError: true,
	}, nil
}

// collectCellRefs turns either a range string and/or a list of cells into a
// de-duplicated list of cell references. Each entry in cells may itself be a
// comma separated list or a range.
func collectCellRefs(cellRange string, cells []string, limit int) ([]excel.CellRef, error) {
	var result []excel.CellRef
	seen := make(map[excel.CellRef]bool)
	add := func(refs []excel.CellRef) error {
		for _, ref := range refs {
			if seen[ref] {
				continue
			}
			seen[ref] = true
			result = append(result, ref)
			if limit > 0 && len(result) > limit {
				return fmt.Errorf("requested cells exceed the limit of %d", limit)
			}
		}
		return nil
	}

	if strings.TrimSpace(cellRange) != "" {
		refs, err := excel.ParseCellList(cellRange)
		if err != nil {
			return nil, err
		}
		if err := add(refs); err != nil {
			return nil, err
		}
	}
	for _, cell := range cells {
		if strings.TrimSpace(cell) == "" {
			continue
		}
		refs, err := excel.ParseCellList(cell)
		if err != nil {
			return nil, err
		}
		if err := add(refs); err != nil {
			return nil, err
		}
	}
	if len(result) == 0 {
		return nil, fmt.Errorf("either range or cells is required")
	}
	return result, nil
}

func parseColumnIndex(value string) (int, error) {
	value = strings.TrimSpace(value)
	if value == "" {
		return 0, fmt.Errorf("column is required")
	}
	if number, err := parsePositiveInt(value); err == nil {
		return number, nil
	}
	return cellNameToColumnNumber(value)
}

func parsePositiveInt(value string) (int, error) {
	number, err := strconv.Atoi(strings.TrimSpace(value))
	if err != nil {
		return 0, err
	}
	if number < 1 {
		return 0, fmt.Errorf("value must be positive")
	}
	return number, nil
}

func columnNumberToName(number int) (string, error) {
	name, err := excelize.ColumnNumberToName(number)
	if err != nil {
		return "", fmt.Errorf("invalid column number %d: %w", number, err)
	}
	return name, nil
}

func cellNameToColumnNumber(value string) (int, error) {
	normalized := strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(value), "$", ""))
	number, err := excelize.ColumnNameToNumber(normalized)
	if err != nil {
		return 0, fmt.Errorf("invalid column: %s", value)
	}
	if number < 1 || number > 16384 {
		return 0, fmt.Errorf("column out of range: %s", value)
	}
	return number, nil
}
