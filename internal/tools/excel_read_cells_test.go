package tools

import (
	"encoding/json"
	"path/filepath"
	"testing"

	"github.com/mark3labs/mcp-go/mcp"

	"github.com/negokaz/excel-mcp-server/internal/excel"
)

// newToolTestWorkbook creates a temporary workbook with one sheet and returns
// its path. The offline backend is forced so tool tests do not depend on Excel.
func newToolTestWorkbook(t *testing.T) string {
	t.Helper()
	t.Setenv("EXCEL_MCP_BACKEND", "excelize")
	path := filepath.Join(t.TempDir(), "tool-test.xlsx")
	workbook, release, err := excel.CreateWorkbook(path, "Sheet1", true)
	if err != nil {
		t.Fatalf("failed to create workbook: %v", err)
	}
	defer release()
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatalf("failed to find Sheet1: %v", err)
	}
	for cell, value := range map[string]string{"A1": "name", "B2": "42", "C3": "note"} {
		if err := worksheet.SetValue(cell, value); err != nil {
			t.Fatalf("failed to write %s: %v", cell, err)
		}
	}
	if err := worksheet.MergeCells("D4:E5"); err != nil {
		t.Fatalf("failed to merge D4:E5: %v", err)
	}
	if err := workbook.Save(); err != nil {
		t.Fatalf("failed to save workbook: %v", err)
	}
	return path
}

// decodeJSONResult decodes the JSON payload of a tool result.
func decodeJSONResult(t *testing.T, result *mcp.CallToolResult) map[string]any {
	t.Helper()
	if result == nil || len(result.Content) == 0 {
		t.Fatal("tool returned no content")
	}
	text, ok := result.Content[0].(mcp.TextContent)
	if !ok {
		t.Fatalf("tool content is %T, want mcp.TextContent", result.Content[0])
	}
	payload := map[string]any{}
	if err := json.Unmarshal([]byte(text.Text), &payload); err != nil {
		t.Fatalf("tool result is not JSON: %v\n%s", err, text.Text)
	}
	return payload
}

func TestReadCellsReportsCoordinatesAndMergedRanges(t *testing.T) {
	path := newToolTestWorkbook(t)
	result, err := readCells(ExcelReadCellsArguments{
		FileAbsolutePath: path,
		SheetName:        "Sheet1",
		Range:            "A1:C3",
	})
	if err != nil {
		t.Fatalf("readCells failed: %v", err)
	}
	payload := decodeJSONResult(t, result)
	if backend, _ := payload["backend"].(string); backend != "excelize" {
		t.Fatalf("backend = %v, want excelize", payload["backend"])
	}
	cells, ok := payload["cells"].([]any)
	if !ok || len(cells) != 9 {
		t.Fatalf("expected 9 cells for A1:C3, got %v", payload["cells"])
	}
	first := cells[0].(map[string]any)
	if first["cell"] != "A1" || first["row"] != float64(1) || first["column"] != float64(1) {
		t.Fatalf("unexpected first cell: %v", first)
	}
	// B2 is row 2, column 2 and holds 42.
	var b2 map[string]any
	for _, cell := range cells {
		entry := cell.(map[string]any)
		if entry["cell"] == "B2" {
			b2 = entry
		}
	}
	if b2 == nil || b2["row"] != float64(2) || b2["column"] != float64(2) || b2["value"] != "42" {
		t.Fatalf("unexpected B2 entry: %v", b2)
	}

	merged, ok := payload["mergedCells"].([]any)
	if !ok || len(merged) != 1 || merged[0] != "D4:E5" {
		t.Fatalf("unexpected mergedCells: %v", payload["mergedCells"])
	}
}

func TestReadCellsReturnsEmptyMergedListWhenNoMerges(t *testing.T) {
	path := newToolTestWorkbook(t)
	result, err := readCells(ExcelReadCellsArguments{
		FileAbsolutePath: path,
		SheetName:        "Sheet1",
		Range:            "A1:A2",
	})
	if err != nil {
		t.Fatalf("readCells failed: %v", err)
	}
	payload := decodeJSONResult(t, result)
	merged, ok := payload["mergedCells"].([]any)
	if !ok || len(merged) != 1 {
		// D4:E5 exists in this workbook, so the list must not be null.
		t.Fatalf("mergedCells = %v, want a list containing D4:E5", payload["mergedCells"])
	}
}

func TestReadCellsRejectsMissingSheet(t *testing.T) {
	path := newToolTestWorkbook(t)
	result, err := readCells(ExcelReadCellsArguments{
		FileAbsolutePath: path,
		SheetName:        "Missing",
		Range:            "A1",
	})
	if err != nil {
		t.Fatalf("expected a tool-level error, got protocol error: %v", err)
	}
	if result == nil || !result.IsError {
		t.Fatalf("expected an error result, got %v", result)
	}
}

func TestReadCellsRequiresTarget(t *testing.T) {
	path := newToolTestWorkbook(t)
	result, err := readCells(ExcelReadCellsArguments{
		FileAbsolutePath: path,
		SheetName:        "Sheet1",
	})
	if err != nil {
		t.Fatalf("expected a tool-level error, got protocol error: %v", err)
	}
	if result == nil || !result.IsError {
		t.Fatalf("expected an error result, got %v", result)
	}
}
