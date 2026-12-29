package excel

import (
	"os"
	"path/filepath"
	"runtime"
	"testing"
	"time"

	"github.com/go-ole/go-ole/oleutil"
)

// oleTestWorkbook prepares a temporary workbook and a live Excel instance for
// OLE integration tests. It skips (rather than fails) when Excel is not
// installed or cannot be automated, so the suite stays runnable everywhere.
func oleTestWorkbook(t *testing.T) (path string, workbook *OleExcel, sheet Worksheet) {
	t.Helper()
	if runtime.GOOS != "windows" {
		t.Skip("OLE automation is only available on Windows")
	}
	if os.Getenv("EXCEL_MCP_SKIP_OLE_TESTS") != "" {
		t.Skip("OLE tests disabled through EXCEL_MCP_SKIP_OLE_TESTS")
	}

	dir, err := os.MkdirTemp("", "ole-integration-*")
	if err != nil {
		t.Fatalf("failed to create temp dir: %v", err)
	}
	path = filepath.Join(dir, "ole-integration.xlsx")
	_, releaseCreated, err := CreateWorkbook(path, "Sheet1", true)
	if err != nil {
		os.RemoveAll(dir)
		t.Fatalf("failed to create test workbook: %v", err)
	}
	releaseCreated()

	oleWorkbook, release, err := NewExcelOleWithNewObject(path)
	if err != nil {
		os.RemoveAll(dir)
		t.Skipf("Excel OLE automation is not available: %v", err)
	}
	worksheet, err := oleWorkbook.FindSheet("Sheet1")
	if err != nil {
		release()
		os.RemoveAll(dir)
		t.Fatalf("failed to find Sheet1 through OLE: %v", err)
	}

	t.Cleanup(func() {
		worksheet.Release()
		// Close the workbook before releasing the COM objects so Excel lets go
		// of the file; then wait for the process to exit before deleting it.
		oleutil.CallMethod(oleWorkbook.workbook, "Close", false)
		release()
		for attempt := 0; attempt < 20; attempt++ {
			if err := os.RemoveAll(dir); err == nil {
				return
			}
			time.Sleep(250 * time.Millisecond)
		}
		t.Logf("could not remove temp dir %s (Excel still holds the file)", dir)
	})
	return path, oleWorkbook, worksheet
}

func TestOleBackendNameAndSheets(t *testing.T) {
	_, workbook, _ := oleTestWorkbook(t)
	if name := workbook.GetBackendName(); name != "ole" {
		t.Fatalf("backend name = %q, want ole", name)
	}
	sheets, err := workbook.GetSheets()
	if err != nil {
		t.Fatalf("GetSheets failed: %v", err)
	}
	if len(sheets) != 1 {
		t.Fatalf("expected 1 sheet, got %d", len(sheets))
	}
	name, err := sheets[0].Name()
	if err != nil {
		t.Fatalf("sheet Name failed: %v", err)
	}
	if name != "Sheet1" {
		t.Fatalf("sheet name = %q, want Sheet1", name)
	}
}

func TestOleSetValueAndFormula(t *testing.T) {
	path, workbook, worksheet := oleTestWorkbook(t)

	if err := worksheet.SetValue("A1", 10); err != nil {
		t.Fatalf("SetValue A1 failed: %v", err)
	}
	if err := worksheet.SetValue("A2", 32); err != nil {
		t.Fatalf("SetValue A2 failed: %v", err)
	}
	if err := worksheet.SetFormula("A3", "=A1+A2"); err != nil {
		t.Fatalf("SetFormula A3 failed: %v", err)
	}

	if value, err := worksheet.GetValue("A3"); err != nil || value != "42" {
		t.Fatalf("A3 calculated value = %q, err %v; want 42", value, err)
	}
	if formula, err := worksheet.GetFormula("A3"); err != nil || formula != "=A1+A2" {
		t.Fatalf("A3 formula = %q, err %v; want =A1+A2", formula, err)
	}

	// Save through Excel, then confirm the values reached the file on disk with
	// the independent offline backend.
	if err := workbook.Save(); err != nil {
		t.Fatalf("Save failed: %v", err)
	}
	offline, release, err := openExcelizeFile(path)
	if err != nil {
		t.Fatalf("failed to reopen saved workbook: %v", err)
	}
	defer release()
	sheet, err := offline.FindSheet("Sheet1")
	if err != nil {
		t.Fatalf("failed to find Sheet1 offline: %v", err)
	}
	if value, err := sheet.GetValue("A1"); err != nil || value != "10" {
		t.Fatalf("saved A1 = %q, err %v; want 10", value, err)
	}
	if value, err := sheet.GetValue("A3"); err != nil || value != "42" {
		t.Fatalf("saved A3 = %q, err %v; want 42", value, err)
	}
}

func TestOleDimensionCoversWrittenCells(t *testing.T) {
	_, _, worksheet := oleTestWorkbook(t)
	if err := worksheet.SetValue("A1", "first"); err != nil {
		t.Fatalf("SetValue A1 failed: %v", err)
	}
	if err := worksheet.SetValue("C5", "last"); err != nil {
		t.Fatalf("SetValue C5 failed: %v", err)
	}
	dimension, err := worksheet.GetDimention()
	if err != nil {
		t.Fatalf("GetDimention failed: %v", err)
	}
	start, end, err := ParseA1Range(dimension)
	if err != nil {
		t.Fatalf("unexpected dimension %q: %v", dimension, err)
	}
	if start.Row > 1 || start.Col > 1 || end.Row < 5 || end.Col < 3 {
		t.Fatalf("dimension %q does not cover A1:C5", dimension)
	}
}
