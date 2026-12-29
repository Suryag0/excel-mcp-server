package excel

import (
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func newExcelizeTestFile(t *testing.T) (*excelize.File, Excel) {
	t.Helper()
	file := excelize.NewFile()
	t.Cleanup(func() { file.Close() })
	return file, NewExcelizeExcel(file)
}

func TestStaleDimensionIsRepaired(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	if err := file.SetCellValue("Sheet1", "A1", "name"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Sheet1", "C5", "value"); err != nil {
		t.Fatal(err)
	}
	// Simulate a workbook written by a tool that never updated <dimension>.
	if err := file.SetSheetDimension("Sheet1", "A1"); err != nil {
		t.Fatal(err)
	}
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	dimension, err := worksheet.GetDimention()
	if err != nil {
		t.Fatal(err)
	}
	if dimension != "A1:C5" {
		t.Fatalf("got dimension %q, want A1:C5", dimension)
	}
}

func TestInsertAndDeleteRowsShiftData(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	for row := 1; row <= 3; row++ {
		cell, _ := excelize.CoordinatesToCellName(1, row)
		if err := file.SetCellValue("Sheet1", cell, row); err != nil {
			t.Fatal(err)
		}
	}
	if err := worksheet.InsertRows(2, 1); err != nil {
		t.Fatal(err)
	}
	if value, _ := worksheet.GetValue("A2"); value != "" {
		t.Fatalf("inserted row should be empty, got %q", value)
	}
	if value, _ := worksheet.GetValue("A3"); value != "2" {
		t.Fatalf("row 2 should have shifted to row 3, got %q", value)
	}
	if err := worksheet.DeleteRows(2, 1); err != nil {
		t.Fatal(err)
	}
	if value, _ := worksheet.GetValue("A2"); value != "2" {
		t.Fatalf("after delete row 2 should hold original 2, got %q", value)
	}
}

func TestInsertAndDeleteColumnsShiftData(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Sheet1", "A1", "a"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Sheet1", "B1", "b"); err != nil {
		t.Fatal(err)
	}
	if err := worksheet.InsertColumns(2, 1); err != nil {
		t.Fatal(err)
	}
	if value, _ := worksheet.GetValue("C1"); value != "b" {
		t.Fatalf("column B should have shifted to C, got %q", value)
	}
	if err := worksheet.DeleteColumns(2, 1); err != nil {
		t.Fatal(err)
	}
	if value, _ := worksheet.GetValue("B1"); value != "b" {
		t.Fatalf("after delete column B should hold b, got %q", value)
	}
}

func TestMergeAndUnmergeCells(t *testing.T) {
	_, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := worksheet.MergeCells("A1:C1"); err != nil {
		t.Fatal(err)
	}
	merged, err := worksheet.GetMergedCells()
	if err != nil {
		t.Fatal(err)
	}
	if len(merged) != 1 || merged[0] != "A1:C1" {
		t.Fatalf("got merged %v, want [A1:C1]", merged)
	}
	if err := worksheet.UnmergeCells("A1:C1"); err != nil {
		t.Fatal(err)
	}
	merged, err = worksheet.GetMergedCells()
	if err != nil {
		t.Fatal(err)
	}
	if len(merged) != 0 {
		t.Fatalf("got merged %v, want none", merged)
	}
}

func TestRenameSheetRewritesFormulas(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	if _, err := file.NewSheet("Data"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Data", "A1", 10); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellFormula("Sheet1", "B1", "SUM(Data!A1:A10)"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellFormula("Data", "B1", "Sheet1!A1*2"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetDefinedName(&excelize.DefinedName{Name: "Total", RefersTo: "Data!$A$1"}); err != nil {
		t.Fatal(err)
	}

	rewritten, warnings, err := workbook.RenameSheet("Data", "Info")
	if err != nil {
		t.Fatal(err)
	}
	if rewritten == 0 {
		t.Fatalf("expected at least one rewritten formula, warnings: %v", warnings)
	}
	if _, err := workbook.FindSheet("Info"); err != nil {
		t.Fatalf("renamed sheet not found: %v", err)
	}
	formula, err := file.GetCellFormula("Sheet1", "B1")
	if err != nil {
		t.Fatal(err)
	}
	if formula != "SUM('Info'!A1:A10)" {
		t.Fatalf("got formula %q, want SUM('Info'!A1:A10)", formula)
	}
	for _, name := range file.GetDefinedName() {
		if name.Name == "Total" && !strings.Contains(name.RefersTo, "Info") {
			t.Fatalf("defined name still references old sheet: %s", name.RefersTo)
		}
	}
}

func TestDeleteSheetModes(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	if _, err := file.NewSheet("Data"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Data", "A1", 10); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellFormula("Sheet1", "B1", "SUM(Data!A1:A10)"); err != nil {
		t.Fatal(err)
	}

	if _, err := workbook.DeleteSheet("Data", DeleteSheetModeError); err == nil {
		t.Fatal("expected error mode to refuse deleting a referenced sheet")
	}

	refs, err := workbook.DeleteSheet("Data", DeleteSheetModeRef)
	if err != nil {
		t.Fatal(err)
	}
	if len(refs) == 0 {
		t.Fatal("expected references to be reported")
	}
	formula, err := file.GetCellFormula("Sheet1", "B1")
	if err != nil {
		t.Fatal(err)
	}
	if formula != "SUM(#REF!A1:A10)" {
		t.Fatalf("got formula %q, want SUM(#REF!A1:A10)", formula)
	}
	if _, err := workbook.FindSheet("Data"); err == nil {
		t.Fatal("sheet should have been deleted")
	}
}

func TestFindSheetReferences(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	if _, err := file.NewSheet("Data"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellFormula("Sheet1", "B1", "SUM(Data!A1:A10)"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellFormula("Sheet1", "B2", "SUM(Other!A1:A10)"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetDefinedName(&excelize.DefinedName{Name: "DataTotal", RefersTo: "Data!$A$1:$A$10"}); err != nil {
		t.Fatal(err)
	}

	refs, truncated, err := workbook.FindSheetReferences("Data")
	if err != nil {
		t.Fatal(err)
	}
	if truncated {
		t.Fatal("unexpected truncated scan")
	}
	kinds := make(map[string]int)
	for _, ref := range refs {
		kinds[ref.Kind]++
	}
	if kinds["formula"] != 1 {
		t.Fatalf("got formula refs %d, want 1: %v", kinds["formula"], refs)
	}
	if kinds["definedName"] != 1 {
		t.Fatalf("got defined name refs %d, want 1: %v", kinds["definedName"], refs)
	}
}

func TestRenameAndDeleteRewriteHyperlinks(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	if _, err := file.NewSheet("Data"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Sheet1", "C1", "link"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellHyperLink("Sheet1", "C1", "Data!A1", "Location"); err != nil {
		t.Fatal(err)
	}
	refs, _, err := workbook.FindSheetReferences("Data")
	if err != nil {
		t.Fatal(err)
	}
	foundHyperlink := false
	for _, ref := range refs {
		if ref.Kind == "hyperlink" {
			foundHyperlink = true
		}
	}
	if !foundHyperlink {
		t.Fatalf("hyperlink reference not found: %v", refs)
	}
	if _, _, err := workbook.RenameSheet("Data", "Info"); err != nil {
		t.Fatal(err)
	}
	ok, target, err := file.GetCellHyperLink("Sheet1", "C1")
	if err != nil {
		t.Fatal(err)
	}
	if !ok || !strings.Contains(target, "Info") {
		t.Fatalf("hyperlink was not rewritten: ok=%v target=%q", ok, target)
	}

	if _, err := file.NewSheet("Temp"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Sheet1", "D1", "temp link"); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellHyperLink("Sheet1", "D1", "Temp!A1", "Location"); err != nil {
		t.Fatal(err)
	}
	if _, err := workbook.DeleteSheet("Temp", DeleteSheetModeRef); err != nil {
		t.Fatal(err)
	}
	ok, target, err = file.GetCellHyperLink("Sheet1", "D1")
	if err != nil {
		t.Fatal(err)
	}
	if !ok || !strings.Contains(target, "#REF!") {
		t.Fatalf("deleted hyperlink was not rewritten: ok=%v target=%q", ok, target)
	}
}

func TestDeleteLastSheetRefused(t *testing.T) {
	_, workbook := newExcelizeTestFile(t)
	if _, err := workbook.DeleteSheet("Sheet1", DeleteSheetModeForce); err == nil {
		t.Fatal("expected deleting the only worksheet to fail")
	}
}

func TestRenameToExistingSheetRefused(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	if _, err := file.NewSheet("Other"); err != nil {
		t.Fatal(err)
	}
	if _, _, err := workbook.RenameSheet("Sheet1", "Other"); err == nil {
		t.Fatal("expected rename to an existing sheet name to fail")
	}
}

func TestOverlappingMergeRefused(t *testing.T) {
	_, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := worksheet.MergeCells("A1:C1"); err != nil {
		t.Fatal(err)
	}
	if err := worksheet.MergeCells("B1:D1"); err == nil {
		t.Fatal("expected overlapping merge to fail")
	}
	// Merging the exact same range twice is a harmless no-op.
	if err := worksheet.MergeCells("A1:C1"); err != nil {
		t.Fatalf("re-merging the same range should succeed: %v", err)
	}
}

func TestSortRangeValues(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	rows := [][]any{
		{"name", "score"},
		{"b", 20},
		{"a", 10},
		{"c", 30},
	}
	for r, row := range rows {
		for c, value := range row {
			cell, _ := excelize.CoordinatesToCellName(c+1, r+1)
			if err := file.SetCellValue("Sheet1", cell, value); err != nil {
				t.Fatal(err)
			}
		}
	}
	valuesOnly, err := worksheet.SortRange(SortOptions{
		Range:     "A1:B4",
		KeyColumn: "B",
		Ascending: true,
		HasHeader: true,
	})
	if err != nil {
		t.Fatal(err)
	}
	if valuesOnly {
		t.Fatal("plain value sort should not report valuesOnly")
	}
	first, _ := worksheet.GetValue("A2")
	if first != "a" {
		t.Fatalf("got first row %q, want a", first)
	}
	last, _ := worksheet.GetValue("A4")
	if last != "c" {
		t.Fatalf("got last row %q, want c", last)
	}
}

func TestConditionalFormats(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Sheet1", "A1", 50); err != nil {
		t.Fatal(err)
	}
	rules := []ConditionalFormatRule{
		{Type: "cell", Criteria: ">", Value: "100", FillColor: "FFC7CE"},
	}
	if err := worksheet.SetConditionalFormats("A1:A10", rules); err != nil {
		t.Fatal(err)
	}
	formats, err := worksheet.GetConditionalFormats()
	if err != nil {
		t.Fatal(err)
	}
	if len(formats) == 0 {
		t.Fatal("expected conditional formats")
	}
	if err := worksheet.ClearConditionalFormats("A1:A10"); err != nil {
		t.Fatal(err)
	}
	formats, err = worksheet.GetConditionalFormats()
	if err != nil {
		t.Fatal(err)
	}
	if len(formats) != 0 {
		t.Fatalf("expected formats to be cleared, got %v", formats)
	}
}

func TestGetCellTypeAndCalculate(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellValue("Sheet1", "A1", 2); err != nil {
		t.Fatal(err)
	}
	if err := file.SetCellFormula("Sheet1", "B1", "A1*3"); err != nil {
		t.Fatal(err)
	}
	cellType, err := worksheet.GetCellType("B1")
	if err != nil {
		t.Fatal(err)
	}
	if cellType != "formula" {
		t.Fatalf("got type %q, want formula", cellType)
	}
	value, err := worksheet.Calculate("B1")
	if err != nil {
		t.Fatal(err)
	}
	if value != "6" {
		t.Fatalf("got calculation %q, want 6", value)
	}

	// Formulas written through the tool layer keep their leading '='; make
	// sure both reading and evaluating them works.
	if err := worksheet.SetFormula("C1", "=A1*4"); err != nil {
		t.Fatal(err)
	}
	formula, err := worksheet.GetFormula("C1")
	if err != nil {
		t.Fatal(err)
	}
	if formula != "=A1*4" {
		t.Fatalf("got formula %q, want =A1*4", formula)
	}
	value, err = worksheet.Calculate("C1")
	if err != nil {
		t.Fatalf("failed to calculate formula with leading equals sign: %v", err)
	}
	if value != "8" {
		t.Fatalf("got calculation %q, want 8", value)
	}
}
