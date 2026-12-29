package excel

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestConditionalFormatColorsRoundTrip(t *testing.T) {
	_, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	bold := true
	if err := worksheet.SetConditionalFormats("A1:A10", []ConditionalFormatRule{
		{
			Type:      "cell",
			Criteria:  "greater than",
			Value:     "100",
			FillColor: "#FFC7CE",
			FontColor: "#9C0006",
			Bold:      &bold,
		},
	}); err != nil {
		t.Fatal(err)
	}
	formats, err := worksheet.GetConditionalFormats()
	if err != nil {
		t.Fatal(err)
	}
	rules, ok := formats["A1:A10"]
	if !ok || len(rules) != 1 {
		t.Fatalf("expected one rule for A1:A10, got %v", formats)
	}
	rule := rules[0]
	if rule.FillColor != "#FFC7CE" {
		t.Fatalf("fill color not round-tripped: %q", rule.FillColor)
	}
	if rule.FontColor != "#9C0006" {
		t.Fatalf("font color not round-tripped: %q", rule.FontColor)
	}
	if rule.Bold == nil || !*rule.Bold {
		t.Fatalf("bold not round-tripped: %v", rule.Bold)
	}
}

// TestConditionalFormatReadsExcelizeDxfStyle writes a conditional format with
// excelize's own dxf API (as Excel would) and checks the reader resolves it.
// Reading dxf ids through the cell style API would return the default style.
func TestConditionalFormatReadsExcelizeDxfStyle(t *testing.T) {
	file, workbook := newExcelizeTestFile(t)
	dxfID, err := file.NewConditionalStyle(&excelize.Style{
		Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"00B050"}},
		Font: &excelize.Font{Color: "FFFFFF", Bold: true},
	})
	if err != nil {
		t.Fatal(err)
	}
	format := dxfID
	if err := file.SetConditionalFormat("Sheet1", "B1:B5", []excelize.ConditionalFormatOptions{
		{
			Type:     "cell",
			Criteria: "greater than",
			Value:    "5",
			Format:   &format,
		},
	}); err != nil {
		t.Fatal(err)
	}
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	formats, err := worksheet.GetConditionalFormats()
	if err != nil {
		t.Fatal(err)
	}
	rules, ok := formats["B1:B5"]
	if !ok || len(rules) != 1 {
		t.Fatalf("expected one rule for B1:B5, got %v", formats)
	}
	rule := rules[0]
	if rule.FillColor != "#00B050" {
		t.Fatalf("dxf fill color not resolved: %q", rule.FillColor)
	}
	if rule.FontColor != "#FFFFFF" {
		t.Fatalf("dxf font color not resolved: %q", rule.FontColor)
	}
	if rule.Bold == nil || !*rule.Bold {
		t.Fatalf("dxf bold not resolved: %v", rule.Bold)
	}
}

func TestClearAutoFilterRemovesFilter(t *testing.T) {
	path := filepath.Join(t.TempDir(), "filter.xlsx")
	file := excelize.NewFile()
	workbook := NewExcelizeExcel(file)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := worksheet.SetValue("A1", "name"); err != nil {
		t.Fatal(err)
	}
	if err := worksheet.SetValue("A2", "x"); err != nil {
		t.Fatal(err)
	}
	if err := worksheet.SetAutoFilter("A1:A2", nil); err != nil {
		t.Fatal(err)
	}
	if err := worksheet.ClearAutoFilter(); err != nil {
		t.Fatal(err)
	}
	if err := file.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	file.Close()

	excelizeFile, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	excelizeWorkbook := NewExcelizeExcel(excelizeFile).(*ExcelizeExcel)
	file, workbook = excelizeFile, excelizeWorkbook
	worksheet, err = workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	// Clearing again is a no-op but marks the sheet for stripping.
	if err := worksheet.ClearAutoFilter(); err != nil {
		t.Fatal(err)
	}
	// Re-apply the filter in memory, then clear it and save for real.
	if err := worksheet.SetAutoFilter("A1:A2", nil); err != nil {
		t.Fatal(err)
	}
	if err := worksheet.ClearAutoFilter(); err != nil {
		t.Fatal(err)
	}
	if err := workbook.Save(); err != nil {
		t.Fatal(err)
	}
	defer file.Close()

	packageBytes, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if savedPackageContains(path, "autoFilter") {
		t.Fatal("saved package still contains an autoFilter element")
	}
	if savedPackageContains(path, "FilterDatabase") {
		t.Fatal("saved package still contains the _FilterDatabase defined name")
	}
	if !savedPackageContains(path, "A1") {
		t.Fatalf("saved package looks empty/unreadable (%d bytes)", len(packageBytes))
	}
}

// TestClearAutoFilterTargetsSheetPartAfterReorder covers the case where the
// sheet's tab position no longer matches its worksheet part number: clearing a
// filter must strip the right part and leave other sheets' filters alone.
func TestClearAutoFilterTargetsSheetPartAfterReorder(t *testing.T) {
	path := filepath.Join(t.TempDir(), "filter-reorder.xlsx")
	file := excelize.NewFile()
	if _, err := file.NewSheet("Data"); err != nil {
		t.Fatal(err)
	}
	keep := "Sheet1"
	for _, sheet := range []string{"Data", keep} {
		for _, cell := range []string{"A1", "A2"} {
			if err := file.SetCellValue(sheet, cell, "x"); err != nil {
				t.Fatal(err)
			}
		}
		if err := file.AutoFilter(sheet, "A1:A2", nil); err != nil {
			t.Fatal(err)
		}
	}
	// Data has SheetID 2 but tab position 1 after the move, while Sheet1 has
	// SheetID 1 and tab position 2.
	if err := file.MoveSheet("Data", keep); err != nil {
		t.Fatal(err)
	}
	if err := file.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	file.Close()

	excelizeFile, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer excelizeFile.Close()
	workbook := NewExcelizeExcel(excelizeFile)
	worksheet, err := workbook.FindSheet("Data")
	if err != nil {
		t.Fatal(err)
	}
	if err := worksheet.ClearAutoFilter(); err != nil {
		t.Fatal(err)
	}
	if err := workbook.Save(); err != nil {
		t.Fatal(err)
	}

	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	parts, err := worksheetPartNames(data)
	if err != nil {
		t.Fatal(err)
	}
	dataContent, err := zipEntryContent(data, parts["Data"])
	if err != nil {
		t.Fatal(err)
	}
	if bytes.Contains(dataContent, []byte("autoFilter")) {
		t.Fatalf("Data filter was not removed from %s: %s", parts["Data"], dataContent)
	}
	keepContent, err := zipEntryContent(data, parts[keep])
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(keepContent, []byte("autoFilter")) {
		t.Fatalf("Sheet1 filter was stripped even though only Data was cleared: %s", keepContent)
	}
}

func TestChartReferencesAreFoundAndRewritten(t *testing.T) {
	path := filepath.Join(t.TempDir(), "chart.xlsx")
	if err := createChartWorkbook(path); err != nil {
		t.Fatal(err)
	}

	workbook, release, err := openExcelizeFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer release()
	excelizeWorkbook := workbook.(*ExcelizeExcel)

	refs, _, err := workbook.FindSheetReferences("Data")
	if err != nil {
		t.Fatal(err)
	}
	foundChart := false
	for _, ref := range refs {
		if ref.Kind == "chart" {
			foundChart = true
		}
	}
	if !foundChart {
		t.Fatalf("chart reference to Data was not found: %v", refs)
	}

	if _, _, err := workbook.RenameSheet("Data", "Info"); err != nil {
		t.Fatal(err)
	}
	if err := saveWithPendingRewrites(excelizeWorkbook); err != nil {
		t.Fatal(err)
	}
	packageBytes, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	chartXML, err := zipEntryContent(packageBytes, "xl/charts/chart1.xml")
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(chartXML, []byte("'Info'!")) && !bytes.Contains(chartXML, []byte("Info!")) {
		t.Fatalf("chart reference was not rewritten to Info: %s", chartXML)
	}
	if bytes.Contains(chartXML, []byte("Data!")) || bytes.Contains(chartXML, []byte("'Data'!")) {
		t.Fatalf("chart still references the old sheet name Data: %s", chartXML)
	}
}

// TestChartCachedValuesSurviveRename checks that renaming a sheet only rewrites
// reference elements (<f>), not cached values (<v>), even when a cached value
// contains the old sheet name as text.
func TestChartCachedValuesSurviveRename(t *testing.T) {
	path := filepath.Join(t.TempDir(), "chart-cached.xlsx")
	if err := createChartWorkbook(path); err != nil {
		t.Fatal(err)
	}
	// Inject a cached value that contains the sheet name as literal text.
	packageBytes, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	chartXML, err := zipEntryContent(packageBytes, "xl/charts/chart1.xml")
	if err != nil {
		t.Fatal(err)
	}
	patchedChart := bytes.Replace(chartXML, []byte("<numCache><formatCode></formatCode></numCache>"), []byte("<numCache><formatCode></formatCode><ptCount val=\"1\"></ptCount><pt idx=\"0\"><v>Data!</v></pt></numCache>"), 1)
	if bytes.Equal(patchedChart, chartXML) {
		t.Fatalf("could not inject cached value into chart XML: %s", chartXML)
	}
	replaced, err := replaceZipEntry(packageBytes, "xl/charts/chart1.xml", patchedChart)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, replaced, 0o644); err != nil {
		t.Fatal(err)
	}

	workbook, release, err := openExcelizeFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer release()
	excelizeWorkbook := workbook.(*ExcelizeExcel)
	if _, _, err := workbook.RenameSheet("Data", "Info"); err != nil {
		t.Fatal(err)
	}
	if err := saveWithPendingRewrites(excelizeWorkbook); err != nil {
		t.Fatal(err)
	}
	saved, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	savedChart, err := zipEntryContent(saved, "xl/charts/chart1.xml")
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(savedChart, []byte("<v>Data!</v>")) {
		t.Fatalf("cached value was corrupted by the rename: %s", savedChart)
	}
	if !bytes.Contains(savedChart, []byte("'Info'!")) && !bytes.Contains(savedChart, []byte("Info!")) {
		t.Fatalf("chart reference was not rewritten: %s", savedChart)
	}
}

func TestChartReferencesRewrittenToRefOnDelete(t *testing.T) {
	path := filepath.Join(t.TempDir(), "chart-delete.xlsx")
	if err := createChartWorkbook(path); err != nil {
		t.Fatal(err)
	}
	workbook, release, err := openExcelizeFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer release()
	excelizeWorkbook := workbook.(*ExcelizeExcel)
	if _, err := workbook.DeleteSheet("Data", DeleteSheetModeRef); err != nil {
		t.Fatal(err)
	}
	if err := saveWithPendingRewrites(excelizeWorkbook); err != nil {
		t.Fatal(err)
	}
	packageBytes, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	chartXML, err := zipEntryContent(packageBytes, "xl/charts/chart1.xml")
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(chartXML, []byte("#REF!")) {
		t.Fatalf("chart reference was not rewritten to #REF!: %s", chartXML)
	}
}

// saveWithPendingRewrites writes the package with chart/pivot rewrites applied
// without going through Save's file locking.
func saveWithPendingRewrites(workbook *ExcelizeExcel) error {
	buffer, err := workbook.file.WriteToBuffer()
	if err != nil {
		return err
	}
	data := buffer.Bytes()
	if len(workbook.pendingReferenceRewrites) > 0 {
		data, err = applyPackageReferenceRewrites(data, workbook.pendingReferenceRewrites)
		if err != nil {
			return err
		}
		workbook.pendingReferenceRewrites = nil
	}
	return os.WriteFile(workbook.file.Path, data, 0o644)
}

func TestPivotCacheSheetAttributeEscaping(t *testing.T) {
	text := `<cacheField name="R&amp;D" sheet="R&amp;D">` + "\n" + `<cacheField name="other" sheet='Other'>`
	matches := findPivotCacheSheetAttributes(text, "R&D")
	if len(matches) != 1 || matches[0] != `sheet="R&amp;D"` {
		t.Fatalf("escaped attribute was not matched: %v", matches)
	}
	updated, changed := rewritePivotCacheSheetAttributes(text, "R&D", `Sales<2025> & "more"`)
	if !changed {
		t.Fatal("attribute was not rewritten")
	}
	if strings.Contains(updated, `sheet="R&amp;D"`) {
		t.Fatalf("old attribute is still present: %s", updated)
	}
	if !strings.Contains(updated, `sheet="Sales&lt;2025&gt; &amp; &quot;more&quot;"`) {
		t.Fatalf("new attribute is not XML-escaped: %s", updated)
	}
	if !strings.Contains(updated, `sheet='Other'`) {
		t.Fatalf("unrelated attribute was modified: %s", updated)
	}
}

func TestReadMergedCellsAndCoordinates(t *testing.T) {
	_, workbook := newExcelizeTestFile(t)
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := worksheet.MergeCells("B2:D4"); err != nil {
		t.Fatal(err)
	}
	merged, err := worksheet.GetMergedCells()
	if err != nil {
		t.Fatal(err)
	}
	if len(merged) != 1 || merged[0] != "B2:D4" {
		t.Fatalf("unexpected merged cells: %v", merged)
	}

	refs, err := ParseCellList("B2,C3")
	if err != nil {
		t.Fatal(err)
	}
	if refs[0].Row != 2 || refs[0].Col != 2 {
		t.Fatalf("B2 parsed as row %d col %d", refs[0].Row, refs[0].Col)
	}
	if refs[1].Row != 3 || refs[1].Col != 3 {
		t.Fatalf("C3 parsed as row %d col %d", refs[1].Row, refs[1].Col)
	}
}

// createChartWorkbook builds a workbook whose chart series reference the Data
// sheet. The chart XML is injected directly because excelize's chart API does
// not expose the formula attribute.
func createChartWorkbook(path string) error {
	file := excelize.NewFile()
	defer file.Close()
	if _, err := file.NewSheet("Data"); err != nil {
		return err
	}
	if err := file.SetCellValue("Data", "A1", 1); err != nil {
		return err
	}
	if err := file.SetCellValue("Data", "A2", 2); err != nil {
		return err
	}
	if err := file.AddChart("Sheet1", "E1", &excelize.Chart{
		Type: excelize.Bar,
		Series: []excelize.ChartSeries{
			{Name: "Data!$A$1", Values: "Data!$A$1:$A$2"},
		},
	}); err != nil {
		return err
	}
	if err := file.SaveAs(path); err != nil {
		return err
	}
	return nil
}

// replaceZipEntry returns the package with one entry replaced by content.
func replaceZipEntry(packageBytes []byte, name string, content []byte) ([]byte, error) {
	return rewritePackage(packageBytes, func(entryName string, current []byte) []byte {
		if entryName != name {
			return nil
		}
		return content
	})
}

// savedPackageContains reports whether any decompressed part of the saved
// workbook contains the text.
func savedPackageContains(path, text string) bool {
	packageBytes, err := os.ReadFile(path)
	if err != nil {
		return false
	}
	reader, err := zip.NewReader(bytes.NewReader(packageBytes), int64(len(packageBytes)))
	if err != nil {
		return false
	}
	for _, entry := range reader.File {
		source, err := entry.Open()
		if err != nil {
			continue
		}
		content, err := io.ReadAll(source)
		source.Close()
		if err != nil {
			continue
		}
		if bytes.Contains(content, []byte(text)) {
			return true
		}
	}
	return false
}

// zipEntryContent returns one entry of a package.
func zipEntryContent(packageBytes []byte, name string) ([]byte, error) {
	reader, err := zip.NewReader(bytes.NewReader(packageBytes), int64(len(packageBytes)))
	if err != nil {
		return nil, err
	}
	for _, entry := range reader.File {
		if entry.Name != name {
			continue
		}
		source, err := entry.Open()
		if err != nil {
			return nil, err
		}
		defer source.Close()
		return io.ReadAll(source)
	}
	return nil, nil
}
