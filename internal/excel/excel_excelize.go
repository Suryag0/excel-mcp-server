package excel

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"strings"

	"github.com/xuri/excelize/v2"
)

type ExcelizeExcel struct {
	file *excelize.File
	// pendingAutoFilterClears holds sheets whose AutoFilter must be stripped
	// from the saved package (excelize has no public clear API).
	pendingAutoFilterClears map[string]bool
	// pendingReferenceRewrites holds sheet renames/deletes that must also be
	// applied to chart and pivot cache parts at save time.
	pendingReferenceRewrites []pendingReferenceRewrite
}

// pendingReferenceRewrite renames oldName to newName inside package parts that
// excelize does not expose (charts, pivot caches). newName "#REF!" marks a
// deleted sheet.
type pendingReferenceRewrite struct {
	oldName string
	newName string
}

// queueReferenceRewrite records a rewrite for chart/pivot-cache parts.
func (e *ExcelizeExcel) queueReferenceRewrite(oldName, newName string) {
	e.pendingReferenceRewrites = append(e.pendingReferenceRewrites, pendingReferenceRewrite{oldName: oldName, newName: newName})
}

// findPackageReferences scans the chart and pivot cache parts of the workbook
// for references to sheetName. It returns a display string per match.
func (e *ExcelizeExcel) findPackageReferences(sheetName string) []SheetReference {
	packageBytes, err := e.readPackage()
	if err != nil {
		return nil
	}
	reader, err := zip.NewReader(bytes.NewReader(packageBytes), int64(len(packageBytes)))
	if err != nil {
		return nil
	}
	var refs []SheetReference
	for _, entry := range reader.File {
		if !isChartOrPivotCachePart(entry.Name) {
			continue
		}
		source, err := entry.Open()
		if err != nil {
			continue
		}
		content, err := io.ReadAll(source)
		source.Close()
		if err != nil {
			continue
		}
		text := string(content)
		kind := "chart"
		if strings.Contains(entry.Name, "pivotCache") {
			kind = "pivotCache"
		}
		if FormulaReferencesSheet(text, sheetName) {
			for _, match := range findSheetReferenceSnippets(text, sheetName) {
				refs = append(refs, SheetReference{
					Kind:    kind,
					Name:    entry.Name,
					Formula: match,
				})
			}
		}
		if kind == "pivotCache" {
			for _, match := range findPivotCacheSheetAttributes(text, sheetName) {
				refs = append(refs, SheetReference{
					Kind:    kind,
					Name:    entry.Name,
					Formula: match,
				})
			}
		}
	}
	return refs
}

// findPivotCacheSheetAttributes returns sheet="Name" attribute snippets of a
// pivot cache part that point at sheetName.
func findPivotCacheSheetAttributes(text, sheetName string) []string {
	var matches []string
	for _, attribute := range []string{`sheet="`, `sheet='`} {
		quote := attribute[len(attribute)-1:]
		for offset := 0; ; {
			index := strings.Index(text[offset:], attribute)
			if index < 0 {
				break
			}
			index += offset
			valueStart := index + len(attribute)
			valueEnd := strings.Index(text[valueStart:], string(quote))
			if valueEnd < 0 {
				break
			}
			valueEnd += valueStart
			value := decodeXMLAttribute(text[valueStart:valueEnd])
			if strings.EqualFold(strings.TrimSpace(value), sheetName) {
				matches = append(matches, strings.TrimSpace(text[index:valueEnd+1]))
			}
			offset = valueEnd + 1
		}
	}
	return matches
}

// findSheetReferenceSnippets returns short readable snippets around each
// reference to sheetName inside an XML part.
func findSheetReferenceSnippets(text, sheetName string) []string {
	var snippets []string
	lowerText := strings.ToLower(text)
	lowerName := strings.ToLower(sheetName)
	for offset := 0; ; {
		index := strings.Index(lowerText[offset:], lowerName+"!")
		if index < 0 {
			break
		}
		index += offset
		start := index - 40
		if start < 0 {
			start = 0
		}
		end := index + len(sheetName) + 40
		if end > len(text) {
			end = len(text)
		}
		snippets = append(snippets, strings.TrimSpace(text[start:end]))
		offset = index + len(sheetName)
	}
	return snippets
}

func isChartOrPivotCachePart(name string) bool {
	lower := strings.ToLower(name)
	return (strings.HasPrefix(lower, "xl/charts/") || strings.HasPrefix(lower, "xl/pivotcache/")) && strings.HasSuffix(lower, ".xml")
}

// readPackage returns the current workbook serialized as an xlsx package.
func (e *ExcelizeExcel) readPackage() ([]byte, error) {
	buffer, err := e.file.WriteToBuffer()
	if err != nil {
		return nil, err
	}
	return buffer.Bytes(), nil
}

func NewExcelizeExcel(file *excelize.File) Excel {
	return &ExcelizeExcel{file: file, pendingAutoFilterClears: make(map[string]bool)}
}

func (e *ExcelizeExcel) GetBackendName() string {
	return "excelize"
}

func (e *ExcelizeExcel) FindSheet(sheetName string) (Worksheet, error) {
	index, err := e.file.GetSheetIndex(sheetName)
	if err != nil {
		return nil, fmt.Errorf("sheet not found: %s", sheetName)
	}
	if index < 0 {
		return nil, fmt.Errorf("sheet not found: %s", sheetName)
	}
	return &ExcelizeWorksheet{file: e.file, sheetName: sheetName, pending: e.pendingAutoFilterClears}, nil
}

func (e *ExcelizeExcel) CreateNewSheet(sheetName string) error {
	_, err := e.file.NewSheet(sheetName)
	if err != nil {
		return fmt.Errorf("failed to create new sheet: %w", err)
	}
	return nil
}

func (e *ExcelizeExcel) CopySheet(srcSheetName string, destSheetName string) error {
	srcIndex, err := e.file.GetSheetIndex(srcSheetName)
	if srcIndex < 0 {
		return fmt.Errorf("source sheet not found: %s", srcSheetName)
	}
	if err != nil {
		return err
	}
	destIndex, err := e.file.NewSheet(destSheetName)
	if err != nil {
		return fmt.Errorf("failed to create destination sheet: %w", err)
	}
	if err := e.file.CopySheet(srcIndex, destIndex); err != nil {
		return fmt.Errorf("failed to copy sheet: %w", err)
	}
	srcNext := e.file.GetSheetList()[srcIndex+1]
	if srcNext != srcSheetName {
		e.file.MoveSheet(destSheetName, srcNext)
	}
	return nil
}

func (e *ExcelizeExcel) GetSheets() ([]Worksheet, error) {
	sheetList := e.file.GetSheetList()
	worksheets := make([]Worksheet, len(sheetList))
	for i, sheetName := range sheetList {
		worksheets[i] = &ExcelizeWorksheet{file: e.file, sheetName: sheetName, pending: e.pendingAutoFilterClears}
	}
	return worksheets, nil
}

// SaveExcelize saves the Excel file to the specified path.
// Excelize's Save method restricts the file path length to 207 characters,
// but since this limitation has been relaxed in some environments,
// we ignore this restriction.
// https://github.com/qax-os/excelize/blob/v2.9.0/file.go#L71-L73
func (w *ExcelizeExcel) Save() error {
	var buffer bytes.Buffer
	// WriteTo (unlike WriteToBuffer) applies the content-type fix-up for the
	// workbook part based on the file extension, which macro-enabled formats
	// need.
	if _, err := w.file.WriteTo(&buffer); err != nil {
		return err
	}
	data := buffer.Bytes()
	if len(w.pendingAutoFilterClears) > 0 {
		data, err := stripAutoFilters(data, w.pendingAutoFilterClears)
		if err != nil {
			return err
		}
		buffer = *bytes.NewBuffer(data)
	}
	if len(w.pendingReferenceRewrites) > 0 {
		data, err := applyPackageReferenceRewrites(buffer.Bytes(), w.pendingReferenceRewrites)
		if err != nil {
			return err
		}
		buffer = *bytes.NewBuffer(data)
	}
	// Write to a temporary file first so a failed write cannot truncate the
	// original workbook.
	path := filepath.Clean(w.file.Path)
	temporary, err := os.CreateTemp(filepath.Dir(path), ".excel-mcp-*.tmp")
	if err != nil {
		return err
	}
	temporaryPath := temporary.Name()
	cleanup := true
	defer func() {
		temporary.Close()
		if cleanup {
			os.Remove(temporaryPath)
		}
	}()
	if _, err := temporary.Write(buffer.Bytes()); err != nil {
		return err
	}
	if err := temporary.Sync(); err != nil {
		return err
	}
	if err := temporary.Close(); err != nil {
		return err
	}
	if err := os.Rename(temporaryPath, path); err != nil {
		return err
	}
	cleanup = false
	for sheet := range w.pendingAutoFilterClears {
		delete(w.pendingAutoFilterClears, sheet)
	}
	w.pendingReferenceRewrites = nil
	return nil
}

// rewritePackage rewrites an xlsx package in memory. rewritePart receives the
// part name and its content and returns the new content (nil keeps it as is).
func rewritePackage(packageBytes []byte, rewritePart func(name string, content []byte) []byte) ([]byte, error) {
	reader, err := zip.NewReader(bytes.NewReader(packageBytes), int64(len(packageBytes)))
	if err != nil {
		return nil, err
	}
	var output bytes.Buffer
	writer := zip.NewWriter(&output)
	for _, entry := range reader.File {
		source, err := entry.Open()
		if err != nil {
			return nil, err
		}
		content, err := io.ReadAll(source)
		source.Close()
		if err != nil {
			return nil, err
		}
		if updated := rewritePart(entry.Name, content); updated != nil {
			content = updated
		}
		header := entry.FileHeader
		header.Method = zip.Deflate
		destination, err := writer.CreateHeader(&header)
		if err != nil {
			return nil, err
		}
		if _, err := destination.Write(content); err != nil {
			return nil, err
		}
	}
	if err := writer.Close(); err != nil {
		return nil, err
	}
	return output.Bytes(), nil
}

// applyPackageReferenceRewrites renames sheet references inside chart and pivot
// cache parts for every queued rewrite.
func applyPackageReferenceRewrites(packageBytes []byte, rewrites []pendingReferenceRewrite) ([]byte, error) {
	return rewritePackage(packageBytes, func(name string, content []byte) []byte {
		if !isChartOrPivotCachePart(name) {
			return nil
		}
		updated := string(content)
		changed := false
		for _, rewrite := range rewrites {
			var next string
			var rewriteChanged bool
			if strings.HasPrefix(strings.ToLower(name), "xl/charts/") {
				next, rewriteChanged = rewriteChartPartReferences(updated, rewrite.oldName, rewrite.newName)
			} else {
				next, rewriteChanged = RewriteSheetReferences(updated, rewrite.oldName, rewrite.newName)
			}
			if rewriteChanged {
				updated = next
				changed = true
			}
			if rewritten, rewriteChanged := rewritePivotCacheSheetAttributes(updated, rewrite.oldName, rewrite.newName); rewriteChanged {
				updated = rewritten
				changed = true
			}
		}
		if !changed {
			return nil
		}
		return []byte(updated)
	})
}

// rewriteChartPartReferences rewrites sheet references inside the <f>
// (formula/reference) elements of a chart part. Cached values (<v>) and titles
// may contain the sheet name as plain text and must not be touched.
func rewriteChartPartReferences(text, oldName, newName string) (string, bool) {
	changed := false
	for offset := 0; ; {
		start := strings.Index(text[offset:], "<f>")
		if start < 0 {
			break
		}
		start += offset
		valueStart := start + len("<f>")
		end := strings.Index(text[valueStart:], "</f>")
		if end < 0 {
			break
		}
		valueEnd := valueStart + end
		if updated, rewriteChanged := RewriteSheetReferences(text[valueStart:valueEnd], oldName, newName); rewriteChanged {
			text = text[:valueStart] + updated + text[valueEnd:]
			offset = valueStart + len(updated) + len("</f>")
			changed = true
			continue
		}
		offset = valueEnd + len("</f>")
	}
	return text, changed
}

// rewritePivotCacheSheetAttributes rewrites sheet="Old" attributes in pivot
// cache XML parts.
func rewritePivotCacheSheetAttributes(text, oldName, newName string) (string, bool) {
	changed := false
	for _, quote := range []string{`"`, `'`} {
		attribute := "sheet=" + quote
		offset := 0
		for {
			index := strings.Index(text[offset:], attribute)
			if index < 0 {
				break
			}
			index += offset
			valueStart := index + len(attribute)
			valueEnd := strings.Index(text[valueStart:], quote)
			if valueEnd < 0 {
				break
			}
			valueEnd += valueStart
			value := decodeXMLAttribute(text[valueStart:valueEnd])
			if strings.EqualFold(strings.TrimSpace(value), oldName) {
				replacement := escapeXMLAttribute(newName, quote[0])
				text = text[:valueStart] + replacement + text[valueEnd:]
				changed = true
				offset = valueStart + len(replacement)
				continue
			}
			offset = valueEnd + 1
		}
	}
	return text, changed
}

// decodeXMLAttribute expands the predefined XML entities of an attribute value.
func decodeXMLAttribute(value string) string {
	replacer := strings.NewReplacer(
		"&apos;", "'",
		"&quot;", `"`,
		"&lt;", "<",
		"&gt;", ">",
		"&amp;", "&",
	)
	return replacer.Replace(value)
}

// escapeXMLAttribute escapes a value for use inside an XML attribute delimited
// by quote.
func escapeXMLAttribute(value string, quote byte) string {
	var b strings.Builder
	for _, r := range value {
		switch r {
		case '&':
			b.WriteString("&amp;")
		case '<':
			b.WriteString("&lt;")
		case '>':
			b.WriteString("&gt;")
		case '"':
			if quote == '"' {
				b.WriteString("&quot;")
			} else {
				b.WriteRune(r)
			}
		case '\'':
			if quote == '\'' {
				b.WriteString("&apos;")
			} else {
				b.WriteRune(r)
			}
		default:
			b.WriteRune(r)
		}
	}
	return b.String()
}

// worksheetPartNames maps each sheet name to its worksheet part inside the
// package. Worksheet parts are named after the sheet ID (an append-only
// counter), not the tab position, so the mapping must go through the workbook
// and its relationships.
func worksheetPartNames(packageBytes []byte) (map[string]string, error) {
	reader, err := zip.NewReader(bytes.NewReader(packageBytes), int64(len(packageBytes)))
	if err != nil {
		return nil, err
	}
	parts := make(map[string][]byte, 2)
	for _, entry := range reader.File {
		if entry.Name != "xl/workbook.xml" && entry.Name != "xl/_rels/workbook.xml.rels" {
			continue
		}
		source, err := entry.Open()
		if err != nil {
			return nil, err
		}
		content, err := io.ReadAll(source)
		source.Close()
		if err != nil {
			return nil, err
		}
		parts[entry.Name] = content
	}
	var workbook struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			ID   string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	if err := xml.Unmarshal(parts["xl/workbook.xml"], &workbook); err != nil {
		return nil, err
	}
	var relationships struct {
		Relationships []struct {
			ID     string `xml:"Id,attr"`
			Target string `xml:"Target,attr"`
		} `xml:"Relationship"`
	}
	if err := xml.Unmarshal(parts["xl/_rels/workbook.xml.rels"], &relationships); err != nil {
		return nil, err
	}
	targets := make(map[string]string, len(relationships.Relationships))
	for _, relationship := range relationships.Relationships {
		target := strings.ReplaceAll(relationship.Target, "\\", "/")
		if strings.HasPrefix(target, "/") {
			target = strings.TrimPrefix(target, "/")
		} else {
			target = path.Join("xl", target)
		}
		targets[relationship.ID] = path.Clean(target)
	}
	names := make(map[string]string, len(workbook.Sheets))
	for _, sheet := range workbook.Sheets {
		if target, ok := targets[sheet.ID]; ok {
			names[sheet.Name] = target
		}
	}
	return names, nil
}

// stripAutoFilters removes the <autoFilter> element from the given sheets.
func stripAutoFilters(packageBytes []byte, sheets map[string]bool) ([]byte, error) {
	// Map sheet names to worksheet parts through the workbook relationships.
	// The part number is the sheet ID (an append-only counter), NOT the tab
	// position, so after MoveSheet/DeleteSheet/CopySheet the two differ.
	sheetParts, err := worksheetPartNames(packageBytes)
	if err != nil {
		return nil, err
	}
	targets := make(map[string]bool, len(sheets))
	for sheet := range sheets {
		if part, ok := sheetParts[sheet]; ok {
			targets[part] = true
		}
	}
	return rewritePackage(packageBytes, func(name string, content []byte) []byte {
		if !targets[name] {
			return nil
		}
		updated := removeAutoFilterXML(content)
		if string(updated) == string(content) {
			return nil
		}
		return updated
	})
}

type ExcelizeWorksheet struct {
	file      *excelize.File
	sheetName string
	pending   map[string]bool
}

func (w *ExcelizeWorksheet) Release() {
	// No resources to release in excelize
}

func (w *ExcelizeWorksheet) Name() (string, error) {
	return w.sheetName, nil
}

func (w *ExcelizeWorksheet) GetTables() ([]Table, error) {
	tables, err := w.file.GetTables(w.sheetName)
	if err != nil {
		return nil, fmt.Errorf("failed to get tables: %w", err)
	}
	tableList := make([]Table, len(tables))
	for i, table := range tables {
		tableList[i] = Table{
			Name:  table.Name,
			Range: NormalizeRange(table.Range),
		}
	}
	return tableList, nil
}

func (w *ExcelizeWorksheet) GetPivotTables() ([]PivotTable, error) {
	pivotTables, err := w.file.GetPivotTables(w.sheetName)
	if err != nil {
		return nil, fmt.Errorf("failed to get pivot tables: %w", err)
	}
	pivotTableList := make([]PivotTable, len(pivotTables))
	for i, pivotTable := range pivotTables {
		pivotTableList[i] = PivotTable{
			Name:  pivotTable.Name,
			Range: NormalizeRange(pivotTable.PivotTableRange),
		}
	}
	return pivotTableList, nil
}

func (w *ExcelizeWorksheet) SetValue(cell string, value any) error {
	if err := w.file.SetCellValue(w.sheetName, cell, value); err != nil {
		return err
	}
	if err := w.updateDimension(cell); err != nil {
		return fmt.Errorf("failed to update dimension: %w", err)
	}
	return nil
}

func (w *ExcelizeWorksheet) SetFormula(cell string, formula string) error {
	if err := w.file.SetCellFormula(w.sheetName, cell, formula); err != nil {
		return err
	}
	if err := w.updateDimension(cell); err != nil {
		return fmt.Errorf("failed to update dimension: %w", err)
	}
	return nil
}

func (w *ExcelizeWorksheet) GetValue(cell string) (string, error) {
	value, err := w.file.GetCellValue(w.sheetName, cell)
	if err != nil {
		return "", err
	}
	if value == "" {
		// try to get calculated value
		formula, err := w.file.GetCellFormula(w.sheetName, cell)
		if err != nil {
			return "", fmt.Errorf("failed to get formula: %w", err)
		}
		if formula != "" {
			return w.file.CalcCellValue(w.sheetName, cell)
		}
	}
	return value, nil
}

func (w *ExcelizeWorksheet) GetFormula(cell string) (string, error) {
	formula, err := w.file.GetCellFormula(w.sheetName, cell)
	if err != nil {
		return "", fmt.Errorf("failed to get formula: %w", err)
	}
	if formula == "" {
		// fallback
		return w.GetValue(cell)
	}
	if !strings.HasPrefix(formula, "=") {
		formula = "=" + formula
	}
	return formula, nil
}

// GetDimention returns the used range of the worksheet.
//
// Some tools create a worksheet without writing <dimension>, in which case
// excelize reports "A1" (or an empty string) even though the sheet contains
// much more data. When the stored dimension is a single cell we recompute the
// used range from the actual rows so callers never silently read one cell.
func (w *ExcelizeWorksheet) GetDimention() (string, error) {
	dimension, err := w.file.GetSheetDimension(w.sheetName)
	if err != nil {
		return "", err
	}
	if !isSingleCellDimension(dimension) {
		return dimension, nil
	}
	if actual, ok := w.scanUsedRange(); ok {
		return actual, nil
	}
	return dimension, nil
}

// scanUsedRange computes the used range from the concrete rows of a sheet.
func (w *ExcelizeWorksheet) scanUsedRange() (string, bool) {
	rows, err := w.file.GetRows(w.sheetName)
	if err != nil || len(rows) == 0 {
		return "", false
	}
	maxCols := 0
	lastRow := 0
	for i, row := range rows {
		// GetRows includes formula cells as empty values, so a row that only
		// contains formulas still has a non-zero length. Use the length, not
		// the joined text, to detect used cells.
		if len(row) == 0 {
			continue
		}
		lastRow = i + 1
		if len(row) > maxCols {
			maxCols = len(row)
		}
	}
	if lastRow == 0 || maxCols == 0 {
		return "", false
	}
	endCell, err := excelize.CoordinatesToCellName(maxCols, lastRow)
	if err != nil {
		return "", false
	}
	return "A1:" + endCell, true
}

func isSingleCellDimension(dimension string) bool {
	if dimension == "" {
		return true
	}
	start, end, err := ParseA1Range(dimension)
	if err != nil {
		return true
	}
	return start.Col == end.Col && start.Row == end.Row
}

func (w *ExcelizeWorksheet) GetPagingStrategy(pageSize int) (PagingStrategy, error) {
	return NewExcelizeFixedSizePagingStrategy(pageSize, w)
}

func (w *ExcelizeWorksheet) CapturePicture(captureRange string) (string, error) {
	return "", fmt.Errorf("CapturePicture is not supported in Excelize")
}

func (w *ExcelizeWorksheet) AddTable(tableRange, tableName string) error {
	enable := true
	if err := w.file.AddTable(w.sheetName, &excelize.Table{
		Range:             tableRange,
		Name:              tableName,
		StyleName:         "TableStyleMedium2",
		ShowColumnStripes: true,
		ShowFirstColumn:   false,
		ShowHeaderRow:     &enable,
		ShowLastColumn:    false,
		ShowRowStripes:    &enable,
	}); err != nil {
		return err
	}
	return nil
}

func (w *ExcelizeWorksheet) GetCellStyle(cell string) (*CellStyle, error) {
	styleID, err := w.file.GetCellStyle(w.sheetName, cell)
	if err != nil {
		return nil, fmt.Errorf("failed to get cell style: %w", err)
	}

	style, err := w.file.GetStyle(styleID)
	if err != nil {
		return nil, fmt.Errorf("failed to get style details: %w", err)
	}

	return convertExcelizeStyleToCellStyle(style), nil
}

func (w *ExcelizeWorksheet) SetCellStyle(cell string, style *CellStyle) error {
	excelizeStyle := convertCellStyleToExcelizeStyle(style)

	styleID, err := w.file.NewStyle(excelizeStyle)
	if err != nil {
		return fmt.Errorf("failed to create style: %w", err)
	}

	if err := w.file.SetCellStyle(w.sheetName, cell, cell, styleID); err != nil {
		return fmt.Errorf("failed to set cell style: %w", err)
	}

	return nil
}

func convertCellStyleToExcelizeStyle(style *CellStyle) *excelize.Style {
	result := &excelize.Style{}

	// Border
	if len(style.Border) > 0 {
		borders := make([]excelize.Border, len(style.Border))
		for i, border := range style.Border {
			excelizeBorder := excelize.Border{
				Type: border.Type.String(),
			}
			if border.Color != "" {
				excelizeBorder.Color = strings.TrimPrefix(border.Color, "#")
			}
			excelizeBorder.Style = borderStyleNameToInt(border.Style)
			borders[i] = excelizeBorder
		}
		result.Border = borders
	}

	// Font
	if style.Font != nil {
		font := &excelize.Font{}
		if style.Font.Bold != nil {
			font.Bold = *style.Font.Bold
		}
		if style.Font.Italic != nil {
			font.Italic = *style.Font.Italic
		}
		if style.Font.Underline != nil {
			font.Underline = style.Font.Underline.String()
		}
		if style.Font.Size != nil && *style.Font.Size > 0 {
			font.Size = float64(*style.Font.Size)
		}
		if style.Font.Strike != nil {
			font.Strike = *style.Font.Strike
		}
		if style.Font.Color != nil && *style.Font.Color != "" {
			font.Color = strings.TrimPrefix(*style.Font.Color, "#")
		}
		if style.Font.VertAlign != nil {
			font.VertAlign = style.Font.VertAlign.String()
		}
		result.Font = font
	}

	// Fill
	if style.Fill != nil {
		fill := excelize.Fill{}
		if style.Fill.Type != "" {
			fill.Type = style.Fill.Type.String()
		}
		fill.Pattern = fillPatternNameToInt(style.Fill.Pattern)
		if len(style.Fill.Color) > 0 {
			colors := make([]string, len(style.Fill.Color))
			for i, color := range style.Fill.Color {
				colors[i] = strings.TrimPrefix(color, "#")
			}
			fill.Color = colors
		}
		if style.Fill.Shading != nil {
			fill.Shading = fillShadingNameToInt(*style.Fill.Shading)
		}
		result.Fill = fill
	}

	// NumFmt
	if style.NumFmt != nil && *style.NumFmt != "" {
		result.CustomNumFmt = style.NumFmt
	}

	// DecimalPlaces
	if style.DecimalPlaces != nil && *style.DecimalPlaces > 0 {
		result.DecimalPlaces = style.DecimalPlaces
	}

	return result
}

func convertExcelizeStyleToCellStyle(style *excelize.Style) *CellStyle {
	result := &CellStyle{}

	// Border
	if len(style.Border) > 0 {
		var borders []Border
		for _, border := range style.Border {
			borderStyle := Border{
				Type: BorderType(border.Type),
			}
			if border.Color != "" {
				borderStyle.Color = "#" + strings.ToUpper(border.Color)
			}
			if border.Style != 0 {
				borderStyle.Style = intToBorderStyleName(border.Style)
			}
			borders = append(borders, borderStyle)
		}
		if len(borders) > 0 {
			result.Border = borders
		}
	}

	// Font
	if style.Font != nil {
		font := &FontStyle{}
		if style.Font.Bold {
			font.Bold = &style.Font.Bold
		}
		if style.Font.Italic {
			font.Italic = &style.Font.Italic
		}
		if style.Font.Underline != "" {
			underline := FontUnderline(style.Font.Underline)
			font.Underline = &underline
		}
		if style.Font.Size > 0 {
			size := int(style.Font.Size)
			font.Size = &size
		}
		if style.Font.Strike {
			font.Strike = &style.Font.Strike
		}
		if style.Font.Color != "" {
			color := "#" + strings.ToUpper(style.Font.Color)
			font.Color = &color
		}
		if style.Font.VertAlign != "" {
			vertAlign := FontVertAlign(style.Font.VertAlign)
			font.VertAlign = &vertAlign
		}
		if font.Bold != nil || font.Italic != nil || font.Underline != nil || font.Size != nil || font.Strike != nil || font.Color != nil || font.VertAlign != nil {
			result.Font = font
		}
	}

	// Fill
	if style.Fill.Type != "" || style.Fill.Pattern != 0 || len(style.Fill.Color) > 0 {
		fill := &FillStyle{}
		if style.Fill.Type != "" {
			fill.Type = FillType(style.Fill.Type)
		}
		if style.Fill.Pattern != 0 {
			fill.Pattern = intToFillPatternName(style.Fill.Pattern)
		}
		if len(style.Fill.Color) > 0 {
			var colors []string
			for _, color := range style.Fill.Color {
				if color != "" {
					colors = append(colors, "#"+strings.ToUpper(color))
				}
			}
			if len(colors) > 0 {
				fill.Color = colors
			}
		}
		if style.Fill.Shading != 0 {
			shading := intToFillShadingName(style.Fill.Shading)
			fill.Shading = &shading
		}
		if fill.Type != "" || fill.Pattern != FillPatternNone || len(fill.Color) > 0 || fill.Shading != nil {
			result.Fill = fill
		}
	}

	// NumFmt
	if style.CustomNumFmt != nil && *style.CustomNumFmt != "" {
		result.NumFmt = style.CustomNumFmt
	}

	// DecimalPlaces
	if style.DecimalPlaces != nil && *style.DecimalPlaces != 0 {
		result.DecimalPlaces = style.DecimalPlaces
	}

	return result
}

func intToBorderStyleName(style int) BorderStyle {
	styles := map[int]BorderStyle{
		0:  BorderStyleNone,
		1:  BorderStyleContinuous,
		2:  BorderStyleContinuous,
		3:  BorderStyleDash,
		4:  BorderStyleDot,
		5:  BorderStyleContinuous,
		6:  BorderStyleDouble,
		7:  BorderStyleContinuous,
		8:  BorderStyleDashDot,
		9:  BorderStyleDashDotDot,
		10: BorderStyleSlantDashDot,
		11: BorderStyleContinuous,
		12: BorderStyleMediumDashDot,
		13: BorderStyleMediumDashDotDot,
	}
	if name, exists := styles[style]; exists {
		return name
	}
	return BorderStyleContinuous
}

func intToFillPatternName(pattern int) FillPattern {
	patterns := map[int]FillPattern{
		0:  FillPatternNone,
		1:  FillPatternSolid,
		2:  FillPatternMediumGray,
		3:  FillPatternDarkGray,
		4:  FillPatternLightGray,
		5:  FillPatternDarkHorizontal,
		6:  FillPatternDarkVertical,
		7:  FillPatternDarkDown,
		8:  FillPatternDarkUp,
		9:  FillPatternDarkGrid,
		10: FillPatternDarkTrellis,
		11: FillPatternLightHorizontal,
		12: FillPatternLightVertical,
		13: FillPatternLightDown,
		14: FillPatternLightUp,
		15: FillPatternLightGrid,
		16: FillPatternLightTrellis,
		17: FillPatternGray125,
		18: FillPatternGray0625,
	}
	if name, exists := patterns[pattern]; exists {
		return name
	}
	return FillPatternNone
}

func intToFillShadingName(shading int) FillShading {
	shadings := map[int]FillShading{
		0: FillShadingHorizontal,
		1: FillShadingVertical,
		2: FillShadingDiagonalDown,
		3: FillShadingDiagonalUp,
		4: FillShadingFromCenter,
		5: FillShadingFromCorner,
	}
	if name, exists := shadings[shading]; exists {
		return name
	}
	return FillShadingHorizontal
}

func borderStyleNameToInt(style BorderStyle) int {
	styles := map[BorderStyle]int{
		BorderStyleNone:             0,
		BorderStyleContinuous:       1,
		BorderStyleDash:             3,
		BorderStyleDot:              4,
		BorderStyleDouble:           6,
		BorderStyleDashDot:          8,
		BorderStyleDashDotDot:       9,
		BorderStyleSlantDashDot:     10,
		BorderStyleMediumDashDot:    12,
		BorderStyleMediumDashDotDot: 13,
	}
	if value, exists := styles[style]; exists {
		return value
	}
	return 1
}

func fillPatternNameToInt(pattern FillPattern) int {
	patterns := map[FillPattern]int{
		FillPatternNone:            0,
		FillPatternSolid:           1,
		FillPatternMediumGray:      2,
		FillPatternDarkGray:        3,
		FillPatternLightGray:       4,
		FillPatternDarkHorizontal:  5,
		FillPatternDarkVertical:    6,
		FillPatternDarkDown:        7,
		FillPatternDarkUp:          8,
		FillPatternDarkGrid:        9,
		FillPatternDarkTrellis:     10,
		FillPatternLightHorizontal: 11,
		FillPatternLightVertical:   12,
		FillPatternLightDown:       13,
		FillPatternLightUp:         14,
		FillPatternLightGrid:       15,
		FillPatternLightTrellis:    16,
		FillPatternGray125:         17,
		FillPatternGray0625:        18,
	}
	if value, exists := patterns[pattern]; exists {
		return value
	}
	return 0
}

func fillShadingNameToInt(shading FillShading) int {
	shadings := map[FillShading]int{
		FillShadingHorizontal:   0,
		FillShadingVertical:     1,
		FillShadingDiagonalDown: 2,
		FillShadingDiagonalUp:   3,
		FillShadingFromCenter:   4,
		FillShadingFromCorner:   5,
	}
	if value, exists := shadings[shading]; exists {
		return value
	}
	return 0
}

// updateDimention updates the dimension of the worksheet after a cell is updated.
func (w *ExcelizeWorksheet) updateDimension(updatedCell string) error {
	// Use the repaired dimension so a stale single-cell dimension does not
	// keep the workbook reporting a one-cell used range forever.
	dimension, err := w.GetDimention()
	if err != nil {
		return err
	}
	start, end, err := ParseA1Range(dimension)
	if err != nil {
		return err
	}
	startCol, startRow, endCol, endRow := start.Col, start.Row, end.Col, end.Row
	updatedCol, updatedRow, err := excelize.CellNameToCoordinates(updatedCell)
	if err != nil {
		return err
	}
	if startCol > updatedCol {
		startCol = updatedCol
	}
	if endCol < updatedCol {
		endCol = updatedCol
	}
	if startRow > updatedRow {
		startRow = updatedRow
	}
	if endRow < updatedRow {
		endRow = updatedRow
	}
	startRange, err := excelize.CoordinatesToCellName(startCol, startRow)
	if err != nil {
		return err
	}
	endRange, err := excelize.CoordinatesToCellName(endCol, endRow)
	if err != nil {
		return err
	}
	updatedDimension := fmt.Sprintf("%s:%s", startRange, endRange)
	return w.file.SetSheetDimension(w.sheetName, updatedDimension)
}
