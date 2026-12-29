package excel

import (
	"fmt"
	"sort"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

// maxReferenceScanCells caps the number of cells inspected while looking for
// references. Larger workbooks get a truncated result instead of blocking.
const maxReferenceScanCells = 200000

// ---------------------------------------------------------------------------
// Workbook level operations
// ---------------------------------------------------------------------------

// RenameSheet renames a sheet and rewrites every supported reference to the old
// name. excelize only updates defined names, so formulas, data validations,
// conditional formats and hyperlinks are rewritten here.
func (e *ExcelizeExcel) RenameSheet(oldName, newName string) (int, []string, error) {
	if index, err := e.file.GetSheetIndex(oldName); err != nil {
		return 0, nil, err
	} else if index < 0 {
		return 0, nil, fmt.Errorf("sheet %q does not exist", oldName)
	}
	if !strings.EqualFold(oldName, newName) {
		if index, err := e.file.GetSheetIndex(newName); err == nil && index >= 0 {
			return 0, nil, fmt.Errorf("sheet %q already exists", newName)
		}
	}
	if err := e.file.SetSheetName(oldName, newName); err != nil {
		return 0, nil, err
	}
	// Chart and pivot cache parts are invisible to excelize; queue their
	// rewrite for Save. A case-only rename needs no rewrite: references are
	// matched case-insensitively.
	if !strings.EqualFold(oldName, newName) {
		e.queueReferenceRewrite(oldName, newName)
	}
	// Scan after the rename: defined names were already fixed by excelize and
	// every remaining appearance of the old name is something we must rewrite.
	refs, _, err := e.FindSheetReferences(oldName)
	if err != nil {
		return 0, nil, err
	}
	rewritten := 0
	var warnings []string
	seenValidation := make(map[string]bool)
	seenConditional := make(map[string]bool)
	for _, ref := range refs {
		switch ref.Kind {
		case "formula":
			formula, err := e.file.GetCellFormula(ref.Sheet, ref.Cell)
			if err != nil {
				warnings = append(warnings, fmt.Sprintf("%s!%s: %v", ref.Sheet, ref.Cell, err))
				continue
			}
			updated, changed := RewriteSheetReferences(formula, oldName, newName)
			if !changed {
				continue
			}
			if err := e.file.SetCellFormula(ref.Sheet, ref.Cell, updated); err != nil {
				warnings = append(warnings, fmt.Sprintf("%s!%s: %v", ref.Sheet, ref.Cell, err))
				continue
			}
			rewritten++
		case "definedName":
			// SetSheetName already rewrote defined names.
		case "dataValidation":
			key := ref.Sheet + "\x00" + ref.Range
			if seenValidation[key] {
				continue
			}
			seenValidation[key] = true
			n, err := e.rewriteDataValidations(ref.Sheet, oldName, newName)
			if err != nil {
				warnings = append(warnings, fmt.Sprintf("data validation %s!%s: %v", ref.Sheet, ref.Range, err))
				continue
			}
			rewritten += n
		case "conditionalFormat":
			key := ref.Sheet + "\x00" + ref.Range
			if seenConditional[key] {
				continue
			}
			seenConditional[key] = true
			n, err := e.rewriteConditionalFormats(ref.Sheet, ref.Range, oldName, newName)
			if err != nil {
				warnings = append(warnings, fmt.Sprintf("conditional format %s!%s: %v", ref.Sheet, ref.Range, err))
				continue
			}
			rewritten += n
		case "pivotTable":
			warnings = append(warnings, fmt.Sprintf("pivot table %s uses this sheet; excelize cannot rewrite its source reference", ref.Name))
		case "hyperlink":
			_, target, linkErr := e.file.GetCellHyperLink(ref.Sheet, ref.Cell)
			if linkErr != nil {
				warnings = append(warnings, fmt.Sprintf("hyperlink %s!%s: %v", ref.Sheet, ref.Cell, linkErr))
				continue
			}
			updated, changed := RewriteSheetReferences(target, oldName, newName)
			if !changed {
				continue
			}
			if err := e.file.SetCellHyperLink(ref.Sheet, ref.Cell, updated, "Location"); err != nil {
				warnings = append(warnings, fmt.Sprintf("hyperlink %s!%s: %v", ref.Sheet, ref.Cell, err))
				continue
			}
			rewritten++
		}
	}
	return rewritten, warnings, nil
}

// DeleteSheet deletes a sheet according to mode.
func (e *ExcelizeExcel) DeleteSheet(sheetName string, mode DeleteSheetMode) ([]SheetReference, error) {
	if index, err := e.file.GetSheetIndex(sheetName); err != nil {
		return nil, err
	} else if index < 0 {
		return nil, fmt.Errorf("sheet %q does not exist", sheetName)
	}
	if len(e.file.GetSheetList()) <= 1 {
		return nil, fmt.Errorf("cannot delete the only worksheet in the workbook")
	}
	refs, _, err := e.FindSheetReferences(sheetName)
	if err != nil {
		return nil, err
	}
	switch mode {
	case DeleteSheetModeError:
		if len(refs) > 0 {
			return refs, fmt.Errorf("sheet %q is referenced by %d location(s)", sheetName, len(refs))
		}
	case DeleteSheetModeRef:
		for _, ref := range refs {
			if ref.Kind == "chart" || ref.Kind == "pivotCache" {
				continue
			}
			if err := e.applyDeleteReference(ref, sheetName); err != nil {
				return refs, fmt.Errorf("failed to rewrite a reference before deleting %q: %w", sheetName, err)
			}
		}
		e.queueReferenceRewrite(sheetName, "#REF!")
	case DeleteSheetModeForce, "":
		// Nothing to rewrite.
	default:
		return nil, fmt.Errorf("invalid onReferences mode: %s", mode)
	}
	if err := e.file.DeleteSheet(sheetName); err != nil {
		return refs, err
	}
	return refs, nil
}

func (e *ExcelizeExcel) applyDeleteReference(ref SheetReference, sheetName string) error {
	switch ref.Kind {
	case "formula":
		formula, err := e.file.GetCellFormula(ref.Sheet, ref.Cell)
		if err != nil {
			return err
		}
		updated, changed := RewriteSheetReferences(formula, sheetName, "#REF!")
		if !changed {
			return nil
		}
		return e.file.SetCellFormula(ref.Sheet, ref.Cell, updated)
	case "definedName":
		names := e.file.GetDefinedName()
		for i := range names {
			if names[i].Name != ref.Name || names[i].Scope != ref.Range {
				continue
			}
			updated, changed := RewriteSheetReferences(names[i].RefersTo, sheetName, "#REF!")
			if !changed {
				continue
			}
			names[i].RefersTo = updated
			return e.file.SetDefinedName(&names[i])
		}
	case "dataValidation":
		_, err := e.rewriteDataValidations(ref.Sheet, sheetName, "#REF!")
		return err
	case "conditionalFormat":
		_, err := e.rewriteConditionalFormats(ref.Sheet, ref.Range, sheetName, "#REF!")
		return err
	case "pivotTable":
		// Not supported by excelize; reported as warnings by the tool.
	case "hyperlink":
		_, target, err := e.file.GetCellHyperLink(ref.Sheet, ref.Cell)
		if err != nil || target == "" {
			return nil
		}
		updated, changed := RewriteSheetReferences(target, sheetName, "#REF!")
		if !changed {
			return nil
		}
		return e.file.SetCellHyperLink(ref.Sheet, ref.Cell, updated, "Location")
	}
	return nil
}

// FindSheetReferences scans formulas, defined names, data validations,
// conditional formats and pivot table sources for references to sheetName.
func (e *ExcelizeExcel) FindSheetReferences(sheetName string) ([]SheetReference, bool, error) {
	var refs []SheetReference
	truncated := false
	scanned := 0

	for _, name := range e.file.GetSheetList() {
		// Use the concrete rows rather than the stored dimension: a stale
		// <dimension> can claim "A1" while the data starts far below or to the
		// right, which would waste the scan budget on empty cells.
		rows, rowsErr := e.file.GetRows(name)
		if rowsErr != nil {
			continue
		}
		for rowIndex, row := range rows {
			if truncated {
				break
			}
			for colIndex := range row {
				scanned++
				if scanned > maxReferenceScanCells {
					truncated = true
					break
				}
				cell, err := excelize.CoordinatesToCellName(colIndex+1, rowIndex+1)
				if err != nil {
					continue
				}
				if ok, target, linkErr := e.file.GetCellHyperLink(name, cell); linkErr == nil && ok && FormulaReferencesSheet(target, sheetName) {
					refs = append(refs, SheetReference{
						Kind:    "hyperlink",
						Sheet:   name,
						Cell:    cell,
						Formula: target,
					})
				}
				formula, err := e.file.GetCellFormula(name, cell)
				if err != nil || formula == "" {
					continue
				}
				if FormulaReferencesSheet(formula, sheetName) {
					refs = append(refs, SheetReference{
						Kind:    "formula",
						Sheet:   name,
						Cell:    cell,
						Formula: formula,
					})
				}
			}
		}

		validations, err := e.file.GetDataValidations(name)
		if err == nil {
			for _, dv := range validations {
				if FormulaReferencesSheet(dv.Formula1, sheetName) || FormulaReferencesSheet(dv.Formula2, sheetName) {
					refs = append(refs, SheetReference{
						Kind:    "dataValidation",
						Sheet:   name,
						Range:   dv.Sqref,
						Formula: strings.TrimSpace(dv.Formula1 + " " + dv.Formula2),
					})
				}
			}
		}

		conditionalFormats, err := e.file.GetConditionalFormats(name)
		if err == nil {
			ranges := make([]string, 0, len(conditionalFormats))
			for rangeRef := range conditionalFormats {
				ranges = append(ranges, rangeRef)
			}
			sort.Strings(ranges)
			for _, rangeRef := range ranges {
				for _, cf := range conditionalFormats[rangeRef] {
					formula := strings.TrimSpace(strings.Join([]string{cf.Criteria, cf.Value, cf.MinValue, cf.MaxValue}, " "))
					if FormulaReferencesSheet(formula, sheetName) {
						refs = append(refs, SheetReference{
							Kind:    "conditionalFormat",
							Sheet:   name,
							Range:   rangeRef,
							Formula: formula,
						})
						break
					}
				}
			}
		}

		pivots, err := e.file.GetPivotTables(name)
		if err == nil {
			for _, pivot := range pivots {
				if FormulaReferencesSheet(pivot.DataRange, sheetName) {
					refs = append(refs, SheetReference{
						Kind:  "pivotTable",
						Sheet: name,
						Name:  pivot.Name,
						Range: pivot.DataRange,
					})
				}
			}
		}
	}

	for _, definedName := range e.file.GetDefinedName() {
		if FormulaReferencesSheet(definedName.RefersTo, sheetName) {
			refs = append(refs, SheetReference{
				Kind:    "definedName",
				Name:    definedName.Name,
				Range:   definedName.Scope,
				Formula: definedName.RefersTo,
			})
		}
	}

	refs = append(refs, e.findPackageReferences(sheetName)...)

	return refs, truncated, nil
}

func (e *ExcelizeExcel) rewriteDataValidations(sheet, oldName, newName string) (int, error) {
	validations, err := e.file.GetDataValidations(sheet)
	if err != nil {
		return 0, err
	}
	rewritten := 0
	for _, dv := range validations {
		formula1, changed1 := RewriteSheetReferences(dv.Formula1, oldName, newName)
		formula2, changed2 := RewriteSheetReferences(dv.Formula2, oldName, newName)
		if !changed1 && !changed2 {
			continue
		}
		dv.Formula1 = formula1
		dv.Formula2 = formula2
		if err := e.file.DeleteDataValidation(sheet, dv.Sqref); err != nil {
			return rewritten, err
		}
		if err := e.file.AddDataValidation(sheet, dv); err != nil {
			return rewritten, err
		}
		rewritten++
	}
	return rewritten, nil
}

func (e *ExcelizeExcel) rewriteConditionalFormats(sheet, rangeRef, oldName, newName string) (int, error) {
	formats, err := e.file.GetConditionalFormats(sheet)
	if err != nil {
		return 0, err
	}
	options, ok := formats[rangeRef]
	if !ok {
		return 0, nil
	}
	changedAny := false
	for i := range options {
		updated, changed := rewriteConditionalFormatOptions(options[i], oldName, newName)
		if changed {
			options[i] = updated
			changedAny = true
		}
	}
	if !changedAny {
		return 0, nil
	}
	if err := e.file.UnsetConditionalFormat(sheet, rangeRef); err != nil {
		return 0, err
	}
	if err := e.file.SetConditionalFormat(sheet, rangeRef, options); err != nil {
		return 0, err
	}
	return 1, nil
}

func rewriteConditionalFormatOptions(opt excelize.ConditionalFormatOptions, oldName, newName string) (excelize.ConditionalFormatOptions, bool) {
	changed := false
	for _, field := range []*string{&opt.Criteria, &opt.Value, &opt.MinValue, &opt.MaxValue} {
		updated, c := RewriteSheetReferences(*field, oldName, newName)
		if c {
			*field = updated
			changed = true
		}
	}
	return opt, changed
}

// ---------------------------------------------------------------------------
// Worksheet level operations
// ---------------------------------------------------------------------------

func (w *ExcelizeWorksheet) GetCellType(cell string) (string, error) {
	cellType, err := w.file.GetCellType(w.sheetName, cell)
	if err != nil {
		return "", err
	}
	switch cellType {
	case excelize.CellTypeBool:
		return "bool", nil
	case excelize.CellTypeDate:
		return "date", nil
	case excelize.CellTypeError:
		return "error", nil
	case excelize.CellTypeFormula:
		return "formula", nil
	case excelize.CellTypeInlineString:
		return "string", nil
	case excelize.CellTypeNumber:
		return "number", nil
	case excelize.CellTypeSharedString:
		return "string", nil
	default:
		return "unset", nil
	}
}

func (w *ExcelizeWorksheet) Calculate(cell string) (string, error) {
	return w.file.CalcCellValue(w.sheetName, cell)
}

func (w *ExcelizeWorksheet) InsertRows(row, n int) error {
	if row < 1 || n < 1 {
		return fmt.Errorf("row and count must be positive")
	}
	return w.file.InsertRows(w.sheetName, row, n)
}

func (w *ExcelizeWorksheet) InsertColumns(col, n int) error {
	if col < 1 || n < 1 {
		return fmt.Errorf("column and count must be positive")
	}
	columnName, err := excelize.ColumnNumberToName(col)
	if err != nil {
		return err
	}
	return w.file.InsertCols(w.sheetName, columnName, n)
}

func (w *ExcelizeWorksheet) DeleteRows(row, n int) error {
	if row < 1 || n < 1 {
		return fmt.Errorf("row and count must be positive")
	}
	for i := 0; i < n; i++ {
		if err := w.file.RemoveRow(w.sheetName, row); err != nil {
			return err
		}
	}
	return nil
}

func (w *ExcelizeWorksheet) DeleteColumns(col, n int) error {
	if col < 1 || n < 1 {
		return fmt.Errorf("column and count must be positive")
	}
	columnName, err := excelize.ColumnNumberToName(col)
	if err != nil {
		return err
	}
	for i := 0; i < n; i++ {
		if err := w.file.RemoveCol(w.sheetName, columnName); err != nil {
			return err
		}
	}
	return nil
}

func (w *ExcelizeWorksheet) MergeCells(rangeRef string) error {
	start, end, err := ParseA1Range(rangeRef)
	if err != nil {
		return err
	}
	existing, err := w.file.GetMergeCells(w.sheetName)
	if err != nil {
		return err
	}
	for i := range existing {
		otherStart, otherEnd, parseErr := ParseA1Range(existing[i][0])
		if parseErr != nil {
			continue
		}
		if otherStart == start && otherEnd == end {
			// Already merged exactly as requested.
			return nil
		}
		if rangesOverlap(start, end, otherStart, otherEnd) {
			return fmt.Errorf("range %s overlaps existing merged range %s", rangeRef, existing[i][0])
		}
	}
	topLeft, err := excelize.CoordinatesToCellName(start.Col, start.Row)
	if err != nil {
		return err
	}
	bottomRight, err := excelize.CoordinatesToCellName(end.Col, end.Row)
	if err != nil {
		return err
	}
	return w.file.MergeCell(w.sheetName, topLeft, bottomRight)
}

// rangesOverlap reports whether two inclusive A1 ranges intersect.
func rangesOverlap(aStart, aEnd, bStart, bEnd CellRef) bool {
	return aStart.Col <= bEnd.Col && bStart.Col <= aEnd.Col &&
		aStart.Row <= bEnd.Row && bStart.Row <= aEnd.Row
}

func (w *ExcelizeWorksheet) UnmergeCells(rangeRef string) error {
	start, end, err := ParseA1Range(rangeRef)
	if err != nil {
		return err
	}
	topLeft, err := excelize.CoordinatesToCellName(start.Col, start.Row)
	if err != nil {
		return err
	}
	bottomRight, err := excelize.CoordinatesToCellName(end.Col, end.Row)
	if err != nil {
		return err
	}
	return w.file.UnmergeCell(w.sheetName, topLeft, bottomRight)
}

func (w *ExcelizeWorksheet) GetMergedCells() ([]string, error) {
	merged, err := w.file.GetMergeCells(w.sheetName)
	if err != nil {
		return nil, err
	}
	result := make([]string, 0, len(merged))
	for i := range merged {
		result = append(result, merged[i][0])
	}
	return result, nil
}

// sortCell is a snapshot of one cell inside a sort range. The snapshot allows
// the rows to be reordered after every source value has been read, so writing
// cannot clobber data that has not been read yet.
type sortCell struct {
	value    string
	formula  string
	cellType string
	styleID  int
}

// SortRange sorts a range by key column. Rows are moved as complete records:
// values keep their type, formulas shift their relative references with the
// row, and cell styles follow the row. excelize has no row-move API, so the
// implementation snapshots the range, sorts the row indexes and writes the
// snapshot back. The boolean return value is always false; it is kept for
// interface compatibility with backends that can only sort values.
func (w *ExcelizeWorksheet) SortRange(opts SortOptions) (bool, error) {
	start, end, err := ParseA1Range(opts.Range)
	if err != nil {
		return false, err
	}
	keyColumn, err := parseColumnReference(opts.KeyColumn)
	if err != nil {
		return false, err
	}
	if keyColumn < start.Col || keyColumn > end.Col {
		return false, fmt.Errorf("key column %s is outside of range %s", opts.KeyColumn, opts.Range)
	}
	rows := end.Row - start.Row + 1
	cols := end.Col - start.Col + 1
	if rows < 1 || cols < 1 {
		return false, fmt.Errorf("empty sort range")
	}
	merged, err := w.file.GetMergeCells(w.sheetName)
	if err != nil {
		return false, err
	}
	for i := range merged {
		mergedStart, mergedEnd, parseErr := ParseA1Range(merged[i][0])
		if parseErr != nil {
			continue
		}
		if rangesOverlap(mergedStart, mergedEnd, start, end) {
			return false, fmt.Errorf("range %s intersects merged cells %s; unmerge them before sorting", opts.Range, merged[i][0])
		}
	}

	cells := make([][]sortCell, rows)
	for r := 0; r < rows; r++ {
		cells[r] = make([]sortCell, cols)
		for c := 0; c < cols; c++ {
			cell, _ := excelize.CoordinatesToCellName(start.Col+c, start.Row+r)
			formula, formulaErr := w.file.GetCellFormula(w.sheetName, cell)
			if formulaErr != nil {
				return false, formulaErr
			}
			value, valueErr := w.getRawValue(cell)
			if valueErr != nil {
				return false, valueErr
			}
			cellType, typeErr := w.GetCellType(cell)
			if typeErr != nil {
				return false, typeErr
			}
			styleID, styleErr := w.file.GetCellStyle(w.sheetName, cell)
			if styleErr != nil {
				return false, styleErr
			}
			cells[r][c] = sortCell{value: value, formula: formula, cellType: cellType, styleID: styleID}
		}
	}

	dataStart := 0
	if opts.HasHeader && rows > 1 {
		dataStart = 1
	}
	keyIndex := keyColumn - start.Col
	order := make([]int, 0, rows-dataStart)
	for r := dataStart; r < rows; r++ {
		order = append(order, r)
	}
	sort.SliceStable(order, func(i, j int) bool {
		a := order[i]
		b := order[j]
		cmp := compareSortValues(cells[a][keyIndex].value, cells[b][keyIndex].value, opts.CaseSensitive)
		if opts.Ascending {
			return cmp < 0
		}
		return cmp > 0
	})

	for outIndex, sourceIndex := range order {
		targetRow := start.Row + dataStart + outIndex
		deltaRow := targetRow - (start.Row + sourceIndex)
		for c := 0; c < cols; c++ {
			targetCell, _ := excelize.CoordinatesToCellName(start.Col+c, targetRow)
			source := cells[sourceIndex][c]
			if source.formula != "" {
				formula := strings.TrimPrefix(source.formula, "=")
				shifted, shiftErr := ShiftFormula(formula, deltaRow, 0)
				if shiftErr != nil {
					return false, shiftErr
				}
				if err := w.file.SetCellFormula(w.sheetName, targetCell, shifted); err != nil {
					return false, err
				}
			} else if err := w.setSortedValue(targetCell, source); err != nil {
				return false, err
			}
			if err := w.file.SetCellStyle(w.sheetName, targetCell, targetCell, source.styleID); err != nil {
				return false, err
			}
		}
	}
	_, _ = w.scanUsedRange()
	if err := w.updateDimensionRange(start.Row, end.Row, start.Col, end.Col); err != nil {
		return false, err
	}
	return false, nil
}

// setSortedValue writes a non-formula cell back with the type it had before
// the sort, so numeric cells stay numeric and text such as "001" keeps its
// leading zeros.
func (w *ExcelizeWorksheet) setSortedValue(cell string, source sortCell) error {
	switch source.cellType {
	case "number", "date":
		if number, err := strconv.ParseFloat(source.value, 64); err == nil {
			return w.file.SetCellFloat(w.sheetName, cell, number, -1, 64)
		}
		return w.file.SetCellStr(w.sheetName, cell, source.value)
	case "bool":
		return w.file.SetCellBool(w.sheetName, cell, strings.EqualFold(source.value, "true") || source.value == "1")
	case "string":
		return w.file.SetCellStr(w.sheetName, cell, source.value)
	default:
		if source.value == "" {
			return w.file.SetCellValue(w.sheetName, cell, "")
		}
		return w.file.SetCellValue(w.sheetName, cell, typedValue(source.value))
	}
}

func (w *ExcelizeWorksheet) getRawValue(cell string) (string, error) {
	return w.file.GetCellValue(w.sheetName, cell, excelize.Options{RawCellValue: true})
}

func compareSortValues(a, b string, caseSensitive bool) int {
	if a == "" && b == "" {
		return 0
	}
	if a == "" {
		return 1
	}
	if b == "" {
		return -1
	}
	af, aerr := strconv.ParseFloat(a, 64)
	bf, berr := strconv.ParseFloat(b, 64)
	if aerr == nil && berr == nil {
		switch {
		case af < bf:
			return -1
		case af > bf:
			return 1
		default:
			return 0
		}
	}
	if !caseSensitive {
		a = strings.ToLower(a)
		b = strings.ToLower(b)
	}
	switch {
	case a < b:
		return -1
	case a > b:
		return 1
	default:
		return 0
	}
}

func typedValue(value string) any {
	if value == "" {
		return ""
	}
	if number, err := strconv.ParseFloat(value, 64); err == nil {
		return number
	}
	if strings.EqualFold(value, "true") {
		return true
	}
	if strings.EqualFold(value, "false") {
		return false
	}
	return value
}

func (w *ExcelizeWorksheet) updateDimensionRange(startRow, endRow, startCol, endCol int) error {
	current, err := w.GetDimention()
	if err != nil {
		return err
	}
	currentStart, currentEnd, err := ParseA1Range(current)
	if err != nil {
		return err
	}
	if currentStart.Col < startCol {
		startCol = currentStart.Col
	}
	if currentStart.Row < startRow {
		startRow = currentStart.Row
	}
	if currentEnd.Col > endCol {
		endCol = currentEnd.Col
	}
	if currentEnd.Row > endRow {
		endRow = currentEnd.Row
	}
	startCell, _ := excelize.CoordinatesToCellName(startCol, startRow)
	endCell, _ := excelize.CoordinatesToCellName(endCol, endRow)
	return w.file.SetSheetDimension(w.sheetName, startCell+":"+endCell)
}

func (w *ExcelizeWorksheet) SetAutoFilter(rangeRef string, filters []FilterRule) error {
	options := make([]excelize.AutoFilterOptions, 0, len(filters))
	for _, filter := range filters {
		options = append(options, excelize.AutoFilterOptions{
			Column:     filter.Column,
			Expression: filter.Expression,
		})
	}
	return w.file.AutoFilter(w.sheetName, rangeRef, options)
}

// ClearAutoFilter removes the AutoFilter of the worksheet. excelize has no
// public clear API, so the removal is recorded and applied to the saved package
// by Save (see applyPendingAutoFilterClears). The hidden _FilterDatabase
// defined name is deleted immediately.
func (w *ExcelizeWorksheet) ClearAutoFilter() error {
	w.pending[w.sheetName] = true
	for _, name := range w.file.GetDefinedName() {
		if (name.Name == "_xlnm._FilterDatabase" || name.Name == "_FilterDatabase") && name.Scope == w.sheetName {
			if err := w.file.DeleteDefinedName(&name); err != nil && err != excelize.ErrDefinedNameScope {
				return err
			}
		}
	}
	return nil
}

// removeAutoFilterXML drops the <autoFilter> element and the filterMode
// attribute from a worksheet XML document without breaking the rest of it.
func removeAutoFilterXML(sheetXML []byte) []byte {
	text := string(sheetXML)
	// Drop <autoFilter .../> or <autoFilter ...>...</autoFilter>.
	for {
		start := strings.Index(text, "<autoFilter")
		if start < 0 {
			break
		}
		end := strings.Index(text[start:], "</autoFilter>")
		if end >= 0 {
			end = start + end + len("</autoFilter>")
		} else {
			closeTag := strings.Index(text[start:], "/>")
			if closeTag < 0 {
				break
			}
			end = start + closeTag + len("/>")
		}
		text = text[:start] + text[end:]
	}
	// Drop the filterMode attribute in any of its serialized forms.
	for _, attribute := range []string{` filterMode="1"`, ` filterMode="0"`, ` filterMode="true"`, ` filterMode="false"`} {
		text = strings.ReplaceAll(text, attribute, "")
	}
	return []byte(text)
}

func (w *ExcelizeWorksheet) SetConditionalFormats(rangeRef string, rules []ConditionalFormatRule) error {
	options := make([]excelize.ConditionalFormatOptions, 0, len(rules))
	for _, rule := range rules {
		option, err := toExcelizeConditionalFormat(rule, w.file)
		if err != nil {
			return err
		}
		options = append(options, option)
	}
	return w.file.SetConditionalFormat(w.sheetName, rangeRef, options)
}

func toExcelizeConditionalFormat(rule ConditionalFormatRule, file *excelize.File) (excelize.ConditionalFormatOptions, error) {
	option := excelize.ConditionalFormatOptions{
		Type:     rule.Type,
		Criteria: rule.Criteria,
		Value:    rule.Value,
	}
	if rule.Type == "cell" && (strings.EqualFold(rule.Criteria, "between") || strings.EqualFold(rule.Criteria, "not between") || strings.EqualFold(rule.Criteria, "notBetween")) {
		option.MinValue = rule.Value
		option.MaxValue = rule.Value2
		option.Value = ""
	}
	if rule.Type == "formula" {
		option.Criteria = strings.TrimPrefix(rule.Value, "=")
	}
	if rule.FillColor != "" || rule.FontColor != "" || rule.Bold != nil {
		style := &excelize.Style{}
		if rule.FillColor != "" {
			style.Fill = excelize.Fill{
				Type:    "pattern",
				Pattern: 1,
				Color:   []string{strings.TrimPrefix(rule.FillColor, "#")},
			}
		}
		if rule.FontColor != "" || rule.Bold != nil {
			style.Font = &excelize.Font{Color: strings.TrimPrefix(rule.FontColor, "#")}
			if rule.Bold != nil {
				style.Font.Bold = *rule.Bold
			}
		}
		styleID, err := file.NewConditionalStyle(style)
		if err != nil {
			return option, err
		}
		option.Format = &styleID
	}
	return option, nil
}

func (w *ExcelizeWorksheet) GetConditionalFormats() (map[string][]ConditionalFormatRule, error) {
	formats, err := w.file.GetConditionalFormats(w.sheetName)
	if err != nil {
		return nil, err
	}
	result := make(map[string][]ConditionalFormatRule, len(formats))
	for rangeRef, options := range formats {
		rules := make([]ConditionalFormatRule, 0, len(options))
		for _, option := range options {
			rule := ConditionalFormatRule{
				Type:     option.Type,
				Criteria: option.Criteria,
				Value:    option.Value,
			}
			if option.MinValue != "" || option.MaxValue != "" {
				rule.Value = option.MinValue
				rule.Value2 = option.MaxValue
			}
			if option.Format != nil {
				// Format is a dxf (differential style) id, so it must be read
				// with GetConditionalStyle, not the cell style API.
				if style, styleErr := w.file.GetConditionalStyle(*option.Format); styleErr == nil && style != nil {
					applyStyleToConditionalRule(style, &rule)
				}
			}
			rules = append(rules, rule)
		}
		result[rangeRef] = rules
	}
	return result, nil
}

// applyStyleToConditionalRule copies the fill color, font color and bold flag of
// a dxf style back into the backend independent rule.
func applyStyleToConditionalRule(style *excelize.Style, rule *ConditionalFormatRule) {
	if len(style.Fill.Color) > 0 {
		rule.FillColor = "#" + strings.TrimPrefix(strings.ToUpper(style.Fill.Color[0]), "#")
	}
	if style.Font != nil {
		if style.Font.Color != "" {
			rule.FontColor = "#" + strings.TrimPrefix(strings.ToUpper(style.Font.Color), "#")
		}
		// A dxf style leaves Bold false when the rule does not specify it, so
		// only report bold when it is actually set.
		if style.Font.Bold {
			bold := true
			rule.Bold = &bold
		}
	}
}

func (w *ExcelizeWorksheet) ClearConditionalFormats(rangeRef string) error {
	return w.file.UnsetConditionalFormat(w.sheetName, rangeRef)
}

func parseColumnReference(value string) (int, error) {
	normalized := strings.ReplaceAll(strings.TrimSpace(value), "$", "")
	if normalized == "" {
		return 0, fmt.Errorf("column is required")
	}
	if number, err := strconv.Atoi(normalized); err == nil {
		if number < 1 || number > maxColumnNumber {
			return 0, fmt.Errorf("column out of range: %s", value)
		}
		return number, nil
	}
	number, err := excelize.ColumnNameToNumber(strings.ToUpper(normalized))
	if err != nil {
		return 0, fmt.Errorf("invalid column: %s", value)
	}
	if number < 1 || number > maxColumnNumber {
		return 0, fmt.Errorf("column out of range: %s", value)
	}
	return number, nil
}
