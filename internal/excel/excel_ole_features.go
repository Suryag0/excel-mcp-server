package excel

import (
	"fmt"
	"strconv"
	"strings"

	"github.com/go-ole/go-ole"
	"github.com/go-ole/go-ole/oleutil"
	"github.com/xuri/excelize/v2"
)

// ---------------------------------------------------------------------------
// Workbook level operations
// ---------------------------------------------------------------------------

// RenameSheet renames a sheet in the live Excel instance. Excel updates all
// references natively, so no formula rewriting is needed.
func (o *OleExcel) RenameSheet(oldName, newName string) (int, []string, error) {
	if !strings.EqualFold(oldName, newName) {
		if existing, err := o.FindSheet(newName); err == nil {
			existing.Release()
			return 0, nil, fmt.Errorf("sheet %q already exists", newName)
		}
	}
	worksheet, err := o.FindSheet(oldName)
	if err != nil {
		return 0, nil, err
	}
	defer worksheet.Release()
	if _, err := oleutil.PutProperty(worksheet.(*OleWorksheet).worksheet, "Name", newName); err != nil {
		return 0, nil, err
	}
	return 0, nil, nil
}

// DeleteSheet deletes a sheet in the live Excel instance. Excel itself converts
// references to #REF!; reference scanning is therefore not performed here.
func (o *OleExcel) DeleteSheet(sheetName string, mode DeleteSheetMode) ([]SheetReference, error) {
	sheets, err := o.GetSheets()
	if err != nil {
		return nil, err
	}
	count := len(sheets)
	for _, sheet := range sheets {
		sheet.Release()
	}
	if count <= 1 {
		return nil, fmt.Errorf("cannot delete the only worksheet in the workbook")
	}
	worksheet, err := o.FindSheet(sheetName)
	if err != nil {
		return nil, err
	}
	defer worksheet.Release()
	previousDisplayAlerts := oleutil.MustGetProperty(o.application, "DisplayAlerts").Value()
	if _, err := oleutil.PutProperty(o.application, "DisplayAlerts", false); err == nil {
		defer oleutil.PutProperty(o.application, "DisplayAlerts", previousDisplayAlerts)
	}
	if _, err := oleutil.CallMethod(worksheet.(*OleWorksheet).worksheet, "Delete"); err != nil {
		return nil, err
	}
	return nil, nil
}

// FindSheetReferences is not implemented for the OLE backend because Excel keeps
// references consistent when sheets are renamed or deleted.
func (o *OleExcel) FindSheetReferences(sheetName string) ([]SheetReference, bool, error) {
	return nil, false, nil
}

// ---------------------------------------------------------------------------
// Worksheet level operations
// ---------------------------------------------------------------------------

func (o *OleWorksheet) GetCellType(cell string) (string, error) {
	formula, err := o.GetFormula(cell)
	if err != nil {
		return "", err
	}
	if strings.HasPrefix(formula, "=") {
		return "formula", nil
	}
	value, err := o.GetValue(cell)
	if err != nil {
		return "", err
	}
	if value == "" {
		return "unset", nil
	}
	if strings.HasPrefix(value, "#") {
		return "error", nil
	}
	if _, err := strconv.ParseFloat(strings.ReplaceAll(value, ",", ""), 64); err == nil {
		return "number", nil
	}
	if strings.EqualFold(value, "TRUE") || strings.EqualFold(value, "FALSE") {
		return "bool", nil
	}
	return "string", nil
}

func (o *OleWorksheet) Calculate(cell string) (string, error) {
	rangeRef := oleutil.MustGetProperty(o.worksheet, "Range", cell).ToIDispatch()
	defer rangeRef.Release()
	if _, err := oleutil.CallMethod(rangeRef, "Calculate"); err != nil {
		return "", err
	}
	value := oleutil.MustGetProperty(rangeRef, "Text").Value()
	switch v := value.(type) {
	case string:
		return v, nil
	case nil:
		return "", nil
	default:
		return fmt.Sprint(v), nil
	}
}

func (o *OleWorksheet) InsertRows(row, n int) error {
	if row < 1 || n < 1 {
		return fmt.Errorf("row and count must be positive")
	}
	rows := oleutil.MustGetProperty(o.worksheet, "Range", fmt.Sprintf("%d:%d", row, row+n-1)).ToIDispatch()
	defer rows.Release()
	entireRows := oleutil.MustGetProperty(rows, "EntireRow").ToIDispatch()
	defer entireRows.Release()
	_, err := oleutil.CallMethod(entireRows, "Insert")
	return err
}

func (o *OleWorksheet) InsertColumns(col, n int) error {
	if col < 1 || n < 1 {
		return fmt.Errorf("column and count must be positive")
	}
	startName, err := excelize.ColumnNumberToName(col)
	if err != nil {
		return err
	}
	endName, err := excelize.ColumnNumberToName(col + n - 1)
	if err != nil {
		return err
	}
	columns := oleutil.MustGetProperty(o.worksheet, "Range", fmt.Sprintf("%s:%s", startName, endName)).ToIDispatch()
	defer columns.Release()
	entireColumns := oleutil.MustGetProperty(columns, "EntireColumn").ToIDispatch()
	defer entireColumns.Release()
	_, err = oleutil.CallMethod(entireColumns, "Insert")
	return err
}

func (o *OleWorksheet) DeleteRows(row, n int) error {
	if row < 1 || n < 1 {
		return fmt.Errorf("row and count must be positive")
	}
	rows := oleutil.MustGetProperty(o.worksheet, "Range", fmt.Sprintf("%d:%d", row, row+n-1)).ToIDispatch()
	defer rows.Release()
	entireRows := oleutil.MustGetProperty(rows, "EntireRow").ToIDispatch()
	defer entireRows.Release()
	_, err := oleutil.CallMethod(entireRows, "Delete")
	return err
}

func (o *OleWorksheet) DeleteColumns(col, n int) error {
	if col < 1 || n < 1 {
		return fmt.Errorf("column and count must be positive")
	}
	startName, err := excelize.ColumnNumberToName(col)
	if err != nil {
		return err
	}
	endName, err := excelize.ColumnNumberToName(col + n - 1)
	if err != nil {
		return err
	}
	columns := oleutil.MustGetProperty(o.worksheet, "Range", fmt.Sprintf("%s:%s", startName, endName)).ToIDispatch()
	defer columns.Release()
	entireColumns := oleutil.MustGetProperty(columns, "EntireColumn").ToIDispatch()
	defer entireColumns.Release()
	_, err = oleutil.CallMethod(entireColumns, "Delete")
	return err
}

func (o *OleWorksheet) MergeCells(rangeRef string) error {
	rangeObj := oleutil.MustGetProperty(o.worksheet, "Range", rangeRef).ToIDispatch()
	defer rangeObj.Release()
	_, err := oleutil.CallMethod(rangeObj, "Merge")
	return err
}

func (o *OleWorksheet) UnmergeCells(rangeRef string) error {
	rangeObj := oleutil.MustGetProperty(o.worksheet, "Range", rangeRef).ToIDispatch()
	defer rangeObj.Release()
	_, err := oleutil.CallMethod(rangeObj, "Unmerge")
	return err
}

func (o *OleWorksheet) GetMergedCells() ([]string, error) {
	return nil, ErrNotSupported
}

// SortRange uses the native Excel sort, so formulas and styles move with rows.
func (o *OleWorksheet) SortRange(opts SortOptions) (bool, error) {
	start, end, err := ParseA1Range(opts.Range)
	if err != nil {
		return false, err
	}
	keyColumn, err := parseColumnReference(opts.KeyColumn)
	if err != nil {
		return false, err
	}
	keyColumnName, err := excelize.ColumnNumberToName(keyColumn)
	if err != nil {
		return false, err
	}
	rangeObj := oleutil.MustGetProperty(o.worksheet, "Range", opts.Range).ToIDispatch()
	defer rangeObj.Release()
	keyRange := oleutil.MustGetProperty(o.worksheet, "Range", fmt.Sprintf("%s%d:%s%d", keyColumnName, start.Row, keyColumnName, end.Row)).ToIDispatch()
	defer keyRange.Release()

	order := int32(1) // xlAscending
	if !opts.Ascending {
		order = 2 // xlDescending
	}
	header := int32(2) // xlNo
	if opts.HasHeader {
		header = 1 // xlYes
	}
	matchCase := opts.CaseSensitive
	_, err = oleutil.CallMethod(
		rangeObj, "Sort",
		keyRange,
		order,
		nil, // Key2
		nil, // Type
		nil, // Order2
		nil, // Key3
		nil, // Order3
		header,
		nil, // OrderCustom
		matchCase,
		int32(1), // Orientation: xlTopToBottom
		int32(1), // SortMethod: xlPinYin
		int32(1), // DataOption1: xlSortNormal
		int32(1), // DataOption2
		int32(1), // DataOption3
	)
	if err != nil {
		return false, err
	}
	return false, nil
}

func (o *OleWorksheet) SetAutoFilter(rangeRef string, filters []FilterRule) error {
	if len(filters) == 0 {
		rangeObj := oleutil.MustGetProperty(o.worksheet, "Range", rangeRef).ToIDispatch()
		defer rangeObj.Release()
		_, err := oleutil.CallMethod(rangeObj, "AutoFilter")
		return err
	}
	start, _, err := ParseA1Range(rangeRef)
	if err != nil {
		return err
	}
	for _, filter := range filters {
		column, err := parseColumnReference(filter.Column)
		if err != nil {
			return err
		}
		criteria, err := parseFilterCriteria(filter.Expression)
		if err != nil {
			return err
		}
		rangeObj := oleutil.MustGetProperty(o.worksheet, "Range", rangeRef).ToIDispatch()
		_, err = oleutil.CallMethod(rangeObj, "AutoFilter", int32(column-start.Col+1), criteria)
		rangeObj.Release()
		if err != nil {
			return err
		}
	}
	return nil
}

func (o *OleWorksheet) ClearAutoFilter() error {
	_, err := oleutil.PutProperty(o.worksheet, "AutoFilterMode", false)
	return err
}

func (o *OleWorksheet) SetConditionalFormats(rangeRef string, rules []ConditionalFormatRule) error {
	rangeObj := oleutil.MustGetProperty(o.worksheet, "Range", rangeRef).ToIDispatch()
	defer rangeObj.Release()
	conditions := oleutil.MustGetProperty(rangeObj, "FormatConditions").ToIDispatch()
	defer conditions.Release()

	for _, rule := range rules {
		ruleType := int32(1) // xlCellValue
		operator := int32(0)
		formula1 := rule.Value
		formula2 := rule.Value2
		switch strings.ToLower(strings.TrimSpace(rule.Type)) {
		case "formula", "expression":
			ruleType = 2 // xlExpression
			formula1 = rule.Value
			if formula1 == "" {
				formula1 = rule.Criteria
			}
			formula1 = strings.TrimPrefix(strings.TrimSpace(formula1), "=")
			formula2 = ""
		case "", "cell", "cellis", "cellvalue":
			operator = oleConditionalOperator(rule.Criteria)
		default:
			return fmt.Errorf("conditional format type %q is not supported by the OLE backend", rule.Type)
		}

		variant, err := oleutil.CallMethod(conditions, "Add", ruleType, operator, formula1, formula2)
		if err != nil {
			return err
		}
		if variant == nil || variant.VT != ole.VT_DISPATCH {
			continue
		}
		condition := variant.ToIDispatch()
		if condition == nil {
			continue
		}
		if rule.FillColor != "" {
			color, colorErr := oleColorFromHex(rule.FillColor)
			if colorErr != nil {
				condition.Release()
				return colorErr
			}
			interior := oleutil.MustGetProperty(condition, "Interior").ToIDispatch()
			_, _ = oleutil.PutProperty(interior, "Color", color)
			interior.Release()
		}
		if rule.FontColor != "" || rule.Bold != nil {
			font := oleutil.MustGetProperty(condition, "Font").ToIDispatch()
			if rule.FontColor != "" {
				color, colorErr := oleColorFromHex(rule.FontColor)
				if colorErr != nil {
					font.Release()
					condition.Release()
					return colorErr
				}
				_, _ = oleutil.PutProperty(font, "Color", color)
			}
			if rule.Bold != nil {
				_, _ = oleutil.PutProperty(font, "Bold", *rule.Bold)
			}
			font.Release()
		}
		condition.Release()
	}
	return nil
}

func (o *OleWorksheet) GetConditionalFormats() (map[string][]ConditionalFormatRule, error) {
	return nil, ErrNotSupported
}

func (o *OleWorksheet) ClearConditionalFormats(rangeRef string) error {
	rangeObj := oleutil.MustGetProperty(o.worksheet, "Range", rangeRef).ToIDispatch()
	defer rangeObj.Release()
	conditions := oleutil.MustGetProperty(rangeObj, "FormatConditions").ToIDispatch()
	defer conditions.Release()
	_, err := oleutil.CallMethod(conditions, "Delete")
	return err
}

// oleConditionalOperator maps textual operators to the xlFormatConditionOperator
// enum used by FormatConditions.Add.
func oleConditionalOperator(criteria string) int32 {
	switch strings.ToLower(strings.TrimSpace(criteria)) {
	case "between":
		return 1
	case "not between", "notbetween":
		return 2
	case "=", "==", "equal", "eq":
		return 3
	case "<>", "!=", "notequal", "ne":
		return 4
	case ">", "greater", "gt":
		return 5
	case "<", "less", "lt":
		return 6
	case ">=", "greaterequal", "gte":
		return 7
	case "<=", "lessequal", "lte":
		return 8
	default:
		return 3
	}
}

// oleColorFromHex converts #RRGGBB or #AARRGGBB to the BGR integer used by
// Excel's Interior.Color and Font.Color properties.
func oleColorFromHex(value string) (int32, error) {
	hex := strings.TrimPrefix(strings.TrimSpace(value), "#")
	if len(hex) == 8 {
		hex = hex[2:]
	}
	if len(hex) != 6 {
		return 0, fmt.Errorf("invalid color %q, expected #RRGGBB", value)
	}
	rgb, err := strconv.ParseUint(hex, 16, 32)
	if err != nil {
		return 0, fmt.Errorf("invalid color %q: %w", value, err)
	}
	r := int32((rgb >> 16) & 0xFF)
	g := int32((rgb >> 8) & 0xFF)
	b := int32(rgb & 0xFF)
	return b<<16 | g<<8 | r, nil
}

// parseFilterCriteria converts expressions used by excelize ("x > 200") into
// the Criteria1 syntax accepted by Excel's Range.AutoFilter.
func parseFilterCriteria(expression string) (string, error) {
	expression = strings.TrimSpace(expression)
	if expression == "" {
		return "", fmt.Errorf("filter expression is empty")
	}
	lower := strings.ToLower(expression)
	if strings.Contains(lower, " and ") || strings.Contains(lower, " or ") {
		return "", fmt.Errorf("compound filter expressions are not supported by the OLE backend: %s", expression)
	}
	if strings.HasPrefix(lower, "x ") {
		expression = strings.TrimSpace(expression[2:])
	}
	operators := []string{">=", "<=", "<>", "!=", "=", ">", "<"}
	for _, operator := range operators {
		if !strings.HasPrefix(expression, operator) {
			continue
		}
		value := strings.TrimSpace(expression[len(operator):])
		if len(value) >= 2 && value[0] == '"' && value[len(value)-1] == '"' {
			value = value[1 : len(value)-1]
		}
		switch operator {
		case "=":
			return value, nil
		case "!=", "<>":
			return "<>" + value, nil
		default:
			return operator + value, nil
		}
	}
	if len(expression) >= 2 && expression[0] == '"' && expression[len(expression)-1] == '"' {
		return expression[1 : len(expression)-1], nil
	}
	return expression, nil
}
