package excel

import (
	"fmt"
	"regexp"
	"strconv"
	"strings"
	"unicode"

	"github.com/xuri/excelize/v2"
)

// MaxFillCells is the maximum number of cells a single fill operation may target.
const MaxFillCells = 100000

const (
	maxColumnNumber = 16384
	maxRowNumber    = 1048576
)

// CellRef is a single cell coordinate (1-based column and row).
type CellRef struct {
	Col int `json:"col"`
	Row int `json:"row"`
}

// Name returns the A1 address of the cell.
func (c CellRef) Name() string {
	name, _ := excelize.CoordinatesToCellName(c.Col, c.Row)
	return name
}

// ParseCellList parses a comma separated list of A1 cells and ranges.
// Supported forms:
//
//	B1
//	B1:B100
//	B1, B3, B5
//	B1:B5, D1:D5, F1
//
// Ranges are expanded in row-major order and duplicates are removed while
// preserving the original order.
func ParseCellList(target string) ([]CellRef, error) {
	if strings.TrimSpace(target) == "" {
		return nil, fmt.Errorf("target range is empty")
	}
	var result []CellRef
	seen := make(map[CellRef]bool)
	for _, part := range strings.Split(target, ",") {
		part = strings.TrimSpace(part)
		if part == "" {
			continue
		}
		if strings.Contains(part, "!") {
			return nil, fmt.Errorf("target range must not contain a sheet name: %q", part)
		}
		start, end, err := parseA1Range(part)
		if err != nil {
			return nil, err
		}
		if start.Col > end.Col {
			start.Col, end.Col = end.Col, start.Col
		}
		if start.Row > end.Row {
			start.Row, end.Row = end.Row, start.Row
		}
		for row := start.Row; row <= end.Row; row++ {
			for col := start.Col; col <= end.Col; col++ {
				ref := CellRef{Col: col, Row: row}
				if seen[ref] {
					continue
				}
				seen[ref] = true
				result = append(result, ref)
				if len(result) > MaxFillCells {
					return nil, fmt.Errorf("target range expands to more than %d cells", MaxFillCells)
				}
			}
		}
	}
	if len(result) == 0 {
		return nil, fmt.Errorf("target range is empty")
	}
	return result, nil
}

// ParseA1Range parses a single A1 range like "A1" or "A1:C10".
func ParseA1Range(rangeRef string) (CellRef, CellRef, error) {
	return parseA1Range(rangeRef)
}

func parseA1Range(rangeRef string) (CellRef, CellRef, error) {
	parts := strings.Split(strings.TrimSpace(rangeRef), ":")
	if len(parts) > 2 {
		return CellRef{}, CellRef{}, fmt.Errorf("invalid range format: %s", rangeRef)
	}
	start, err := parseA1Cell(parts[0])
	if err != nil {
		return CellRef{}, CellRef{}, err
	}
	if len(parts) == 1 {
		return start, start, nil
	}
	end, err := parseA1Cell(parts[1])
	if err != nil {
		return CellRef{}, CellRef{}, err
	}
	return start, end, nil
}

func parseA1Cell(token string) (CellRef, error) {
	normalized := strings.ReplaceAll(strings.TrimSpace(token), "$", "")
	col, row, err := excelize.CellNameToCoordinates(normalized)
	if err != nil {
		return CellRef{}, fmt.Errorf("invalid cell reference %q: %w", token, err)
	}
	if col < 1 || col > maxColumnNumber || row < 1 || row > maxRowNumber {
		return CellRef{}, fmt.Errorf("cell reference out of range: %q", token)
	}
	return CellRef{Col: col, Row: row}, nil
}

// ConvertR1C1ToA1 converts R1C1 style references in a formula template to A1
// references relative to the anchor cell. String literals and quoted sheet
// names are left untouched.
func ConvertR1C1ToA1(formula string, anchorCell string) (string, error) {
	anchor, err := parseA1Cell(anchorCell)
	if err != nil {
		return "", err
	}
	var b strings.Builder
	i := 0
	for i < len(formula) {
		switch formula[i] {
		case '"':
			end := skipDoubleQuoted(formula, i)
			b.WriteString(formula[i:end])
			i = end
		case '\'':
			end := skipSingleQuoted(formula, i)
			b.WriteString(formula[i:end])
			i = end
		default:
			if (formula[i] == 'R' || formula[i] == 'r') && !isIdentPrev(formula, i) {
				if token, size, ok := parseR1C1Token(formula[i:], anchor); ok {
					next := i + size
					if next >= len(formula) || !isIdentChar(formula[next]) {
						b.WriteString(token)
						i = next
						continue
					}
				}
			}
			b.WriteByte(formula[i])
			i++
		}
	}
	return b.String(), nil
}

func parseR1C1Token(s string, anchor CellRef) (string, int, bool) {
	if len(s) < 2 {
		return "", 0, false
	}
	j := 1
	rowAbsolute, rowValue, rowOffset, ok := parseR1C1Component(s, &j)
	if !ok {
		return "", 0, false
	}
	if j >= len(s) || (s[j] != 'C' && s[j] != 'c') {
		return "", 0, false
	}
	j++
	colAbsolute, colValue, colOffset, ok := parseR1C1Component(s, &j)
	if !ok {
		return "", 0, false
	}
	row := rowValue
	if !rowAbsolute {
		row = anchor.Row + rowOffset
	}
	col := colValue
	if !colAbsolute {
		col = anchor.Col + colOffset
	}
	if row < 1 || row > maxRowNumber || col < 1 || col > maxColumnNumber {
		return "#REF!", j, true
	}
	columnName, err := excelize.ColumnNumberToName(col)
	if err != nil {
		return "#REF!", j, true
	}
	var b strings.Builder
	if colAbsolute {
		b.WriteByte('$')
	}
	b.WriteString(columnName)
	if rowAbsolute {
		b.WriteByte('$')
	}
	b.WriteString(strconv.Itoa(row))
	return b.String(), j, true
}

// parseR1C1Component parses an optional R1C1 row/column component. An empty
// component means "relative to the current cell" (offset 0).
func parseR1C1Component(s string, pos *int) (absolute bool, value int, offset int, ok bool) {
	if *pos >= len(s) {
		return false, 0, 0, true
	}
	switch {
	case s[*pos] == '[':
		end := strings.IndexByte(s[*pos:], ']')
		if end < 0 {
			return false, 0, 0, false
		}
		n, err := strconv.Atoi(s[*pos+1 : *pos+end])
		if err != nil {
			return false, 0, 0, false
		}
		*pos += end + 1
		return false, 0, n, true
	case s[*pos] >= '0' && s[*pos] <= '9':
		start := *pos
		for *pos < len(s) && s[*pos] >= '0' && s[*pos] <= '9' {
			*pos++
		}
		n, _ := strconv.Atoi(s[start:*pos])
		return true, n, 0, true
	default:
		return false, 0, 0, true
	}
}

var placeholderPattern = regexp.MustCompile(`(?i)\{(row|col|colnum|cell)\}`)

// ApplyFormulaTemplate expands {row}, {col}, {colNum} and {cell} placeholders
// for the anchor cell and returns a formula that starts with '='.
func ApplyFormulaTemplate(template string, anchorCell string) (string, error) {
	anchor, err := parseA1Cell(anchorCell)
	if err != nil {
		return "", err
	}
	columnName, err := excelize.ColumnNumberToName(anchor.Col)
	if err != nil {
		return "", err
	}
	cellName := anchor.Name()
	result := placeholderPattern.ReplaceAllStringFunc(template, func(match string) string {
		switch strings.ToLower(strings.Trim(match, "{}")) {
		case "row":
			return strconv.Itoa(anchor.Row)
		case "col":
			return columnName
		case "colnum":
			return strconv.Itoa(anchor.Col)
		default:
			return cellName
		}
	})
	if !strings.HasPrefix(strings.TrimSpace(result), "=") {
		result = "=" + result
	}
	return result, nil
}

var (
	cellRefPattern  = regexp.MustCompile(`^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})`)
	colRangePattern = regexp.MustCompile(`^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})`)
	rowRangePattern = regexp.MustCompile(`^(\$?)([1-9][0-9]{0,6}):(\$?)([1-9][0-9]{0,6})`)
)

// ShiftFormula shifts all relative A1 references in a formula by dRow and
// dCol, keeping absolute references (marked with $) fixed. This is the same
// operation Excel performs when a formula is copied to another cell.
func ShiftFormula(formula string, dRow int, dCol int) (string, error) {
	var b strings.Builder
	i := 0
	for i < len(formula) {
		switch formula[i] {
		case '"':
			end := skipDoubleQuoted(formula, i)
			b.WriteString(formula[i:end])
			i = end
		case '\'':
			end := skipSingleQuoted(formula, i)
			b.WriteString(formula[i:end])
			i = end
		default:
			if token, size, ok := shiftA1Token(formula, i, dRow, dCol); ok {
				b.WriteString(token)
				i += size
				continue
			}
			b.WriteByte(formula[i])
			i++
		}
	}
	return b.String(), nil
}

func shiftA1Token(formula string, i int, dRow int, dCol int) (string, int, bool) {
	rest := formula[i:]
	prev := byte(0)
	if i > 0 {
		prev = formula[i-1]
	}
	if prev != 0 && (isIdentChar(prev) || prev == '.' || prev == '$') {
		return "", 0, false
	}

	if m := cellRefPattern.FindStringSubmatch(rest); m != nil {
		size := len(m[0])
		next := byte(0)
		if i+size < len(formula) {
			next = formula[i+size]
		}
		// A trailing '!' means this is a sheet name, '(' a function name.
		if next != 0 && (isIdentChar(next) || next == '.' || next == '!' || next == '(' || next == '[') {
			return "", 0, false
		}
		col, err := excelize.ColumnNameToNumber(strings.ToUpper(m[2]))
		if err != nil || col < 1 || col > maxColumnNumber {
			return "", 0, false
		}
		row, err := strconv.Atoi(m[4])
		if err != nil || row < 1 || row > maxRowNumber {
			return "", 0, false
		}
		colAbsolute := m[1] == "$"
		rowAbsolute := m[3] == "$"
		if !colAbsolute {
			col += dCol
		}
		if !rowAbsolute {
			row += dRow
		}
		if col < 1 || col > maxColumnNumber || row < 1 || row > maxRowNumber {
			return "#REF!", size, true
		}
		columnName, err := excelize.ColumnNumberToName(col)
		if err != nil {
			return "#REF!", size, true
		}
		var b strings.Builder
		if colAbsolute {
			b.WriteByte('$')
		}
		b.WriteString(columnName)
		if rowAbsolute {
			b.WriteByte('$')
		}
		b.WriteString(strconv.Itoa(row))
		return b.String(), size, true
	}

	if m := colRangePattern.FindStringSubmatch(rest); m != nil {
		size := len(m[0])
		next := byte(0)
		if i+size < len(formula) {
			next = formula[i+size]
		}
		if next != 0 && (isIdentChar(next) || next == '.') {
			return "", 0, false
		}
		startCol, err := excelize.ColumnNameToNumber(strings.ToUpper(m[2]))
		if err != nil {
			return "", 0, false
		}
		endCol, err := excelize.ColumnNameToNumber(strings.ToUpper(m[4]))
		if err != nil {
			return "", 0, false
		}
		startAbsolute := m[1] == "$"
		endAbsolute := m[3] == "$"
		if !startAbsolute {
			startCol += dCol
		}
		if !endAbsolute {
			endCol += dCol
		}
		if startCol < 1 || startCol > maxColumnNumber || endCol < 1 || endCol > maxColumnNumber {
			return "#REF!", size, true
		}
		startName, _ := excelize.ColumnNumberToName(startCol)
		endName, _ := excelize.ColumnNumberToName(endCol)
		var b strings.Builder
		if startAbsolute {
			b.WriteByte('$')
		}
		b.WriteString(startName)
		b.WriteByte(':')
		if endAbsolute {
			b.WriteByte('$')
		}
		b.WriteString(endName)
		return b.String(), size, true
	}

	if m := rowRangePattern.FindStringSubmatch(rest); m != nil {
		size := len(m[0])
		next := byte(0)
		if i+size < len(formula) {
			next = formula[i+size]
		}
		if next != 0 && (isIdentChar(next) || next == '.') {
			return "", 0, false
		}
		startRow, _ := strconv.Atoi(m[2])
		endRow, _ := strconv.Atoi(m[4])
		startAbsolute := m[1] == "$"
		endAbsolute := m[3] == "$"
		if !startAbsolute {
			startRow += dRow
		}
		if !endAbsolute {
			endRow += dRow
		}
		if startRow < 1 || startRow > maxRowNumber || endRow < 1 || endRow > maxRowNumber {
			return "#REF!", size, true
		}
		var b strings.Builder
		if startAbsolute {
			b.WriteByte('$')
		}
		b.WriteString(strconv.Itoa(startRow))
		b.WriteByte(':')
		if endAbsolute {
			b.WriteByte('$')
		}
		b.WriteString(strconv.Itoa(endRow))
		return b.String(), size, true
	}

	return "", 0, false
}

// SheetReference describes a place where a sheet name is used.
type SheetReference struct {
	Kind    string `json:"kind"`
	Sheet   string `json:"sheet,omitempty"`
	Cell    string `json:"cell,omitempty"`
	Range   string `json:"range,omitempty"`
	Name    string `json:"name,omitempty"`
	Formula string `json:"formula,omitempty"`
}

type sheetTokenSpan struct {
	start    int
	end      int
	token    string
	external bool
}

// RewriteSheetReferences replaces references to oldName with newName inside a
// formula. Strings, external workbook references and quoted sheet names are
// handled. When newName is "#REF!", a deleted-sheet reference is produced.
func RewriteSheetReferences(formula string, oldName string, newName string) (string, bool) {
	spans := findSheetTokenSpans(formula)
	if len(spans) == 0 {
		return formula, false
	}
	var b strings.Builder
	last := 0
	changed := false
	for _, span := range spans {
		b.WriteString(formula[last:span.start])
		if !span.external {
			if token, ok := rewriteSheetToken(span.token, oldName, newName); ok {
				changed = true
				if newName == "#REF!" {
					b.WriteString("#REF!")
				} else {
					b.WriteString(quoteSheetName(token))
					b.WriteByte('!')
				}
				last = span.end
				continue
			}
		}
		b.WriteString(formula[span.start:span.end])
		last = span.end
	}
	b.WriteString(formula[last:])
	return b.String(), changed
}

// FormulaReferencesSheet reports whether a formula or defined name refers to
// the given sheet.
func FormulaReferencesSheet(formula string, sheetName string) bool {
	for _, span := range findSheetTokenSpans(formula) {
		if span.external {
			continue
		}
		if sheetTokenMatches(span.token, sheetName) {
			return true
		}
	}
	return false
}

func findSheetTokenSpans(formula string) []sheetTokenSpan {
	var spans []sheetTokenSpan
	i := 0
	for i < len(formula) {
		switch formula[i] {
		case '"':
			i = skipDoubleQuoted(formula, i)
			continue
		case '\'':
			end := skipSingleQuoted(formula, i)
			if end > i+1 && formula[end-1] == '\'' && end < len(formula) && formula[end] == '!' {
				inner := strings.ReplaceAll(formula[i+1:end-1], "''", "'")
				spans = append(spans, sheetTokenSpan{
					start:    i,
					end:      end + 1,
					token:    inner,
					external: strings.Contains(inner, "]"),
				})
				i = end + 1
				continue
			}
			i = end
			continue
		}
		if isSheetTokenStart(formula[i]) {
			j := i
			for j < len(formula) && (isSheetTokenChar(formula[j]) || formula[j] == ':') {
				j++
			}
			if j < len(formula) && formula[j] == '!' {
				external := i > 0 && formula[i-1] == ']'
				spans = append(spans, sheetTokenSpan{
					start:    i,
					end:      j + 1,
					token:    formula[i:j],
					external: external,
				})
				i = j + 1
				continue
			}
		}
		i++
	}
	return spans
}

func rewriteSheetToken(token string, oldName string, newName string) (string, bool) {
	parts := strings.Split(token, ":")
	changed := false
	for i, part := range parts {
		if strings.EqualFold(part, oldName) {
			parts[i] = newName
			changed = true
		}
	}
	if !changed {
		return token, false
	}
	if newName == "#REF!" {
		return "#REF!", true
	}
	return strings.Join(parts, ":"), true
}

func sheetTokenMatches(token string, sheetName string) bool {
	for _, part := range strings.Split(token, ":") {
		if strings.EqualFold(part, sheetName) {
			return true
		}
	}
	return false
}

func quoteSheetName(name string) string {
	return "'" + strings.ReplaceAll(name, "'", "''") + "'"
}

func skipDoubleQuoted(s string, start int) int {
	i := start + 1
	for i < len(s) {
		if s[i] == '"' {
			if i+1 < len(s) && s[i+1] == '"' {
				i += 2
				continue
			}
			return i + 1
		}
		i++
	}
	return len(s)
}

func skipSingleQuoted(s string, start int) int {
	i := start + 1
	for i < len(s) {
		if s[i] == '\'' {
			if i+1 < len(s) && s[i+1] == '\'' {
				i += 2
				continue
			}
			return i + 1
		}
		i++
	}
	return len(s)
}

func isIdentChar(c byte) bool {
	return c == '_' || c == '.' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9')
}

func isIdentPrev(s string, i int) bool {
	if i == 0 {
		return false
	}
	prev := s[i-1]
	return isIdentChar(prev) || prev == '$'
}

func isSheetTokenStart(c byte) bool {
	r := rune(c)
	return c == '_' || c == '.' || unicode.IsLetter(r)
}

func isSheetTokenChar(c byte) bool {
	r := rune(c)
	return c == '_' || c == '.' || unicode.IsLetter(r) || unicode.IsDigit(r)
}
