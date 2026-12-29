package excel

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"sync"

	"github.com/xuri/excelize/v2"
)

// ErrNotSupported is returned by a backend for operations it cannot perform.
var ErrNotSupported = errors.New("operation is not supported by this backend")

// DeleteSheetMode controls how excel_delete_sheet treats existing references.
type DeleteSheetMode string

const (
	// DeleteSheetModeError refuses to delete a referenced sheet.
	DeleteSheetModeError DeleteSheetMode = "error"
	// DeleteSheetModeRef rewrites references to #REF! before deleting.
	DeleteSheetModeRef DeleteSheetMode = "ref"
	// DeleteSheetModeForce deletes the sheet without touching references.
	DeleteSheetModeForce DeleteSheetMode = "force"
)

// SortOptions describes a range sort request.
type SortOptions struct {
	Range         string
	KeyColumn     string
	Ascending     bool
	HasHeader     bool
	CaseSensitive bool
}

// FilterRule is a single AutoFilter column condition.
type FilterRule struct {
	Column     string `json:"column"`
	Expression string `json:"expression"`
}

// ConditionalFormatRule is a backend independent conditional formatting rule.
type ConditionalFormatRule struct {
	Type      string `json:"type"`
	Criteria  string `json:"criteria,omitempty"`
	Value     string `json:"value,omitempty"`
	Value2    string `json:"value2,omitempty"`
	FillColor string `json:"fillColor,omitempty"`
	FontColor string `json:"fontColor,omitempty"`
	Bold      *bool  `json:"bold,omitempty"`
}

type Excel interface {
	// GetBackendName returns the backend used to manipulate the Excel file.
	GetBackendName() string
	// GetSheets returns a list of all worksheets in the Excel file.
	GetSheets() ([]Worksheet, error)
	// FindSheet finds a sheet by its name and returns a Worksheet.
	FindSheet(sheetName string) (Worksheet, error)
	// CreateNewSheet creates a new sheet with the specified name.
	CreateNewSheet(sheetName string) error
	// CopySheet copies a sheet from one to another.
	CopySheet(srcSheetName, destSheetName string) error
	// RenameSheet renames a sheet. Backends that do not update references
	// natively rewrite them and return the number of rewritten locations.
	RenameSheet(oldName, newName string) (rewritten int, warnings []string, err error)
	// DeleteSheet deletes a sheet according to mode. It returns the references
	// that were found before deleting.
	DeleteSheet(sheetName string, mode DeleteSheetMode) ([]SheetReference, error)
	// FindSheetReferences lists known places that refer to sheetName.
	// The second return value reports whether the scan was truncated.
	FindSheetReferences(sheetName string) ([]SheetReference, bool, error)
	// Save saves the Excel file.
	Save() error
}

type Worksheet interface {
	// Release releases the worksheet resources.
	Release()
	// Name returns the name of the worksheet.
	Name() (string, error)
	// GetTable returns a tables in this worksheet.
	GetTables() ([]Table, error)
	// GetPivotTable returns a pivot tables in this worksheet.
	GetPivotTables() ([]PivotTable, error)
	// SetValue sets a value in the specified cell.
	SetValue(cell string, value any) error
	// SetFormula sets a formula in the specified cell.
	SetFormula(cell string, formula string) error
	// GetValue gets the value from the specified cell.
	GetValue(cell string) (string, error)
	// GetFormula gets the formula from the specified cell.
	GetFormula(cell string) (string, error)
	// GetDimention gets the dimension of the worksheet.
	GetDimention() (string, error)
	// GetPagingStrategy returns the paging strategy for the worksheet.
	// The pageSize parameter is used to determine the max size of each page.
	GetPagingStrategy(pageSize int) (PagingStrategy, error)
	// CapturePicture returns base64 encoded image data of the specified range.
	CapturePicture(captureRange string) (string, error)
	// AddTable adds a table to this worksheet.
	AddTable(tableRange, tableName string) error
	// GetCellStyle gets style information for the specified cell.
	GetCellStyle(cell string) (*CellStyle, error)
	// SetCellStyle sets style for the specified cell.
	SetCellStyle(cell string, style *CellStyle) error
	// GetCellType returns the type of the cell value (string, number, bool,
	// error, formula, date, ...).
	GetCellType(cell string) (string, error)
	// Calculate evaluates the formula in the cell and returns its value.
	Calculate(cell string) (string, error)
	// InsertRows inserts n rows before the given 1-based row.
	InsertRows(row, n int) error
	// InsertColumns inserts n columns before the given 1-based column.
	InsertColumns(col, n int) error
	// DeleteRows deletes n rows starting at the given 1-based row.
	DeleteRows(row, n int) error
	// DeleteColumns deletes n columns starting at the given 1-based column.
	DeleteColumns(col, n int) error
	// MergeCells merges the given range.
	MergeCells(rangeRef string) error
	// UnmergeCells unmerges the given range.
	UnmergeCells(rangeRef string) error
	// GetMergedCells returns merged ranges in A1 notation.
	GetMergedCells() ([]string, error)
	// SortRange sorts a range by KeyColumn. Backends that can only sort
	// values report valuesOnly = true.
	SortRange(opts SortOptions) (valuesOnly bool, err error)
	// SetAutoFilter adds an AutoFilter to the range.
	SetAutoFilter(rangeRef string, filters []FilterRule) error
	// ClearAutoFilter removes the AutoFilter of the worksheet.
	ClearAutoFilter() error
	// SetConditionalFormats applies conditional formatting rules to a range.
	SetConditionalFormats(rangeRef string, rules []ConditionalFormatRule) error
	// GetConditionalFormats returns the conditional formats of the worksheet.
	GetConditionalFormats() (map[string][]ConditionalFormatRule, error)
	// ClearConditionalFormats removes conditional formats from a range.
	ClearConditionalFormats(rangeRef string) error
}

type Table struct {
	Name  string
	Range string
}

type PivotTable struct {
	Name  string
	Range string
}

type CellStyle struct {
	Border        []Border   `yaml:"border,omitempty"`
	Font          *FontStyle `yaml:"font,omitempty"`
	Fill          *FillStyle `yaml:"fill,omitempty"`
	NumFmt        *string    `yaml:"numFmt,omitempty"`
	DecimalPlaces *int       `yaml:"decimalPlaces,omitempty"`
}

type Border struct {
	Type  BorderType  `yaml:"type"`
	Style BorderStyle `yaml:"style,omitempty"`
	Color string      `yaml:"color,omitempty"`
}

type FontStyle struct {
	Bold      *bool          `yaml:"bold,omitempty"`
	Italic    *bool          `yaml:"italic,omitempty"`
	Underline *FontUnderline `yaml:"underline,omitempty"`
	Size      *int           `yaml:"size,omitempty"`
	Strike    *bool          `yaml:"strike,omitempty"`
	Color     *string        `yaml:"color,omitempty"`
	VertAlign *FontVertAlign `yaml:"vertAlign,omitempty"`
}

type FillStyle struct {
	Type    FillType     `yaml:"type,omitempty"`
	Pattern FillPattern  `yaml:"pattern,omitempty"`
	Color   []string     `yaml:"color,omitempty"`
	Shading *FillShading `yaml:"shading,omitempty"`
}

// OpenFile opens an Excel file and returns an Excel interface.
//
// Operations on the same file are serialized with a per-file mutex so a gateway
// can safely run tool calls concurrently. The mutex is released by the returned
// release function.
//
// The backend is selected with the EXCEL_MCP_BACKEND environment variable:
//   - "excelize": always use the pure Go backend (no Excel installation needed)
//   - "ole": only use the live Excel instance (fails if the file is not open)
//   - "auto" or empty: try OLE first, fall back to excelize
func OpenFile(absoluteFilePath string) (Excel, func(), error) {
	unlock := lockFile(absoluteFilePath)
	workbook, release, err := openFileUnlocked(absoluteFilePath)
	if err != nil {
		unlock()
		return nil, func() {}, err
	}
	return workbook, func() {
		release()
		unlock()
	}, nil
}

func openFileUnlocked(absoluteFilePath string) (Excel, func(), error) {
	switch strings.ToLower(strings.TrimSpace(os.Getenv("EXCEL_MCP_BACKEND"))) {
	case "excelize":
		return openExcelizeFile(absoluteFilePath)
	case "ole":
		ole, releaseFn, err := NewExcelOle(absoluteFilePath)
		if err != nil {
			return nil, func() {}, fmt.Errorf("failed to open workbook through OLE: %w", err)
		}
		return ole, releaseFn, nil
	default:
		// First try the live Excel instance.
		if ole, releaseFn, err := NewExcelOle(absoluteFilePath); err == nil {
			return ole, releaseFn, nil
		}
		return openExcelizeFile(absoluteFilePath)
	}
}

var fileLocks sync.Map

// lockFile serializes access to one workbook path. Keys are normalized so
// differently-cased Windows paths map to the same lock.
func lockFile(path string) func() {
	key := strings.ToLower(filepath.Clean(path))
	value, _ := fileLocks.LoadOrStore(key, &sync.Mutex{})
	mutex := value.(*sync.Mutex)
	mutex.Lock()
	return mutex.Unlock
}

func openExcelizeFile(absoluteFilePath string) (Excel, func(), error) {
	workbook, err := excelize.OpenFile(absoluteFilePath)
	if err != nil {
		return nil, func() {}, err
	}
	excelize := NewExcelizeExcel(workbook)
	return excelize, func() {
		workbook.Close()
	}, nil
}

// CreateWorkbook creates a new xlsx workbook with a single worksheet.
func CreateWorkbook(absoluteFilePath string, sheetName string, overwrite bool) (Excel, func(), error) {
	unlock := lockFile(absoluteFilePath)
	workbook, release, err := createWorkbookUnlocked(absoluteFilePath, sheetName, overwrite)
	if err != nil {
		unlock()
		return nil, func() {}, err
	}
	return workbook, func() {
		release()
		unlock()
	}, nil
}

func createWorkbookUnlocked(absoluteFilePath string, sheetName string, overwrite bool) (Excel, func(), error) {
	if !overwrite {
		if _, err := os.Stat(absoluteFilePath); err == nil {
			return nil, func() {}, fmt.Errorf("file already exists: %s", absoluteFilePath)
		}
	}
	if dir := filepath.Dir(absoluteFilePath); dir != "" {
		if err := os.MkdirAll(dir, 0o755); err != nil {
			return nil, func() {}, err
		}
	}
	workbook := excelize.NewFile()
	workbook.Path = absoluteFilePath
	if sheetName != "" && sheetName != "Sheet1" {
		if err := workbook.SetSheetName("Sheet1", sheetName); err != nil {
			workbook.Close()
			return nil, func() {}, err
		}
	}
	excelizeExcel := NewExcelizeExcel(workbook)
	if err := excelizeExcel.Save(); err != nil {
		workbook.Close()
		return nil, func() {}, err
	}
	return excelizeExcel, func() {
		workbook.Close()
	}, nil
}

// BorderType represents border direction
type BorderType string

const (
	BorderTypeLeft         BorderType = "left"
	BorderTypeRight        BorderType = "right"
	BorderTypeTop          BorderType = "top"
	BorderTypeBottom       BorderType = "bottom"
	BorderTypeDiagonalDown BorderType = "diagonalDown"
	BorderTypeDiagonalUp   BorderType = "diagonalUp"
)

func (b BorderType) String() string {
	return string(b)
}

func (b BorderType) MarshalText() ([]byte, error) {
	return []byte(b.String()), nil
}

func BorderTypeValues() []BorderType {
	return []BorderType{
		BorderTypeLeft,
		BorderTypeRight,
		BorderTypeTop,
		BorderTypeBottom,
		BorderTypeDiagonalDown,
		BorderTypeDiagonalUp,
	}
}

// BorderStyle represents border style constants
type BorderStyle string

const (
	BorderStyleNone             BorderStyle = "none"
	BorderStyleContinuous       BorderStyle = "continuous"
	BorderStyleDash             BorderStyle = "dash"
	BorderStyleDot              BorderStyle = "dot"
	BorderStyleDouble           BorderStyle = "double"
	BorderStyleDashDot          BorderStyle = "dashDot"
	BorderStyleDashDotDot       BorderStyle = "dashDotDot"
	BorderStyleSlantDashDot     BorderStyle = "slantDashDot"
	BorderStyleMediumDashDot    BorderStyle = "mediumDashDot"
	BorderStyleMediumDashDotDot BorderStyle = "mediumDashDotDot"
)

func (b BorderStyle) String() string {
	return string(b)
}

func (b BorderStyle) MarshalText() ([]byte, error) {
	return []byte(b.String()), nil
}

func BorderStyleValues() []BorderStyle {
	return []BorderStyle{
		BorderStyleNone,
		BorderStyleContinuous,
		BorderStyleDash,
		BorderStyleDot,
		BorderStyleDouble,
		BorderStyleDashDot,
		BorderStyleDashDotDot,
		BorderStyleSlantDashDot,
		BorderStyleMediumDashDot,
		BorderStyleMediumDashDotDot,
	}
}

// FontUnderline represents underline styles for font
type FontUnderline string

const (
	FontUnderlineNone             FontUnderline = "none"
	FontUnderlineSingle           FontUnderline = "single"
	FontUnderlineDouble           FontUnderline = "double"
	FontUnderlineSingleAccounting FontUnderline = "singleAccounting"
	FontUnderlineDoubleAccounting FontUnderline = "doubleAccounting"
)

func (f FontUnderline) String() string {
	return string(f)
}
func (f FontUnderline) MarshalText() ([]byte, error) {
	return []byte(f.String()), nil
}

func FontUnderlineValues() []FontUnderline {
	return []FontUnderline{
		FontUnderlineNone,
		FontUnderlineSingle,
		FontUnderlineDouble,
		FontUnderlineSingleAccounting,
		FontUnderlineDoubleAccounting,
	}
}

// FontVertAlign represents vertical alignment options for font styles
type FontVertAlign string

const (
	FontVertAlignBaseline    FontVertAlign = "baseline"
	FontVertAlignSuperscript FontVertAlign = "superscript"
	FontVertAlignSubscript   FontVertAlign = "subscript"
)

func (v FontVertAlign) String() string {
	return string(v)
}

func (v FontVertAlign) MarshalText() ([]byte, error) {
	return []byte(v.String()), nil
}

func FontVertAlignValues() []FontVertAlign {
	return []FontVertAlign{
		FontVertAlignBaseline,
		FontVertAlignSuperscript,
		FontVertAlignSubscript,
	}
}

// FillType represents fill types for cell styles
type FillType string

const (
	FillTypeGradient FillType = "gradient"
	FillTypePattern  FillType = "pattern"
)

func (f FillType) String() string {
	return string(f)
}

func (f FillType) MarshalText() ([]byte, error) {
	return []byte(f.String()), nil
}

func FillTypeValues() []FillType {
	return []FillType{
		FillTypeGradient,
		FillTypePattern,
	}
}

// FillPattern represents fill pattern constants
type FillPattern string

const (
	FillPatternNone            FillPattern = "none"
	FillPatternSolid           FillPattern = "solid"
	FillPatternMediumGray      FillPattern = "mediumGray"
	FillPatternDarkGray        FillPattern = "darkGray"
	FillPatternLightGray       FillPattern = "lightGray"
	FillPatternDarkHorizontal  FillPattern = "darkHorizontal"
	FillPatternDarkVertical    FillPattern = "darkVertical"
	FillPatternDarkDown        FillPattern = "darkDown"
	FillPatternDarkUp          FillPattern = "darkUp"
	FillPatternDarkGrid        FillPattern = "darkGrid"
	FillPatternDarkTrellis     FillPattern = "darkTrellis"
	FillPatternLightHorizontal FillPattern = "lightHorizontal"
	FillPatternLightVertical   FillPattern = "lightVertical"
	FillPatternLightDown       FillPattern = "lightDown"
	FillPatternLightUp         FillPattern = "lightUp"
	FillPatternLightGrid       FillPattern = "lightGrid"
	FillPatternLightTrellis    FillPattern = "lightTrellis"
	FillPatternGray125         FillPattern = "gray125"
	FillPatternGray0625        FillPattern = "gray0625"
)

func (f FillPattern) String() string {
	return string(f)
}

func (f FillPattern) MarshalText() ([]byte, error) {
	return []byte(f.String()), nil
}

func FillPatternValues() []FillPattern {
	return []FillPattern{
		FillPatternNone,
		FillPatternSolid,
		FillPatternMediumGray,
		FillPatternDarkGray,
		FillPatternLightGray,
		FillPatternDarkHorizontal,
		FillPatternDarkVertical,
		FillPatternDarkDown,
		FillPatternDarkUp,
		FillPatternDarkGrid,
		FillPatternDarkTrellis,
		FillPatternLightHorizontal,
		FillPatternLightVertical,
		FillPatternLightDown,
		FillPatternLightUp,
		FillPatternLightGrid,
		FillPatternLightTrellis,
		FillPatternGray125,
		FillPatternGray0625,
	}
}

// FillShading represents fill shading constants
type FillShading string

const (
	FillShadingHorizontal   FillShading = "horizontal"
	FillShadingVertical     FillShading = "vertical"
	FillShadingDiagonalDown FillShading = "diagonalDown"
	FillShadingDiagonalUp   FillShading = "diagonalUp"
	FillShadingFromCenter   FillShading = "fromCenter"
	FillShadingFromCorner   FillShading = "fromCorner"
)

func (f FillShading) String() string {
	return string(f)
}

func (f FillShading) MarshalText() ([]byte, error) {
	return []byte(f.String()), nil
}

func FillShadingValues() []FillShading {
	return []FillShading{
		FillShadingHorizontal,
		FillShadingVertical,
		FillShadingDiagonalDown,
		FillShadingDiagonalUp,
		FillShadingFromCenter,
		FillShadingFromCorner,
	}
}
