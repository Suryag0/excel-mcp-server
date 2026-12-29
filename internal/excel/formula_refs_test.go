package excel

import (
	"reflect"
	"testing"
)

func TestParseCellList(t *testing.T) {
	tests := []struct {
		name    string
		input   string
		want    []string
		wantErr bool
	}{
		{name: "single cell", input: "B1", want: []string{"B1"}},
		{name: "range", input: "B1:B3", want: []string{"B1", "B2", "B3"}},
		{name: "non contiguous", input: "B1, B3, B5", want: []string{"B1", "B3", "B5"}},
		{name: "mixed", input: "A1:B2, D4", want: []string{"A1", "B1", "A2", "B2", "D4"}},
		{name: "dedupe", input: "B1, B1:B2", want: []string{"B1", "B2"}},
		{name: "absolute", input: "$B$1:$B$3", want: []string{"B1", "B2", "B3"}},
		{name: "reverse range normalized", input: "B3:B1", want: []string{"B1", "B2", "B3"}},
		{name: "empty", input: "", wantErr: true},
		{name: "sheet qualified", input: "Sheet1!A1", wantErr: true},
		{name: "invalid", input: "hello", wantErr: true},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got, err := ParseCellList(tt.input)
			if tt.wantErr {
				if err == nil {
					t.Fatalf("expected error, got %v", got)
				}
				return
			}
			if err != nil {
				t.Fatalf("unexpected error: %v", err)
			}
			names := make([]string, len(got))
			for i, ref := range got {
				names[i] = ref.Name()
			}
			if !reflect.DeepEqual(names, tt.want) {
				t.Fatalf("got %v, want %v", names, tt.want)
			}
		})
	}
}

func TestConvertR1C1ToA1(t *testing.T) {
	tests := []struct {
		name   string
		anchor string
		input  string
		want   string
	}{
		{
			name:   "vlookup template at B1",
			anchor: "B1",
			input:  "=VLOOKUP(RC[3],R2C1:R10C3,2,FALSE)",
			want:   "=VLOOKUP(E1,$A$2:$C$10,2,FALSE)",
		},
		{
			name:   "vlookup template at B3",
			anchor: "B3",
			input:  "=VLOOKUP(RC[3],R2C1:R10C3,2,FALSE)",
			want:   "=VLOOKUP(E3,$A$2:$C$10,2,FALSE)",
		},
		{
			name:   "current cell RC",
			anchor: "C3",
			input:  "=RC",
			want:   "=C3",
		},
		{
			name:   "relative previous column",
			anchor: "B2",
			input:  "=RC[-1]",
			want:   "=A2",
		},
		{
			name:   "absolute both",
			anchor: "D5",
			input:  "=R1C1",
			want:   "=$A$1",
		},
		{
			name:   "row absolute column relative",
			anchor: "D5",
			input:  "=R1C",
			want:   "=D$1",
		},
		{
			name:   "column absolute row relative",
			anchor: "D5",
			input:  "=RC1",
			want:   "=$A5",
		},
		{
			name:   "range of relative refs",
			anchor: "C1",
			input:  "=SUM(RC[-2]:RC[-1])",
			want:   "=SUM(A1:B1)",
		},
		{
			name:   "function name untouched",
			anchor: "B1",
			input:  "=ROUND(RC[-1],2)",
			want:   "=ROUND(A1,2)",
		},
		{
			name:   "string literal untouched",
			anchor: "B1",
			input:  `=IF(A1="R1C1",1,0)`,
			want:   `=IF(A1="R1C1",1,0)`,
		},
		{
			name:   "quoted sheet untouched",
			anchor: "B1",
			input:  "='R1C1'!A1",
			want:   "='R1C1'!A1",
		},
		{
			name:   "out of bounds becomes ref error",
			anchor: "B1",
			input:  "=RC[-5]",
			want:   "=#REF!",
		},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got, err := ConvertR1C1ToA1(tt.input, tt.anchor)
			if err != nil {
				t.Fatalf("unexpected error: %v", err)
			}
			if got != tt.want {
				t.Fatalf("got %q, want %q", got, tt.want)
			}
		})
	}
}

func TestApplyFormulaTemplate(t *testing.T) {
	tests := []struct {
		anchor string
		input  string
		want   string
	}{
		{"B19", "=VLOOKUP(E{row},$A$2:$C$10,2,FALSE)", "=VLOOKUP(E19,$A$2:$C$10,2,FALSE)"},
		{"C5", "={col}1", "=C1"},
		{"C5", "=INDIRECT(\"{col}1\")*A{row}", "=INDIRECT(\"C1\")*A5"},
		{"C5", "={cell}", "=C5"},
		{"C5", "={colNum}+{row}", "=3+5"},
		{"B2", "A1*2", "=A1*2"},
	}
	for _, tt := range tests {
		got, err := ApplyFormulaTemplate(tt.input, tt.anchor)
		if err != nil {
			t.Fatalf("unexpected error for %q: %v", tt.input, err)
		}
		if got != tt.want {
			t.Fatalf("anchor %s input %q: got %q, want %q", tt.anchor, tt.input, got, tt.want)
		}
	}
}

func TestShiftFormula(t *testing.T) {
	tests := []struct {
		name string
		in   string
		dRow int
		dCol int
		want string
	}{
		{
			name: "relative refs shift",
			in:   "=VLOOKUP(E1,$A$2:$C$10,2,FALSE)",
			dRow: 1,
			want: "=VLOOKUP(E2,$A$2:$C$10,2,FALSE)",
		},
		{
			name: "row absolute preserved",
			in:   "=E$1+$E1+$E$1+E1",
			dRow: 1,
			want: "=E$1+$E2+$E$1+E2",
		},
		{
			name: "shift both axes",
			in:   "=SUM(A1:B2)",
			dRow: 1,
			dCol: 1,
			want: "=SUM(B2:C3)",
		},
		{
			name: "string literal untouched",
			in:   `=IF(A1="A1",A1,0)`,
			dRow: 1,
			want: `=IF(A2="A1",A2,0)`,
		},
		{
			name: "quoted sheet name untouched",
			in:   "='My Sheet'!A1",
			dRow: 1,
			want: "='My Sheet'!A2",
		},
		{
			name: "external reference cell part shifts",
			in:   "='[Book.xlsx]Sales'!A1",
			dRow: 1,
			want: "='[Book.xlsx]Sales'!A2",
		},
		{
			name: "function name with digits untouched",
			in:   "=LOG10(A1)",
			dRow: 1,
			want: "=LOG10(A2)",
		},
		{
			name: "sheet name that looks like a cell",
			in:   "=Q1!A1",
			dRow: 1,
			want: "=Q1!A2",
		},
		{
			name: "full column range",
			in:   "=SUM(A:A)",
			dCol: 1,
			want: "=SUM(B:B)",
		},
		{
			name: "full row range",
			in:   "=SUM(1:1)",
			dRow: 1,
			want: "=SUM(2:2)",
		},
		{
			name: "out of bounds",
			in:   "=A1",
			dRow: -1,
			want: "=#REF!",
		},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got, err := ShiftFormula(tt.in, tt.dRow, tt.dCol)
			if err != nil {
				t.Fatalf("unexpected error: %v", err)
			}
			if got != tt.want {
				t.Fatalf("got %q, want %q", got, tt.want)
			}
		})
	}
}

func TestRewriteSheetReferences(t *testing.T) {
	tests := []struct {
		name    string
		in      string
		oldName string
		newName string
		want    string
		changed bool
	}{
		{"plain", "=SUM(Sales!A1:A10)", "Sales", "Revenue", "=SUM('Revenue'!A1:A10)", true},
		{"quoted", "='Sales'!A1", "Sales", "Revenue", "='Revenue'!A1", true},
		{"case insensitive", "=sales!A1", "Sales", "Revenue", "='Revenue'!A1", true},
		{"three d", "=SUM(Sales:Sheet3!A1)", "Sales", "Revenue", "=SUM('Revenue:Sheet3'!A1)", true},
		{"quoted three d", "=SUM('Sales:Sheet 3'!A1)", "Sales", "Revenue", "=SUM('Revenue:Sheet 3'!A1)", true},
		{"string literal", `="Sales!A1"`, "Sales", "Revenue", `="Sales!A1"`, false},
		{"external quoted", "='[Book.xlsx]Sales'!A1", "Sales", "Revenue", "='[Book.xlsx]Sales'!A1", false},
		{"external bare", "=[Book.xlsx]Sales!A1", "Sales", "Revenue", "=[Book.xlsx]Sales!A1", false},
		{"defined name", "=SalesTotal", "Sales", "Revenue", "=SalesTotal", false},
		{"apostrophe in name", "='O''Brien'!A1", "O'Brien", "Smith", "='Smith'!A1", true},
		{"delete ref", "=SUM(Sales!A1:A10)", "Sales", "#REF!", "=SUM(#REF!A1:A10)", true},
		{"quoted delete ref", "='Sales'!A1", "Sales", "#REF!", "=#REF!A1", true},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got, changed := RewriteSheetReferences(tt.in, tt.oldName, tt.newName)
			if got != tt.want || changed != tt.changed {
				t.Fatalf("got (%q, %v), want (%q, %v)", got, changed, tt.want, tt.changed)
			}
		})
	}
}

func TestFormulaReferencesSheet(t *testing.T) {
	tests := []struct {
		formula string
		sheet   string
		want    bool
	}{
		{"=SUM(Sales!A1:A10)", "Sales", true},
		{"=SUM(sales!A1)", "Sales", true},
		{"='My Sales'!A1", "My Sales", true},
		{"=SUM(Sales:Sheet3!A1)", "Sheet3", true},
		{"=SUM(Other!A1)", "Sales", false},
		{`="Sales!A1"`, "Sales", false},
		{"='[Book.xlsx]Sales'!A1", "Sales", false},
		{"=SalesTotal", "Sales", false},
	}
	for _, tt := range tests {
		if got := FormulaReferencesSheet(tt.formula, tt.sheet); got != tt.want {
			t.Fatalf("formula %q sheet %q: got %v, want %v", tt.formula, tt.sheet, got, tt.want)
		}
	}
}
