package tools

import (
	"testing"
)

func TestCollectCellRefs(t *testing.T) {
	refs, err := collectCellRefs("A1:B2", []string{"B2", "D4", "A1:A2"}, 0)
	if err != nil {
		t.Fatal(err)
	}
	got := make([]string, len(refs))
	for i, ref := range refs {
		got[i] = ref.Name()
	}
	want := []string{"A1", "B1", "A2", "B2", "D4"}
	if len(got) != len(want) {
		t.Fatalf("got %v, want %v", got, want)
	}
	for i := range want {
		if got[i] != want[i] {
			t.Fatalf("got %v, want %v", got, want)
		}
	}
}

func TestCollectCellRefsRequiresTarget(t *testing.T) {
	if _, err := collectCellRefs("", nil, 0); err == nil {
		t.Fatal("expected an error when no range or cells are given")
	}
}

func TestCollectCellRefsLimit(t *testing.T) {
	if _, err := collectCellRefs("A1:A10", nil, 5); err == nil {
		t.Fatal("expected the cell limit to be enforced")
	}
}

func TestParseColumnIndex(t *testing.T) {
	tests := []struct {
		input   string
		want    int
		wantErr bool
	}{
		{input: "A", want: 1},
		{input: "C", want: 3},
		{input: "AB", want: 28},
		{input: "3", want: 3},
		{input: "$AB", want: 28},
		{input: "", wantErr: true},
		{input: "0", wantErr: true},
		{input: "hello", wantErr: true},
	}
	for _, tt := range tests {
		got, err := parseColumnIndex(tt.input)
		if tt.wantErr {
			if err == nil {
				t.Fatalf("input %q: expected error, got %d", tt.input, got)
			}
			continue
		}
		if err != nil {
			t.Fatalf("input %q: unexpected error: %v", tt.input, err)
		}
		if got != tt.want {
			t.Fatalf("input %q: got %d, want %d", tt.input, got, tt.want)
		}
	}
}

func TestColumnNumberToName(t *testing.T) {
	for number, want := range map[int]string{1: "A", 26: "Z", 27: "AA", 28: "AB"} {
		got, err := columnNumberToName(number)
		if err != nil {
			t.Fatal(err)
		}
		if got != want {
			t.Fatalf("column %d: got %q, want %q", number, got, want)
		}
	}
	if _, err := columnNumberToName(0); err == nil {
		t.Fatal("expected an error for column 0")
	}
}
