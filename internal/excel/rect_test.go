package excel

import (
	"reflect"
	"testing"
)

func TestParseRect(t *testing.T) {
	cases := []struct {
		in   string
		want Rect
	}{
		{"A1", Rect{1, 1, 1, 1}},
		{"b2:d10", Rect{2, 2, 4, 10}},
		{"$A$1:$C$3", Rect{1, 1, 3, 3}},
		{"D10:B2", Rect{2, 2, 4, 10}}, // corners in any order
		{"XFD1048576", Rect{MaxCols, MaxRows, MaxCols, MaxRows}},
		{" AA7 ", Rect{27, 7, 27, 7}},
	}
	for _, c := range cases {
		got, err := ParseRect(c.in)
		if err != nil || got != c.want {
			t.Errorf("ParseRect(%q) = %v, %v; want %v", c.in, got, err, c.want)
		}
	}
	for _, bad := range []string{"", "A", "1", "A0", "XFE1", "A1048577", "Sheet1!A1", "A1:", "A1:B"} {
		if _, err := ParseRect(bad); err == nil {
			t.Errorf("ParseRect(%q) succeeded, want error", bad)
		}
	}
}

func TestColumnNameRoundTrip(t *testing.T) {
	for col := 1; col <= MaxCols; col++ {
		c, _, err := ParseCell(ColumnName(col) + "1")
		if err != nil || c != col {
			t.Fatalf("column %d → %q → %d (%v)", col, ColumnName(col), c, err)
		}
	}
	if got := ColumnName(28); got != "AB" {
		t.Errorf("ColumnName(28) = %q", got)
	}
}

func TestRectString(t *testing.T) {
	if s := (Rect{2, 3, 2, 3}).String(); s != "B3" {
		t.Errorf("single cell = %q", s)
	}
	if s := (Rect{1, 1, 28, 7160}).String(); s != "A1:AB7160" {
		t.Errorf("range = %q", s)
	}
}

func TestPages(t *testing.T) {
	r := MustParseRect("A1:J25") // 10 cols x 25 rows
	got := r.Pages(100)          // 10 rows per page
	want := []Rect{MustParseRect("A1:J10"), MustParseRect("A11:J20"), MustParseRect("A21:J25")}
	if !reflect.DeepEqual(got, want) {
		t.Errorf("Pages = %v, want %v", got, want)
	}
	if p := MustParseRect("A1:Z1").Pages(5); len(p) != 1 {
		t.Errorf("a row wider than the page limit must still be one page, got %v", p)
	}
}

func TestIntersectUnion(t *testing.T) {
	a, b := MustParseRect("A1:C3"), MustParseRect("B2:D4")
	if got, ok := a.Intersect(b); !ok || got != MustParseRect("B2:C3") {
		t.Errorf("Intersect = %v %v", got, ok)
	}
	if _, ok := a.Intersect(MustParseRect("E5")); ok {
		t.Error("disjoint rects intersected")
	}
	if got := a.Union(b); got != MustParseRect("A1:D4") {
		t.Errorf("Union = %v", got)
	}
}

func TestGridAtAndEach(t *testing.T) {
	g := NewGrid(MustParseRect("B2:C3"))
	g.At(3, 3).Value, g.At(3, 3).Kind = "x", Text
	var seen []string
	g.Each(func(col, row int, c *Cell) { seen = append(seen, CellName(col, row)+"="+c.Value) })
	if !reflect.DeepEqual(seen, []string{"C3=x"}) {
		t.Errorf("Each visited %v", seen)
	}
}

func BenchmarkParseRect(b *testing.B) {
	for b.Loop() {
		_, _ = ParseRect("$AB$1234:$XFD$1048576")
	}
}

func TestParseSheetRef(t *testing.T) {
	ok := map[string]struct {
		sheet string
		r     string
	}{
		"Data!$A$1:$C$9":   {"Data", "A1:C9"},
		"='Rates 2025'!B2": {"Rates 2025", "B2"},
		"'O''Brien'!A1":    {"O'Brien", "A1"},
		"Calibration!$D$5": {"Calibration", "D5"},
	}
	for in, want := range ok {
		sheet, r, err := ParseSheetRef(in)
		if err != nil || sheet != want.sheet || r != MustParseRect(want.r) {
			t.Errorf("ParseSheetRef(%q) = %q %v %v", in, sheet, r, err)
		}
	}
	for _, bad := range []string{"A1", "[1]Data!A1", "Data!#REF!", "Data!A1,Data!B2", "OFFSET(Data!A1,1,0)", ""} {
		if _, _, err := ParseSheetRef(bad); err == nil {
			t.Errorf("ParseSheetRef(%q) succeeded", bad)
		}
	}
	if q := QuoteSheet("Rates 2025"); q != "'Rates 2025'" {
		t.Errorf("QuoteSheet = %s", q)
	}
	if q := QuoteSheet("AAA"); q != "AAA" {
		t.Errorf("QuoteSheet = %s", q)
	}
}
