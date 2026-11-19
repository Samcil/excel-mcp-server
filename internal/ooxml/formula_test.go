package ooxml

import "testing"

func TestSharedFormulaShift(t *testing.T) {
	cases := []struct {
		master string
		dc, dr int
		want   string
	}{
		{"A2*2", 0, 1, "A3*2"},
		{"$A2*B$1+$C$3", 1, 1, "$A3*C$1+$C$3"},
		{"SUM(A1:B2)", 2, 3, "SUM(C4:D5)"},
		{"Rates!B2*2", 0, 5, "Rates!B7*2"}, // excelize leaves this unshifted
		{"'Sheet 1'!$B2+'O''Brien'!C3", 0, 1, "'Sheet 1'!$B3+'O''Brien'!C4"},
		{"SUM(B:C)", 1, 0, "SUM(C:D)"},
		{"SUM(2:3)", 0, 2, "SUM(4:5)"},
		{"SUM($B:$B)", 3, 0, "SUM($B:$B)"},
		{"LOG10(A1)", 0, 1, "LOG10(A2)"},                         // function name that looks like a cell
		{"\"A1 \"\"B2\"\" \"&A1", 0, 1, "\"A1 \"\"B2\"\" \"&A2"}, // refs inside strings untouched
		{"Table1[Col A]+A1", 0, 1, "Table1[Col A]+A2"},
		{"[1]Prices!B2", 0, 1, "[1]Prices!B3"},
		{"alpha*y0AAA+A1", 0, 1, "alpha*y0AAA+A2"}, // defined names untouched
		{"_xlfn.VAR.S(OFFSET($B2,1,0))", 0, 1, "_xlfn.VAR.S(OFFSET($B3,1,0))"},
		{"A1*1.5E2", 0, 1, "A2*1.5E2"},
		{"A1", 0, -1, "#REF!"},
		{"XFD1", 1, 0, "#REF!"},
	}
	for _, c := range cases {
		f := compileShared(c.master, 1, 1)
		if got := f.at(1+c.dc, 1+c.dr); got != c.want {
			t.Errorf("shift %q by (%d,%d) = %q, want %q", c.master, c.dc, c.dr, got, c.want)
		}
	}
}

func TestSharedFormulaMasterUnchanged(t *testing.T) {
	f := compileShared("A1 + B1", 4, 9)
	if got := f.at(4, 9); got != "A1 + B1" {
		t.Errorf("master rendered as %q", got)
	}
}

func BenchmarkSharedFormulaAt(b *testing.B) {
	f := compileShared("=_xll.CurveFit($B$5:$B$20,$C$5:$C$20,A7,FALSE)*(1+Rates!C7/100)", 1, 7)
	for i := 0; b.Loop(); i++ {
		_ = f.at(1, 8+i%7000)
	}
}

func TestUnescapeXString(t *testing.T) {
	cases := map[string]string{
		"plain":         "plain",
		"a_x000D_b":     "a\rb",
		"_x005F_x000D_": "_x000D_",
		"tab_x0009_":    "tab\t",
		"_xZZZZ_":       "_xZZZZ_",
		"under_score_x": "under_score_x",
	}
	for in, want := range cases {
		if got := unescapeXString(in); got != want {
			t.Errorf("unescapeXString(%q) = %q, want %q", in, got, want)
		}
	}
}
