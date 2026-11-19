//go:build windows

package excelcom

import (
	"maps"
	"os"
	"strings"
	"testing"
	"time"

	"office-mcp/internal/excel"
	"office-mcp/internal/store"
)

// storagePrefixes are written into the file before add-in (_xll.) and newer
// built-in (_xlfn., _xlws.) function names; Excel's Range.Formula shows the
// name as the user typed it, without them.
var storagePrefixes = strings.NewReplacer("_xll.", "", "_xlfn._xlws.", "", "_xlfn.", "", "_xlws.", "")

// TestRealWorkbookMatchesXLSX compares the two backends on a real model. In
// ReadOnly mode Excel does not recalculate, so values are the saved ones even
// for add-in functions that are not installed here.
func TestRealWorkbookMatchesXLSX(t *testing.T) {
	path := os.Getenv("OFFICE_MCP_REAL_XLSM")
	if path == "" {
		t.Skip("OFFICE_MCP_REAL_XLSM not set")
	}
	requireExcel(t)
	start := time.Now()
	com := openExcel(t, path, store.ReadOnly)
	t.Logf("excel open: %.1fs", time.Since(start).Seconds())
	ref := openXLSX(t, path)

	var cases []struct{ sheet, rng string }
	infos, err := ref.Sheets(ctx)
	if err != nil {
		t.Fatal(err)
	}
	// Every sheet small enough to compare quickly over COM.
	for _, s := range infos {
		if !s.IsChart && s.UsedRange.Cells() > 1 && s.UsedRange.Cells() <= 20000 {
			cases = append(cases, struct{ sheet, rng string }{s.Name, ""})
		}
	}
	for _, c := range cases {
		r := excel.Rect{}
		if c.rng != "" {
			r = excel.MustParseRect(c.rng)
		} else {
			sh, err := ref.Sheet(ctx, c.sheet)
			if err != nil {
				t.Fatal(err)
			}
			if r, err = sh.UsedRange(ctx); err != nil {
				t.Fatal(err)
			}
		}
		start := time.Now()
		a := readGrid(t, com, c.sheet, r, excel.Values|excel.Formulas)
		elapsed := time.Since(start)
		agreeOnDates(t, com, c.sheet, r)
		b := readGrid(t, ref, c.sheet, r, excel.Values|excel.Formulas)
		var valueDiffs, prefixOnly, other []string
		for i := range a.Cells {
			x, y := a.Cells[i], b.Cells[i]
			cell := excel.CellName(r.Col1+i%r.Cols(), r.Row1+i/r.Cols())
			if x.Value != y.Value || x.Kind != y.Kind {
				valueDiffs = append(valueDiffs, cell+": excel="+describe(x)+" xlsx="+describe(y))
			}
			switch {
			case x.Formula == y.Formula:
			case x.Formula == storagePrefixes.Replace(y.Formula):
				prefixOnly = append(prefixOnly, cell)
			default:
				other = append(other, cell+": excel="+describe(x)+" xlsx="+describe(y))
			}
		}
		t.Logf("%s!%s: %d cells read by Excel in %v; values differ in %d; formulas differ only by stored _xll./_xlfn. prefixes in %d; other formula differences %d",
			c.sheet, r, len(a.Cells), elapsed.Round(time.Millisecond), len(valueDiffs), len(prefixOnly), len(other))
		for _, d := range append(valueDiffs, other...) {
			t.Errorf("  %s", d)
		}
	}

	got, err := com.VBA(ctx)
	if err != nil {
		t.Fatal(err)
	}
	want, err := ref.VBA(ctx)
	if err != nil {
		t.Fatal(err)
	}
	if !maps.Equal(got, want) {
		t.Errorf("VBA differs: excel %d modules, xlsx %d", len(got), len(want))
	}
	t.Logf("VBA: %d modules, identical", len(got))
}
