package exceledit

import (
	"os"
	"testing"

	"office-mcp/internal/excel"
	"office-mcp/internal/excel/xlsx"
)

// TestCompareSheetFormulas compares every formula of one sheet in two files.
// It runs only when E2E_ORIG and E2E_EDITED are set (manual end-to-end check).
func TestCompareSheetFormulas(t *testing.T) {
	orig, edited, sheet := os.Getenv("E2E_ORIG"), os.Getenv("E2E_EDITED"), os.Getenv("E2E_SHEET")
	if orig == "" || edited == "" {
		t.Skip("set E2E_ORIG, E2E_EDITED and E2E_SHEET")
	}
	read := func(path string) map[string]string {
		wb, err := xlsx.Open(path)
		if err != nil {
			t.Fatal(err)
		}
		sh, err := wb.Sheet(ctx, sheet)
		if err != nil {
			t.Fatal(err)
		}
		used, _ := sh.UsedRange(ctx)
		out := map[string]string{}
		for _, page := range used.Pages(1 << 20) {
			g, err := sh.Read(ctx, page, excel.Formulas)
			if err != nil {
				t.Fatal(err)
			}
			g.Each(func(col, row int, c *excel.Cell) {
				if c.Formula != "" {
					out[excel.CellName(col, row)] = c.Formula
				}
			})
		}
		return out
	}
	a, b := read(orig), read(edited)
	diff := 0
	for k, v := range a {
		if b[k] != v {
			if diff < 5 {
				t.Errorf("%s: %q became %q", k, v, b[k])
			}
			diff++
		}
	}
	t.Logf("%s: %d formulas in original, %d in edited copy, %d differ", sheet, len(a), len(b), diff)
}
