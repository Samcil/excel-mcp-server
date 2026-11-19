package xlsx

import (
	"context"
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

var ctx = context.Background()

// sharedFixture writes a workbook whose B2:B6 is one shared-formula group
// (=A2*2 filled down) and returns its path.
func sharedFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for r := 2; r <= 6; r++ {
		if err := f.SetCellValue("Sheet1", excel.CellName(1, r), r*10); err != nil {
			t.Fatal(err)
		}
	}
	ref, shared := "B2:B6", "shared"
	if err := f.SetCellFormula("Sheet1", "B2", "A2*2", excelize.FormulaOpts{Ref: &ref, Type: &shared}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "shared.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func formulas(t *testing.T, path, rng string) []string {
	t.Helper()
	wb, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	sh, err := wb.Sheet(ctx, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	g, err := sh.Read(ctx, excel.MustParseRect(rng), excel.Formulas)
	if err != nil {
		t.Fatal(err)
	}
	out := make([]string, len(g.Cells))
	for i, c := range g.Cells {
		out[i] = c.Formula
	}
	return out
}

func TestFixtureHasSharedGroup(t *testing.T) {
	got := formulas(t, sharedFixture(t), "B2:B6")
	want := []string{"=A2*2", "=A3*2", "=A4*2", "=A5*2", "=A6*2"}
	for i := range want {
		if got[i] != want[i] {
			t.Fatalf("fixture formulas = %q, want %q", got, want)
		}
	}
}

// TestExcelizeAloneDestroysSharedGroup documents the hazard this backend
// guards against: overwriting a shared master in plain excelize deletes the
// formulas of every other cell in the group.
func TestExcelizeAloneDestroysSharedGroup(t *testing.T) {
	path := sharedFixture(t)
	f, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Sheet1", "B2", 99); err != nil {
		t.Fatal(err)
	}
	if err := f.Save(); err != nil {
		t.Fatal(err)
	}
	f.Close()
	if got := formulas(t, path, "B3:B6"); got[0] != "" {
		t.Skipf("excelize no longer drops shared children (B3=%q); the guard may be removable", got[0])
	}
}

func TestWriteOverSharedMasterKeepsGroup(t *testing.T) {
	path := sharedFixture(t)
	wb, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).Write(ctx, 2, 2, [][]any{{99}}); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	got := formulas(t, path, "B2:B6")
	want := []string{"", "=A3*2", "=A4*2", "=A5*2", "=A6*2"}
	for i := range want {
		if got[i] != want[i] {
			t.Fatalf("after overwriting the master: %q, want %q", got, want)
		}
	}
}

func TestReplaceFormulasOverSharedGroup(t *testing.T) {
	path := sharedFixture(t)
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	changed, err := sh.(*Sheet).ReplaceFormulas(ctx, excel.MustParseRect("B2:B6"), func(f string) (string, bool) {
		return f[:len(f)-1] + "3", true // *2 -> *3
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(changed) != 5 {
		t.Fatalf("changed %v, want 5 cells", changed)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	got := formulas(t, path, "B2:B6")
	for i, f := range got {
		if want := "=A" + string(rune('2'+i)) + "*3"; f != want {
			t.Fatalf("B%d = %q, want %q (all: %q)", i+2, f, want, got)
		}
	}
}

// TestReadPathsAgree checks that the package reader and the excelize reader
// (used once a workbook has unsaved edits) return identical cells.
func TestReadPathsAgree(t *testing.T) {
	f := excelize.NewFile()
	style, _ := f.NewStyle(&excelize.Style{NumFmt: 14}) // a built-in date format
	pct, _ := f.NewStyle(&excelize.Style{NumFmt: 10})   // 0.00%
	vals := map[string]any{"A1": "label", "B1": 3.25, "C1": true, "D1": 46142, "E1": 0.0219745, "F1": "00123", "A2": "=B1*2"}
	for cell, v := range vals {
		if s, ok := v.(string); ok && s[0] == '=' {
			_ = f.SetCellFormula("Sheet1", cell, s[1:])
			continue
		}
		_ = f.SetCellValue("Sheet1", cell, v)
	}
	_ = f.SetCellStyle("Sheet1", "D1", "D1", style)
	_ = f.SetCellStyle("Sheet1", "E1", "E1", pct)
	path := filepath.Join(t.TempDir(), "kinds.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	r := excel.MustParseRect("A1:F2")

	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	fromPkg, err := sh.Read(ctx, r, excel.Values|excel.Formulas|excel.Display)
	if err != nil {
		t.Fatal(err)
	}
	wb.stale = true // force the excelize path on the same workbook
	fromExcelize, err := sh.Read(ctx, r, excel.Values|excel.Formulas|excel.Display)
	if err != nil {
		t.Fatal(err)
	}
	for i := range fromPkg.Cells {
		a, b := fromPkg.Cells[i], fromExcelize.Cells[i]
		if a.Kind == excel.Empty && a.Formula != "" {
			continue // a formula with no cached value: excelize leaves Kind unset too
		}
		if a != b {
			t.Errorf("cell %d: package %+v, excelize %+v", i, a, b)
		}
	}
	checks := map[string]excel.Cell{
		"D1": {Value: "2026-04-30", Kind: excel.Date},
		"E1": {Value: "0.0219745", Kind: excel.Number, Display: "2.20%"},
		"F1": {Value: "00123", Kind: excel.Text},
		"C1": {Value: "TRUE", Kind: excel.Bool},
	}
	for name, want := range checks {
		col, row, _ := excel.ParseCell(name)
		got := fromPkg.At(col, row)
		if got.Value != want.Value || got.Kind != want.Kind || (want.Display != "" && got.Display != want.Display) {
			t.Errorf("%s = %+v, want %+v", name, *got, want)
		}
	}
}
