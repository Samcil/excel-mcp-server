package xlsx

import (
	"path/filepath"
	"slices"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
)

// TestStructuralEditsMoveUsedRange: excelize leaves <dimension> where it was
// when rows or columns move, so the used range must be set by the backend,
// both in memory and in the saved file.
func TestStructuralEditsMoveUsedRange(t *testing.T) {
	tests := []struct {
		name string
		edit func(s *Sheet) error
		want string
	}{
		{"insert rows inside", func(s *Sheet) error { return s.InsertRows(ctx, 5, 2) }, "B2:D12"},
		{"insert rows above", func(s *Sheet) error { return s.InsertRows(ctx, 1, 1) }, "B3:D11"},
		{"insert rows below", func(s *Sheet) error { return s.InsertRows(ctx, 20, 1) }, "B2:D10"},
		{"delete rows inside", func(s *Sheet) error { return s.DeleteRows(ctx, 5, 2) }, "B2:D8"},
		{"delete rows over the top", func(s *Sheet) error { return s.DeleteRows(ctx, 1, 3) }, "B1:D7"},
		{"insert columns inside", func(s *Sheet) error { return s.InsertCols(ctx, 3, 2) }, "B2:F10"},
		{"delete columns inside", func(s *Sheet) error { return s.DeleteCols(ctx, 3, 1) }, "B2:C10"},
		{"delete every column", func(s *Sheet) error { return s.DeleteCols(ctx, 2, 3) }, ""},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			f := excelize.NewFile()
			for r := 2; r <= 10; r++ {
				_ = f.SetSheetRow("Sheet1", excel.CellName(2, r), &[]any{r, "x", r * 2})
			}
			_ = f.SetSheetDimension("Sheet1", "B2:D10")
			path := filepath.Join(t.TempDir(), "dim.xlsx")
			if err := f.SaveAs(path); err != nil {
				t.Fatal(err)
			}
			f.Close()
			wb, _ := Open(path)
			sh, _ := wb.Sheet(ctx, "Sheet1")
			if err := tt.edit(sh.(*Sheet)); err != nil {
				t.Fatal(err)
			}
			if got, _ := sh.UsedRange(ctx); !usedIs(got, tt.want) {
				t.Errorf("in memory: used range %s, want %s", got, tt.want)
			}
			if err := wb.Save(ctx); err != nil {
				t.Fatal(err)
			}
			wb2, _ := Open(path)
			sh2, _ := wb2.Sheet(ctx, "Sheet1")
			if got, _ := sh2.UsedRange(ctx); !usedIs(got, tt.want) {
				t.Errorf("saved: used range %s, want %s", got, tt.want)
			}
		})
	}
}

// usedIs compares a used range with want; "" means an empty sheet, which
// excelize records as the single cell A1.
func usedIs(got excel.Rect, want string) bool {
	if want == "" {
		return got.IsZero() || got.String() == "A1"
	}
	return got.String() == want
}

// sharedProbeFixture: Sheet1!B2:B10 is one shared group =A10 filled down, so
// each child reads the cell eight rows below it.
func sharedProbeFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for r := 1; r <= 30; r++ {
		_ = f.SetCellValue("Sheet1", excel.CellName(1, r), r)
	}
	ref, shared := "B2:B10", "shared"
	if err := f.SetCellFormula("Sheet1", "B2", "A10", excelize.FormulaOpts{Ref: &ref, Type: &shared}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "probe.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

// TestInsertRowsInsideSharedGroup: a group straddling the inserted row used
// to be shifted as a block, so the children after it read the wrong cells.
func TestInsertRowsInsideSharedGroup(t *testing.T) {
	path := sharedProbeFixture(t)
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).InsertRows(ctx, 5, 1); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	want := []string{"=A11", "=A12", "=A13", "", "=A14", "=A15", "=A16", "=A17", "=A18", "=A19"}
	if got := formulas(t, path, "B2:B11"); !slices.Equal(got, want) {
		t.Errorf("B2:B11 after inserting row 5 = %q, want %q", got, want)
	}
}

func TestDeleteRowsInsideSharedGroup(t *testing.T) {
	path := sharedProbeFixture(t)
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).DeleteRows(ctx, 5, 1); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	// B2:B10 read A10:A18; row 5 goes, so A10:A18 become A9:A17 and B5 (=A13) is removed.
	want := []string{"=A9", "=A10", "=A11", "=A13", "=A14", "=A15", "=A16", "=A17"}
	if got := formulas(t, path, "B2:B9"); !slices.Equal(got, want) {
		t.Errorf("B2:B9 after deleting row 5 = %q, want %q", got, want)
	}
}

// sharedGroupSpec is one shared-formula group for the oracle comparison.
type sharedGroupSpec struct{ sheet, ref, formula string }

var oracleGroups = []sharedGroupSpec{
	{"Sheet1", "B2:B10", "A10"},           // reads below itself, straddles row 5
	{"Sheet1", "D2:D6", "A2"},             // moves with what it reads
	{"Sheet1", "E12:E14", "A3"},           // below the edit, reads across it
	{"Sheet1", "F2:F4", "$A$20"},          // absolute
	{"Sheet1", "G2:G8", "SUM(A$1:A2)"},    // running total
	{"Sheet1", "H20:H25", "A20*2"},        // wholly below
	{"Sheet1", "B30:H30", "B31+C$1"},      // across columns
	{"Sheet1", "I2:I8", "Sheet2!A3"},      // reads another sheet
	{"Sheet2", "B1:B6", "Sheet1!A3"},      // another sheet reading across the edit
	{"Sheet2", "C1:C3", "Sheet1!$A$1+A1"}, // absolute into the edited sheet
	{"Sheet2", "D1:H1", "Sheet1!B1"},      // across columns, other sheet
	// excelize moves neither a 3-D reference nor one into another workbook.
	{"Sheet1", "J2:J8", "SUM(Sheet1:Sheet2!A2)"},
	{"Sheet1", "K2:K8", "[1]Sheet1!A2"},
}

// oracleFixture writes the groups shared, or (plain) as one ordinary formula
// per cell with exactly the text the shared version expands to.
func oracleFixture(t *testing.T, plain bool) string {
	t.Helper()
	f := excelize.NewFile()
	_, _ = f.NewSheet("Sheet2")
	for _, sheet := range []string{"Sheet1", "Sheet2"} {
		for r := 1; r <= 40; r++ {
			_ = f.SetCellValue(sheet, excel.CellName(1, r), r)
			_ = f.SetCellValue(sheet, excel.CellName(12, r), r)
		}
	}
	shared := "shared"
	for _, g := range oracleGroups {
		r := excel.MustParseRect(g.ref)
		ref := g.ref
		if err := f.SetCellFormula(g.sheet, excel.CellName(r.Col1, r.Row1), g.formula, excelize.FormulaOpts{Ref: &ref, Type: &shared}); err != nil {
			t.Fatal(err)
		}
	}
	path := filepath.Join(t.TempDir(), "oracle.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()
	if !plain {
		return path
	}
	expanded := map[string][]string{}
	for _, sheet := range []string{"Sheet1", "Sheet2"} {
		expanded[sheet] = sheetFormulas(t, path, sheet, "A1:L40")
	}
	g, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer g.Close()
	area := excel.MustParseRect("A1:L40")
	for sheet, fs := range expanded {
		for i, fm := range fs {
			cell := excel.CellName(area.Col1+i%area.Cols(), area.Row1+i/area.Cols())
			if fm == "" {
				continue
			}
			if err := g.SetCellFormula(sheet, cell, ""); err != nil {
				t.Fatal(err)
			}
			if err := g.SetCellFormula(sheet, cell, fm[1:]); err != nil {
				t.Fatal(err)
			}
		}
	}
	plainPath := filepath.Join(t.TempDir(), "plain.xlsx")
	if err := g.SaveAs(plainPath); err != nil {
		t.Fatal(err)
	}
	return plainPath
}

// TestShiftsMatchPlainFormulas compares every structural edit on a sheet
// full of shared groups with the same edit on a copy holding each formula
// on its own, which excelize adjusts cell by cell: they must agree on every
// formula of both sheets.
func TestShiftsMatchPlainFormulas(t *testing.T) {
	type op struct {
		name  string
		do    func(*Sheet) error
		excel func(*excelize.File) error
	}
	ops := []op{
		{"insert rows at 5", func(s *Sheet) error { return s.InsertRows(ctx, 5, 2) },
			func(f *excelize.File) error { return f.InsertRows("Sheet1", 5, 2) }},
		{"insert row at 1", func(s *Sheet) error { return s.InsertRows(ctx, 1, 1) },
			func(f *excelize.File) error { return f.InsertRows("Sheet1", 1, 1) }},
		{"insert rows at 21", func(s *Sheet) error { return s.InsertRows(ctx, 21, 3) },
			func(f *excelize.File) error { return f.InsertRows("Sheet1", 21, 3) }},
		{"delete rows at 5", func(s *Sheet) error { return s.DeleteRows(ctx, 5, 2) },
			func(f *excelize.File) error {
				for range 2 {
					if err := f.RemoveRow("Sheet1", 5); err != nil {
						return err
					}
				}
				return nil
			}},
		{"delete the masters' row", func(s *Sheet) error { return s.DeleteRows(ctx, 2, 1) },
			func(f *excelize.File) error { return f.RemoveRow("Sheet1", 2) }},
		{"delete rows 12:30", func(s *Sheet) error { return s.DeleteRows(ctx, 12, 19) },
			func(f *excelize.File) error {
				for range 19 {
					if err := f.RemoveRow("Sheet1", 12); err != nil {
						return err
					}
				}
				return nil
			}},
		{"insert column at A", func(s *Sheet) error { return s.InsertCols(ctx, 1, 1) },
			func(f *excelize.File) error { return f.InsertCols("Sheet1", "A", 1) }},
		{"insert column at C", func(s *Sheet) error { return s.InsertCols(ctx, 3, 1) },
			func(f *excelize.File) error { return f.InsertCols("Sheet1", "C", 1) }},
		{"delete column C", func(s *Sheet) error { return s.DeleteCols(ctx, 3, 1) },
			func(f *excelize.File) error { return f.RemoveCol("Sheet1", "C") }},
		{"delete columns D:E", func(s *Sheet) error { return s.DeleteCols(ctx, 4, 2) },
			func(f *excelize.File) error {
				for range 2 {
					if err := f.RemoveCol("Sheet1", "D"); err != nil {
						return err
					}
				}
				return nil
			}},
	}
	for _, o := range ops {
		t.Run(o.name, func(t *testing.T) {
			ours := oracleFixture(t, false)
			wb, _ := Open(ours)
			sh, _ := wb.Sheet(ctx, "Sheet1")
			if err := o.do(sh.(*Sheet)); err != nil {
				t.Fatal(err)
			}
			if err := wb.Save(ctx); err != nil {
				t.Fatal(err)
			}
			plain := oracleFixture(t, true)
			f, err := excelize.OpenFile(plain)
			if err != nil {
				t.Fatal(err)
			}
			if err := o.excel(f); err != nil {
				t.Fatal(err)
			}
			if err := f.Save(); err != nil {
				t.Fatal(err)
			}
			f.Close()
			area := excel.MustParseRect("A1:N45")
			for _, sheet := range []string{"Sheet1", "Sheet2"} {
				got, want := sheetFormulas(t, ours, sheet, area.String()), sheetFormulas(t, plain, sheet, area.String())
				for i := range want {
					if got[i] != want[i] {
						t.Errorf("%s!%s = %q, want %q", sheet, excel.CellName(area.Col1+i%area.Cols(), area.Row1+i/area.Cols()), got[i], want[i])
					}
				}
			}
		})
	}
}

// TestShiftKeepsSafeGroupsShared: a group that moves with everything it
// reads stays one shared group, so a row insert does not bloat the file.
func TestShiftKeepsSafeGroupsShared(t *testing.T) {
	path := sharedFixture(t) // B2:B6 =A2*2 filled down
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).InsertRows(ctx, 4, 1); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	pkg, err := ooxml.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	groups, _ := pkg.SharedGroups("Sheet1")
	if len(groups) != 1 || groups[0].Ref.String() != "B2:B7" {
		t.Errorf("groups after insert = %+v, want B2:B7 still shared", groups)
	}
	want := []string{"=A2*2", "=A3*2", "", "=A5*2", "=A6*2", "=A7*2"}
	if got := formulas(t, path, "B2:B7"); !slices.Equal(got, want) {
		t.Errorf("B2:B7 = %q, want %q", got, want)
	}
}
