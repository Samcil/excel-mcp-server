package xlsx

import (
	"path/filepath"
	"slices"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

// twoSheetSharedFixture writes Sheet1 and Sheet2, each with B2:B6 as one
// shared-formula group (=A2*2 filled down).
func twoSheetSharedFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	if _, err := f.NewSheet("Sheet2"); err != nil {
		t.Fatal(err)
	}
	for _, sh := range []string{"Sheet1", "Sheet2"} {
		for r := 2; r <= 6; r++ {
			_ = f.SetCellValue(sh, excel.CellName(1, r), r*10)
		}
		ref, shared := "B2:B6", "shared"
		if err := f.SetCellFormula(sh, "B2", "A2*2", excelize.FormulaOpts{Ref: &ref, Type: &shared}); err != nil {
			t.Fatal(err)
		}
	}
	path := filepath.Join(t.TempDir(), "two.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func sheetFormulas(t *testing.T, path, sheet, rng string) []string {
	t.Helper()
	wb, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	sh, err := wb.Sheet(ctx, sheet)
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

// TestSecondSheetEditKeepsSharedGroup: the shared-formula guard must still
// run for a sheet edited after another sheet has made the workbook stale.
func TestSecondSheetEditKeepsSharedGroup(t *testing.T) {
	path := twoSheetSharedFixture(t)
	wb, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Sheet1", "Sheet2"} {
		sh, err := wb.Sheet(ctx, name)
		if err != nil {
			t.Fatal(err)
		}
		if err := sh.(*Sheet).Write(ctx, 2, 2, [][]any{{99}}); err != nil {
			t.Fatal(err)
		}
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	want := []string{"", "=A3*2", "=A4*2", "=A5*2", "=A6*2"}
	for _, name := range []string{"Sheet1", "Sheet2"} {
		if got := sheetFormulas(t, path, name, "B2:B6"); !slices.Equal(got, want) {
			t.Errorf("%s after overwriting its master: %q, want %q", name, got, want)
		}
	}
}

// TestSameSheetSecondEditKeepsSharedGroup: a structural edit on a sheet
// followed by a write over a (moved) master on the same sheet.
func TestSameSheetSecondEditKeepsSharedGroup(t *testing.T) {
	path := twoSheetSharedFixture(t)
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).InsertRows(ctx, 1, 1); err != nil { // group moves to B3:B7
		t.Fatal(err)
	}
	if err := sh.(*Sheet).Write(ctx, 2, 3, [][]any{{99}}); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	want := []string{"", "=A4*2", "=A5*2", "=A6*2", "=A7*2"}
	if got := sheetFormulas(t, path, "Sheet1", "B3:B7"); !slices.Equal(got, want) {
		t.Errorf("after insert then overwrite: %q, want %q", got, want)
	}
}

func TestDeleteRowsWithSharedMaster(t *testing.T) {
	path := sharedFixture(t)
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).DeleteRows(ctx, 2, 1); err != nil { // the master's row
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	want := []string{"=A2*2", "=A3*2", "=A4*2", "=A5*2"}
	if got := formulas(t, path, "B2:B5"); !slices.Equal(got, want) {
		t.Errorf("after deleting the master's row: %q, want %q", got, want)
	}
}

func TestSetStyleOverlaysExisting(t *testing.T) {
	f := excelize.NewFile()
	bold, _ := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}, NumFmt: 10})
	_ = f.SetCellValue("Sheet1", "A1", 0.5)
	_ = f.SetCellStyle("Sheet1", "A1", "A1", bold)
	path := filepath.Join(t.TempDir(), "style.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	red := "#FF0000"
	if err := sh.(*Sheet).SetStyle(ctx, excel.MustParseRect("A1:B1"), &excel.CellStyle{Font: &excel.FontStyle{Color: &red}}); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	g, _ := excelize.OpenFile(path)
	defer g.Close()
	for cell, wantBold := range map[string]bool{"A1": true, "B1": false} {
		id, _ := g.GetCellStyle("Sheet1", cell)
		st, _ := g.GetStyle(id)
		if st.Font == nil || st.Font.Color != "FF0000" || st.Font.Bold != wantBold {
			t.Errorf("%s font = %+v, want red with bold=%v", cell, st.Font, wantBold)
		}
		if cell == "A1" && st.NumFmt != 10 {
			t.Errorf("A1 lost its number format: %d", st.NumFmt)
		}
	}
}

func TestBorderStyleIndexRoundTrips(t *testing.T) {
	for i, name := range borderStyles {
		if got := borderStyleNameToInt(name); got != i {
			t.Errorf("%s -> %d, want %d", name, got, i)
		}
		if got := intToBorderStyleName(i); got != name {
			t.Errorf("%d -> %s, want %s", i, got, name)
		}
	}
	if borderStyleNameToInt(excel.BorderStyleDashDot) != 9 || borderStyleNameToInt(excel.BorderStyleThick) != 5 {
		t.Error("dashDot must be excelize style 9 and thick 5")
	}
}

func TestRenameSheetRefs(t *testing.T) {
	tests := []struct{ formula, from, to, want string }{
		{"=Data!A1*2", "Data", "Rates 2025", "='Rates 2025'!A1*2"},
		{"=SUM(data!A1:A9)+Data!B1", "Data", "New", "=SUM(New!A1:A9)+New!B1"},
		{"='My Data'!A1", "My Data", "Plain", "=Plain!A1"},
		{"='It''s'!A1", "It's", "Its", "=Its!A1"},
		{`=INDIRECT("Data!A1")&Data!A1`, "Data", "New", `=INDIRECT("Data!A1")&New!A1`},
		{"=OldData!A1+XData!A1+[1]Data!A1", "Data", "New", "=OldData!A1+XData!A1+[1]Data!A1"},
		{"=Sheet1:Data!A1", "Data", "New", "=Sheet1:New!A1"},
		{"='Data'!A1", "Data", "New", "=New!A1"},
	}
	for _, tt := range tests {
		if got := renameSheetRefs(tt.formula, tt.from, tt.to); got != tt.want {
			t.Errorf("renameSheetRefs(%q, %q→%q) = %q, want %q", tt.formula, tt.from, tt.to, got, tt.want)
		}
	}
}

// TestRenameSheetUpdatesFormulas: excelize alone leaves formulas pointing at
// the old name; RenameSheet must rewrite them, shared groups included.
func TestRenameSheetUpdatesFormulas(t *testing.T) {
	path := twoSheetSharedFixture(t)
	f, _ := excelize.OpenFile(path)
	ref, shared := "C2:C4", "shared"
	_ = f.SetCellFormula("Sheet2", "C2", "Sheet1!A2+1", excelize.FormulaOpts{Ref: &ref, Type: &shared})
	_ = f.SetCellFormula("Sheet2", "D2", `INDIRECT("Sheet1!A2")`)
	_ = f.SetDefinedName(&excelize.DefinedName{Name: "rate", RefersTo: "Sheet1!$A$2"})
	if err := f.Save(); err != nil {
		t.Fatal(err)
	}
	f.Close()

	wb, _ := Open(path)
	if err := wb.RenameSheet(ctx, "Sheet1", "Rates 2025"); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	want := []string{"='Rates 2025'!A2+1", "='Rates 2025'!A3+1", "='Rates 2025'!A4+1"}
	if got := sheetFormulas(t, path, "Sheet2", "C2:C4"); !slices.Equal(got, want) {
		t.Errorf("C2:C4 = %q, want %q", got, want)
	}
	if got := sheetFormulas(t, path, "Sheet2", "D2"); got[0] != `=INDIRECT("Sheet1!A2")` {
		t.Errorf("string literal changed: %q", got[0])
	}
	if got := sheetFormulas(t, path, "Rates 2025", "B3:B6"); !slices.Equal(got, []string{"=A3*2", "=A4*2", "=A5*2", "=A6*2"}) {
		t.Errorf("renamed sheet's own formulas: %q", got)
	}
	wb2, _ := Open(path)
	names, _ := wb2.Names(ctx)
	if len(names) != 1 || names[0].RefersTo != "'Rates 2025'!$A$2" {
		t.Errorf("defined names = %+v", names)
	}
}

func TestResizeTableKeepsDefinition(t *testing.T) {
	f := excelize.NewFile()
	_ = f.SetSheetRow("Sheet1", "A1", &[]any{"name", "rate"})
	_ = f.SetSheetRow("Sheet1", "A2", &[]any{"a", 1})
	show := true
	if err := f.AddTable("Sheet1", &excelize.Table{Range: "A1:B2", Name: "Rates", StyleName: "TableStyleLight9", ShowRowStripes: &show}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "table.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).ResizeTable(ctx, "rates", excel.MustParseRect("A1:B5")); err != nil {
		t.Fatal(err)
	}
	if err := sh.(*Sheet).ResizeTable(ctx, "Rates", excel.MustParseRect("A1:C5")); err == nil {
		t.Error("changing a table's columns should be refused")
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	g, _ := excelize.OpenFile(path)
	defer g.Close()
	tables, _ := g.GetTables("Sheet1")
	if len(tables) != 1 || tables[0].Range != "A1:B5" || tables[0].StyleName != "TableStyleLight9" {
		t.Errorf("tables = %+v", tables)
	}
}
