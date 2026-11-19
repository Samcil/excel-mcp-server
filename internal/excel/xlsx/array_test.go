package xlsx

import (
	"archive/zip"
	"io"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
)

// arrayFixture: Sheet1!A1 is a one-cell array formula and Sheet1!B1:B3 a
// three-cell one, both reading Data.
func arrayFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	_, _ = f.NewSheet("Data")
	for r := 1; r <= 3; r++ {
		_ = f.SetCellValue("Data", excel.CellName(1, r), r)
		_ = f.SetCellValue("Data", excel.CellName(2, r), r)
	}
	arr, one, three := "array", "A1", "B1:B3"
	if err := f.SetCellFormula("Sheet1", "A1", "SUM(Data!A1:A3*Data!B1:B3)", excelize.FormulaOpts{Type: &arr, Ref: &one}); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellFormula("Sheet1", "B1", "Data!A1:A3*2", excelize.FormulaOpts{Type: &arr, Ref: &three}); err != nil {
		t.Fatal(err)
	}
	_ = f.SetCellValue("Sheet1", "C1", "keep")
	path := filepath.Join(t.TempDir(), "arr.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

// cellXML returns the <c> element for cell in sheet1.xml, as saved.
func cellXML(t *testing.T, path, cell string) string {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	for _, zf := range zr.File {
		if zf.Name != "xl/worksheets/sheet1.xml" {
			continue
		}
		rc, _ := zf.Open()
		b, _ := io.ReadAll(rc)
		rc.Close()
		m := regexp.MustCompile(`<c r="` + cell + `"[^>]*?(/>|>.*?</c>)`).FindString(string(b))
		return m
	}
	t.Fatal("no sheet1.xml")
	return ""
}

func arraysOf(t *testing.T, path string) []ooxml.ArrayFormula {
	t.Helper()
	pkg, err := ooxml.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	_, arrays, err := pkg.FormulaBlocks("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	return arrays
}

// TestRenameSheetKeepsArrayFormulas: ReplaceFormulas used to rewrite every
// cell of an array formula as an ordinary formula of its own.
func TestRenameSheetKeepsArrayFormulas(t *testing.T) {
	path := arrayFixture(t)
	wb, _ := Open(path)
	if err := wb.RenameSheet(ctx, "Data", "Inputs"); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	arrays := arraysOf(t, path)
	want := map[string]string{"A1": "SUM(Inputs!A1:A3*Inputs!B1:B3)", "B1:B3": "Inputs!A1:A3*2"}
	if len(arrays) != len(want) {
		t.Fatalf("arrays after rename = %+v, want %v", arrays, want)
	}
	for _, a := range arrays {
		if want[a.Ref.String()] != a.Formula {
			t.Errorf("array %s = %q, want %q", a.Ref, a.Formula, want[a.Ref.String()])
		}
	}
	for _, member := range []string{"B2", "B3"} {
		if x := cellXML(t, path, member); strings.Contains(x, "<f") {
			t.Errorf("array member %s has a formula of its own: %s", member, x)
		}
	}
}

// TestReplaceFormulasOnArrayMemberRewritesArray: a range holding only a
// member still changes the whole array, through its anchor.
func TestReplaceFormulasOnArrayMemberRewritesArray(t *testing.T) {
	path := arrayFixture(t)
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	changed, err := sh.(*Sheet).ReplaceFormulas(ctx, excel.MustParseRect("B2:B2"), func(f string) (string, bool) {
		return strings.Replace(f, "*2", "*3", 1), true
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(changed) == 0 {
		t.Error("no cells reported changed")
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	for _, a := range arraysOf(t, path) {
		if a.Ref.String() == "B1:B3" && a.Formula != "Data!A1:A3*3" {
			t.Errorf("array B1:B3 = %q, want Data!A1:A3*3", a.Formula)
		}
	}
	if x := cellXML(t, path, "B2"); strings.Contains(x, "<f") {
		t.Errorf("array member B2 has a formula of its own: %s", x)
	}
}

// TestWriteRefusesPartOfAnArray: as in Excel, part of an array cannot be
// changed; overwriting its anchor alone would freeze the other members.
func TestWriteRefusesPartOfAnArray(t *testing.T) {
	path := arrayFixture(t)
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	s := sh.(*Sheet)
	for _, r := range []string{"B1", "B2:C2", "A3:B3"} {
		rect := excel.MustParseRect(r)
		values := make([][]any, rect.Rows())
		for i := range values {
			values[i] = make([]any, rect.Cols())
		}
		err := s.Write(ctx, rect.Col1, rect.Row1, values)
		if err == nil || !strings.Contains(err.Error(), "B1:B3") {
			t.Errorf("writing %s: err = %v, want a refusal naming the array B1:B3", r, err)
		}
		if err := s.Clear(ctx, rect, false); err == nil {
			t.Errorf("clearing %s cut through the array without an error", r)
		}
	}
	// The whole array, and a one-cell array, may be replaced.
	if err := s.Write(ctx, 1, 1, [][]any{{1, 2}, {nil, 3}, {nil, 4}}); err != nil {
		t.Fatalf("writing over whole arrays: %v", err)
	}
}

// TestRaggedWriteRefusesPartOfAnArray: ragged rows write less than their
// bounding box, so the box covering an array is not enough.
func TestRaggedWriteRefusesPartOfAnArray(t *testing.T) {
	path := arrayFixture(t) // array B1:B3
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	err := sh.(*Sheet).Write(ctx, 2, 1, [][]any{{"x", 1}, {"y", 2}, {}})
	if err == nil || !strings.Contains(err.Error(), "B1:B3") {
		t.Errorf("ragged write over B1:B2 of B1:B3: %v", err)
	}
	if err := sh.(*Sheet).Write(ctx, 2, 1, [][]any{{"x"}, {"y", 2}, {"z"}}); err != nil {
		t.Errorf("ragged write covering all of B1:B3: %v", err)
	}
}

// TestShiftRefusesToCutAnArray: as in Excel, rows or columns cannot be
// inserted inside an array formula or deleted from part of one; excelize
// would leave its members as plain values.
func TestShiftRefusesToCutAnArray(t *testing.T) {
	tests := []struct {
		name string
		op   func(*Sheet) error
		ok   bool
	}{
		{"delete a member row", func(s *Sheet) error { return s.DeleteRows(ctx, 2, 1) }, false},
		{"delete the anchor row", func(s *Sheet) error { return s.DeleteRows(ctx, 1, 1) }, false},
		{"insert inside", func(s *Sheet) error { return s.InsertRows(ctx, 3, 1) }, false},
		{"delete the whole array's rows", func(s *Sheet) error { return s.DeleteRows(ctx, 1, 3) }, true},
		{"insert above", func(s *Sheet) error { return s.InsertRows(ctx, 1, 1) }, true},
		{"insert below", func(s *Sheet) error { return s.InsertRows(ctx, 4, 1) }, true},
		{"insert a column before", func(s *Sheet) error { return s.InsertCols(ctx, 2, 1) }, true},
		{"delete the array's column", func(s *Sheet) error { return s.DeleteCols(ctx, 2, 1) }, true},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			wb, _ := Open(arrayFixture(t))
			sh, _ := wb.Sheet(ctx, "Sheet1")
			err := tt.op(sh.(*Sheet))
			if tt.ok && err != nil {
				t.Errorf("refused: %v", err)
			}
			if !tt.ok && (err == nil || !strings.Contains(err.Error(), "B1:B3")) {
				t.Errorf("err = %v, want a refusal naming the array B1:B3", err)
			}
		})
	}
}
