package xlsx

import (
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
)

func TestMoveSheetToEveryPosition(t *testing.T) {
	names := []string{"A", "B", "C", "D"}
	for _, move := range names {
		for pos := 1; pos <= len(names); pos++ {
			f := excelize.NewFile()
			_ = f.SetSheetName("Sheet1", names[0])
			for _, n := range names[1:] {
				_, _ = f.NewSheet(n)
			}
			path := filepath.Join(t.TempDir(), "m.xlsx")
			if err := f.SaveAs(path); err != nil {
				t.Fatal(err)
			}
			f.Close()
			wb, err := Open(path)
			if err != nil {
				t.Fatal(err)
			}
			if err := wb.MoveSheet(ctx, move, pos); err != nil {
				t.Fatal(err)
			}
			got := wb.file.GetSheetList()
			want := slices.DeleteFunc(slices.Clone(names), func(s string) bool { return s == move })
			want = slices.Insert(want, pos-1, move)
			if !slices.Equal(got, want) {
				t.Errorf("move %s to %d: got %v, want %v", move, pos, got, want)
			}
		}
	}
}

// TestReorderKeepsLocalNamesOnTheirSheet: a sheet-local name records its
// sheet as a tab index (localSheetId), which excelize leaves alone when tabs
// move, so the name used to jump to whichever sheet took that position.
func TestReorderKeepsLocalNamesOnTheirSheet(t *testing.T) {
	tests := []struct {
		name string
		op   func(wb *Workbook) error
	}{
		{"move first to last", func(wb *Workbook) error { return wb.MoveSheet(ctx, "Sheet1", 3) }},
		{"move last to first", func(wb *Workbook) error { return wb.MoveSheet(ctx, "Sheet3", 1) }},
		{"add before the first", func(wb *Workbook) error { return wb.AddSheet(ctx, "New", "Sheet1") }},
		{"copy the first", func(wb *Workbook) error { return wb.CopySheet(ctx, "Sheet1", "Sheet1 (2)") }},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			f := excelize.NewFile()
			_, _ = f.NewSheet("Sheet2")
			_, _ = f.NewSheet("Sheet3")
			for _, dn := range []*excelize.DefinedName{
				{Name: "rate", RefersTo: "Sheet1!$A$1", Scope: "Sheet1"},
				{Name: "_xlnm.Print_Area", RefersTo: "Sheet2!$A$1:$C$3", Scope: "Sheet2"},
				{Name: "total", RefersTo: "Sheet3!$B$2"},
			} {
				if err := f.SetDefinedName(dn); err != nil {
					t.Fatal(err)
				}
			}
			path := filepath.Join(t.TempDir(), "names.xlsx")
			if err := f.SaveAs(path); err != nil {
				t.Fatal(err)
			}
			f.Close()
			wb, _ := Open(path)
			if err := tt.op(wb); err != nil {
				t.Fatal(err)
			}
			if err := wb.Save(ctx); err != nil {
				t.Fatal(err)
			}
			pkg, err := ooxml.Open(path)
			if err != nil {
				t.Fatal(err)
			}
			names, _ := pkg.DefinedNames()
			want := map[string]string{"rate": "Sheet1", "_xlnm.Print_Area": "Sheet2", "total": ""}
			for _, n := range names {
				if scope, ok := want[n.Name]; ok && n.Scope != scope {
					t.Errorf("%s is local to %q, want %q", n.Name, n.Scope, scope)
				}
			}
			if len(names) != len(want) {
				t.Errorf("names = %+v", names)
			}
		})
	}
}

func threeSheets(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	_, _ = f.NewSheet("Sheet2")
	_, _ = f.NewSheet("Sheet3")
	path := filepath.Join(t.TempDir(), "three.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()
	return path
}

// TestHideActiveSheet: excelize silently refuses to hide the tab-selected
// sheet, and hiding then reported success while the sheet stayed visible.
func TestHideActiveSheet(t *testing.T) {
	path := threeSheets(t)
	wb, _ := Open(path)
	if err := wb.SetVisibility(ctx, "Sheet1", excel.Hidden); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	g, _ := excelize.OpenFile(path)
	defer g.Close()
	if v, _ := g.GetSheetVisible("Sheet1"); v {
		t.Error("Sheet1 is still visible")
	}
	if active := g.GetSheetName(g.GetActiveSheetIndex()); active == "Sheet1" {
		t.Error("the hidden sheet is still the active one")
	}
}

func TestHideLastVisibleSheetFails(t *testing.T) {
	path := threeSheets(t)
	wb, _ := Open(path)
	for _, s := range []string{"Sheet2", "Sheet3"} {
		if err := wb.SetVisibility(ctx, s, excel.VeryHidden); err != nil {
			t.Fatal(err)
		}
	}
	err := wb.SetVisibility(ctx, "Sheet1", excel.Hidden)
	if err == nil || !strings.Contains(err.Error(), "only visible sheet") {
		t.Errorf("hiding the last visible sheet: %v", err)
	}
}

// TestCopySheetLeavesNoPhantomChart: excelize drops a copied sheet's
// drawing, tables and page setup but copies its relationships wholesale,
// so the copy appeared to hold the source's chart.
func TestCopySheetLeavesNoPhantomChart(t *testing.T) {
	f := excelize.NewFile()
	_ = f.SetSheetRow("Sheet1", "A1", &[]any{"k", "v"})
	_ = f.SetSheetRow("Sheet1", "A2", &[]any{"a", 1})
	_ = f.SetSheetRow("Sheet1", "A3", &[]any{"b", 2})
	_ = f.AddTable("Sheet1", &excelize.Table{Range: "A1:B3", Name: "T1"})
	_ = f.AddChart("Sheet1", "D2", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$3", Values: "Sheet1!$B$2:$B$3"}}})
	_ = f.SetCellHyperLink("Sheet1", "C1", "https://example.com", "External")
	path := filepath.Join(t.TempDir(), "c.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()
	wb, _ := Open(path)
	if err := wb.CopySheet(ctx, "Sheet1", "Copy"); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	pkg, err := ooxml.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	charts, err := pkg.Charts()
	if err != nil {
		t.Fatal(err)
	}
	if len(charts) != 1 || charts[0].Sheet != "Sheet1" {
		t.Errorf("charts after copy = %+v, want one, on Sheet1", charts)
	}
	g, _ := excelize.OpenFile(path)
	defer g.Close()
	if ok, link, _ := g.GetCellHyperLink("Copy", "C1"); !ok || link != "https://example.com" {
		t.Errorf("the copy lost its hyperlink: %v %q", ok, link)
	}
}

func TestDroppedByCopyMatchesBothForms(t *testing.T) {
	rels := `<Relationships><Relationship Id="rId1" Target="../drawings/drawing1.xml" Type="http://x/relationships/drawing"></Relationship>` +
		`<Relationship Id="rId2" Type="http://x/relationships/table" Target="../tables/table1.xml"/>` +
		`<Relationship Id="rId3" Type="http://x/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>` +
		`<Relationship Id="rId4" Type="http://x/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>`
	want := `<Relationships><Relationship Id="rId3" Type="http://x/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></Relationships>`
	if got := string(droppedByCopy.ReplaceAll([]byte(rels), nil)); got != want {
		t.Errorf("got %s", got)
	}
}
