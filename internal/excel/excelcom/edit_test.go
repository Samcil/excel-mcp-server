//go:build windows

package excelcom

import (
	"bytes"
	"errors"
	"image/png"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	ole "github.com/go-ole/go-ole"
	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
	"office-mcp/internal/store"
)

func cellsOf(t *testing.T, wb excel.Workbook, sheet, rng string) []excel.Cell {
	t.Helper()
	return readGrid(t, wb, sheet, excel.MustParseRect(rng), excel.Values|excel.Formulas).Cells
}

func TestEditAndSave(t *testing.T) {
	requireExcel(t)
	path := fixtureRaw(t, t.TempDir())
	wb, closeFn, err := New().Open(ctx, path, store.Writable)
	if err != nil {
		t.Fatal(err)
	}
	w := wb.(*Workbook)
	must := func(err error) {
		t.Helper()
		if err != nil {
			closeFn()
			t.Fatal(err)
		}
	}
	data, err := w.Sheet(ctx, "Data")
	must(err)
	ed := data.(*Sheet)

	must(ed.Write(ctx, 4, 20, [][]any{{"old"}}))
	must(ed.Write(ctx, 5, 21, [][]any{{"keep"}}))
	// Ragged: the second row is shorter, so E21 must be left alone.
	must(ed.Write(ctx, 1, 20, [][]any{
		{1.5, "00123", "=C2+1", nil, true},
		{2, "TRUE", "1/2"},
	}))
	got, err := ed.ReplaceFormulas(ctx, excel.MustParseRect("D2:D6"), func(f string) (string, bool) {
		return f[:len(f)-1] + "3", true // =C2*2 -> =C2*3
	})
	must(err)
	if want := []string{"D2", "D3", "D4", "D5", "D6"}; !slices.Equal(got, want) {
		t.Errorf("ReplaceFormulas changed %v, want %v", got, want)
	}
	// Arrays cannot be rewritten cell by cell: a legacy array over two rows,
	// and a dynamic array spilling from J2 to J4.
	must(w.s.do(ctx, func() error {
		ws, err := w.s.worksheet("Data")
		if err != nil {
			return err
		}
		defer ws.Release()
		if err := withRange(ws, "H2:H3", func(r *ole.IDispatch) error { return put(r, "FormulaArray", "=C2:C3*2") }); err != nil {
			return err
		}
		return withRange(ws, "J2", func(r *ole.IDispatch) error { return put(r, "Formula2", "=SEQUENCE(3)") })
	}))
	got, err = ed.ReplaceFormulas(ctx, excel.MustParseRect("H2:J4"), func(f string) (string, bool) {
		next := strings.NewReplacer("*2", "*3", "(3)", "(4)").Replace(f)
		return next, next != f
	})
	must(err)
	if want := []string{"H2", "J2", "H3"}; !slices.Equal(got, want) {
		t.Errorf("ReplaceFormulas on arrays changed %v, want %v", got, want)
	}
	bold := true
	fill := "#FFCC00"
	must(ed.SetStyle(ctx, excel.MustParseRect("A1:B1"), &excel.CellStyle{
		Font: &excel.FontStyle{Bold: &bold},
		Fill: &excel.FillStyle{Color: []string{fill}},
	}))
	must(ed.SetColumnWidth(ctx, 1, 2, 18))
	must(ed.SetRowHeight(ctx, 1, 1, 24))
	must(ed.Write(ctx, 1, 30, [][]any{{"Key", "Amount"}, {"a", 1}, {"b", 2}}))
	must(ed.AddTable(ctx, excel.MustParseRect("A30:B32"), "Amounts"))
	must(ed.Write(ctx, 1, 33, [][]any{{"c", 3}}))
	resizer, ok := data.(excel.TableResizer)
	if !ok {
		closeFn()
		t.Fatal("the excel backend cannot resize tables")
	}
	must(resizer.ResizeTable(ctx, "amounts", excel.MustParseRect("A30:B33")))
	if err := resizer.ResizeTable(ctx, "Amounts", excel.MustParseRect("A30:C33")); err == nil {
		t.Error("changing a table's columns should be refused")
	}
	if err := resizer.ResizeTable(ctx, "Nope", excel.MustParseRect("A30:B33")); !errors.Is(err, excel.ErrNotFound) {
		t.Errorf("ResizeTable(missing) = %v, want ErrNotFound", err)
	}
	must(ed.Write(ctx, 4, 30, [][]any{{"K2"}, {"x"}}))
	must(ed.AddTable(ctx, excel.MustParseRect("D30:D31"), "Doomed"))
	must(ed.DeleteTable(ctx, "Doomed"))
	if err := ed.DeleteTable(ctx, "Nope"); !errors.Is(err, excel.ErrNotFound) {
		t.Errorf("DeleteTable(missing) = %v, want ErrNotFound", err)
	}
	must(ed.Clear(ctx, excel.MustParseRect("B17"), false))

	calc, err := w.Sheet(ctx, "Calc")
	must(err)
	must(calc.(*Sheet).InsertRows(ctx, 1, 1))

	must(w.AddSheet(ctx, "New", ""))
	must(w.AddSheet(ctx, "First", "Data"))
	must(w.RenameSheet(ctx, "New", "Renamed"))
	must(w.CopySheet(ctx, "Calc", "Calc2"))
	must(w.MoveSheet(ctx, "Renamed", 1))
	must(w.SetVisibility(ctx, "Calc2", excel.Hidden))
	must(w.DeleteSheet(ctx, "First"))
	if err := w.AddSheet(ctx, "Data", ""); err == nil {
		t.Error("AddSheet of an existing name succeeded")
	}

	if err := w.SetName(ctx, excel.DefinedName{Name: "rate", RefersTo: "Data!$B$3"}, false); err == nil {
		t.Error("SetName without replace overwrote an existing name")
	}
	must(w.SetName(ctx, excel.DefinedName{Name: "rate", RefersTo: "Data!$B$3"}, true))
	must(w.SetName(ctx, excel.DefinedName{Name: "fresh", RefersTo: "=Calc!$A$2", Scope: "Calc", Comment: "new"}, false))
	must(w.DeleteName(ctx, "local", "Calc"))
	if err := w.DeleteName(ctx, "local", "Calc"); !errors.Is(err, excel.ErrNotFound) {
		t.Errorf("DeleteName(missing) = %v, want ErrNotFound", err)
	}
	must(w.Save(ctx))
	closeFn()

	// Check the saved file with the independent backend.
	ref := openXLSX(t, path)
	sheets, err := ref.Sheets(ctx)
	if err != nil {
		t.Fatal(err)
	}
	var order []string
	var tables []string
	for _, s := range sheets {
		order = append(order, s.Name)
		if s.Name == "Calc2" && s.Visibility != excel.Hidden {
			t.Error("Calc2 is not hidden")
		}
		for _, tb := range s.Tables {
			tables = append(tables, tb.Name+"@"+tb.Range)
		}
	}
	if want := []string{"Renamed", "Data", "Calc", "Calc2", "My Sheet", "Hidden"}; !slices.Equal(order, want) {
		t.Errorf("sheet order %v, want %v", order, want)
	}
	if want := []string{"Amounts@A30:B33"}; !slices.Equal(tables, want) {
		t.Errorf("tables %v, want %v", tables, want)
	}

	row20 := cellsOf(t, ref, "Data", "A20:E21")
	want := []excel.Cell{
		{Value: "1.5", Kind: excel.Number}, {Value: "00123", Kind: excel.Text}, {Value: "21", Kind: excel.Number, Formula: "=C2+1"}, {}, {Value: "TRUE", Kind: excel.Bool},
		{Value: "2", Kind: excel.Number}, {Value: "TRUE", Kind: excel.Text}, {Value: "1/2", Kind: excel.Text}, {}, {Value: "keep", Kind: excel.Text},
	}
	for i := range want {
		if row20[i] != want[i] {
			t.Errorf("written cell %d = %s, want %s", i, describe(row20[i]), describe(want[i]))
		}
	}
	if d := cellsOf(t, ref, "Data", "D2:D3"); d[0].Formula != "=C2*3" || d[1].Formula != "=C3*3" || d[1].Value != "90" {
		t.Errorf("replaced formulas = %s %s", describe(d[0]), describe(d[1]))
	}
	if h := cellsOf(t, ref, "Data", "H2:H3"); h[0].Formula != "=C2:C3*3" || h[1].Formula != "=C2:C3*3" || h[0].Value != "60" || h[1].Value != "90" {
		t.Errorf("legacy array after replace = %s %s", describe(h[0]), describe(h[1]))
	}
	if j := cellsOf(t, ref, "Data", "J2:J5"); j[3].Value != "4" {
		t.Errorf("dynamic array after replace no longer spills to J5: %s", describe(j[3]))
	}
	if d := cellsOf(t, ref, "Data", "D30:D31"); d[0].Value != "K2" || d[1].Value != "x" {
		t.Errorf("DeleteTable cleared the table's cells: %s %s", describe(d[0]), describe(d[1]))
	}
	if c := cellsOf(t, ref, "Data", "B17"); c[0].Kind != excel.Empty {
		t.Errorf("B17 not cleared: %s", describe(c[0]))
	}
	if c := cellsOf(t, ref, "Calc", "A2"); c[0].Value != "5" {
		t.Errorf("Calc!A2 after InsertRows = %s, want 5", describe(c[0]))
	}

	names, err := ref.Names(ctx)
	if err != nil {
		t.Fatal(err)
	}
	byKey := map[string]excel.DefinedName{}
	for _, n := range names {
		byKey[n.Scope+"!"+n.Name] = n
	}
	if n := byKey["!rate"]; n.RefersTo != "Data!$B$3" {
		t.Errorf("rate = %+v, want Data!$B$3", n)
	}
	if n := byKey["Calc!fresh"]; n.RefersTo != "Calc!$A$2" || n.Comment != "new" {
		t.Errorf("fresh = %+v", n)
	}
	if _, ok := byKey["Calc!local"]; ok {
		t.Error("local was not deleted")
	}

	f, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	styleID, _ := f.GetCellStyle("Data", "A1")
	st, _ := f.GetStyle(styleID)
	if st == nil || st.Font == nil || !st.Font.Bold || len(st.Fill.Color) == 0 || st.Fill.Color[0] != "FFCC00" {
		t.Errorf("A1 style = %+v", st)
	}
	if wdt, _ := f.GetColWidth("Data", "A"); wdt < 17 || wdt > 19 {
		t.Errorf("column A width = %v, want about 18", wdt)
	}
}

// TestWorkbookNameShadowedBySheetName covers Names("x") returning the active
// sheet's local x even when a workbook-level x exists.
func TestWorkbookNameShadowedBySheetName(t *testing.T) {
	requireExcel(t)
	path := fixtureRaw(t, t.TempDir())
	wb, closeFn, err := New().Open(ctx, path, store.Writable)
	if err != nil {
		t.Fatal(err)
	}
	defer closeFn()
	w := wb.(*Workbook)
	if err := w.SetName(ctx, excel.DefinedName{Name: "dup", RefersTo: "Data!$B$2"}, false); err != nil {
		t.Fatal(err)
	}
	if err := w.SetName(ctx, excel.DefinedName{Name: "dup", RefersTo: "Data!$B$3", Scope: "Data"}, false); err != nil {
		t.Fatal(err)
	}
	if err := w.s.do(ctx, func() error {
		ws, err := w.s.worksheet("Data")
		if err != nil {
			return err
		}
		defer ws.Release()
		return call(ws, "Activate")
	}); err != nil {
		t.Fatal(err)
	}
	if err := w.SetName(ctx, excel.DefinedName{Name: "dup", RefersTo: "Data!$B$4"}, false); err == nil {
		t.Error("SetName without replace rebound the workbook-level name")
	}
	if err := w.SetName(ctx, excel.DefinedName{Name: "dup", RefersTo: "Data!$B$5"}, true); err != nil {
		t.Fatal(err)
	}
	if got := dupNames(t, w); !slices.Equal(got, []string{"!Data!$B$5", "Data!Data!$B$3"}) {
		t.Errorf("after replacing the workbook-level dup: %v", got)
	}
	if err := w.DeleteName(ctx, "dup", ""); err != nil {
		t.Fatalf("DeleteName of the workbook-level name: %v", err)
	}
	if got := dupNames(t, w); !slices.Equal(got, []string{"Data!Data!$B$3"}) {
		t.Errorf("dup names left %v, want only Data's", got)
	}
}

// dupNames lists the names called dup as scope!refersTo, sorted.
func dupNames(t *testing.T, w *Workbook) []string {
	t.Helper()
	names, err := w.Names(ctx)
	if err != nil {
		t.Fatal(err)
	}
	var out []string
	for _, n := range names {
		if n.Name == "dup" {
			out = append(out, n.Scope+"!"+n.RefersTo)
		}
	}
	slices.Sort(out)
	return out
}

func TestAttachToRunningExcel(t *testing.T) {
	requireExcel(t)
	path := fixtureRaw(t, t.TempDir())
	if _, _, err := New().Attach(ctx, path, store.Exact); !errors.Is(err, store.ErrNotOpen) {
		t.Fatalf("Attach before anyone opened it: %v, want ErrNotOpen", err)
	}

	// Stand in for the user's Excel: a private instance this package then
	// forgets it owns.
	user, err := newSession(path, true)
	if err != nil {
		t.Fatal(err)
	}
	user.mode = store.Writable
	if err := user.launch(ctx); err != nil {
		user.close()
		t.Fatal(err)
	}
	defer user.close()
	ownedPIDs.Delete(user.pid)
	// A user's Excel draws; the private launch turned drawing off.
	if err := user.do(ctx, func() error { return put(user.app, "ScreenUpdating", true) }); err != nil {
		t.Fatal(err)
	}

	wb, release, err := New().Attach(ctx, path, store.Exact)
	if err != nil {
		t.Fatalf("Attach: %v", err)
	}
	if got := cellsOf(t, wb, "Data", "A1")[0].Value; got != "Label" {
		t.Errorf("A1 through Attach = %q", got)
	}
	sh, _ := wb.Sheet(ctx, "Data")
	if err := sh.(excel.SheetEditor).Write(ctx, 1, 40, [][]any{{"from attach"}}); err != nil {
		t.Fatal(err)
	}
	pic, err := sh.(excel.PictureTaker).Picture(ctx, excel.MustParseRect("A1:C9"))
	if err != nil {
		t.Fatalf("Picture through Attach: %v", err)
	}
	assertDrawn(t, pic)
	release()

	// The user's Excel must still be running and see the edit.
	var seen string
	err = user.do(ctx, func() error {
		ws, err := user.worksheet("Data")
		if err != nil {
			return err
		}
		defer ws.Release()
		return withRange(ws, "A40", func(r *ole.IDispatch) error {
			seen, err = getString(r, "Value2")
			return err
		})
	})
	if err != nil {
		t.Fatalf("user's Excel no longer answers after release: %v", err)
	}
	if seen != "from attach" {
		t.Errorf("user's Excel shows %q in A40", seen)
	}

	// A private instance of this package is never attached to.
	ownedPIDs.Store(user.pid, struct{}{})
	if _, _, err := New().Attach(ctx, path, store.Exact); !errors.Is(err, store.ErrNotOpen) {
		t.Errorf("Attach found a private instance: %v", err)
	}
}

func TestSamePath(t *testing.T) {
	for _, c := range []struct {
		name, path    string
		likely, exact bool
	}{
		{`C:\Work\Book.xlsx`, `c:\work\book.xlsx`, true, true},
		{`C:\Work\Book.xlsx`, `C:\Other\Book.xlsx`, false, false},
		// No sync mapping resolves these URLs: the file-and-folder match is
		// good enough to read through, never to edit through.
		{"https://example.sharepoint.com/personal/me/Documents/Work/Model%20A.xlsm", `D:\Sync\Work\Model A.xlsm`, true, false},
		{"https://example.sharepoint.com/personal/me/Documents/Other/Model%20A.xlsm", `D:\Sync\Work\Model A.xlsm`, false, false},
	} {
		if got := samePath(c.name, c.path, store.Likely); got != c.likely {
			t.Errorf("samePath(%q, %q, Likely) = %v", c.name, c.path, got)
		}
		if got := samePath(c.name, c.path, store.Exact); got != c.exact {
			t.Errorf("samePath(%q, %q, Exact) = %v", c.name, c.path, got)
		}
	}
}

func featuresFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	for r := 1; r <= 30; r++ {
		must(f.SetCellValue("Sheet1", excel.CellName(1, r), r))
	}
	must(f.SetCellValue("Sheet1", "B2", "Title"))
	must(f.MergeCell("Sheet1", "B2", "D3"))
	must(f.MergeCell("Sheet1", "F10", "G10"))
	must(f.AddComment("Sheet1", excelize.Comment{Cell: "A5", Author: "Sam", Paragraph: []excelize.RichTextRun{{Text: "check this"}}}))
	must(f.SetCellHyperLink("Sheet1", "A6", "https://example.com", "External"))
	dv := excelize.NewDataValidation(true)
	dv.Sqref = "C10:C12"
	must(dv.SetDropList([]string{"yes", "no"}))
	must(f.AddDataValidation("Sheet1", dv))
	red, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Color: "FF0000"}})
	must(err)
	must(f.SetConditionalFormat("Sheet1", "A1:A30", []excelize.ConditionalFormatOptions{{Type: "cell", Criteria: ">", Format: &red, Value: "20"}}))
	must(f.SetPanes("Sheet1", &excelize.Panes{Freeze: true, YSplit: 1, TopLeftCell: "A2", ActivePane: "bottomLeft"}))
	path := filepath.Join(t.TempDir(), "features.xlsx")
	must(f.SaveAs(path))
	return path
}

func TestFeatures(t *testing.T) {
	requireExcel(t)
	wb := openExcel(t, featuresFixture(t), store.ReadOnly)
	sh, err := wb.Sheet(ctx, "Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	f, err := sh.(excel.FeatureReader).Features(ctx)
	if err != nil {
		t.Fatal(err)
	}
	var merges []string
	for _, m := range f.MergedCells {
		merges = append(merges, m.Range+"="+m.Value)
	}
	slices.Sort(merges)
	if want := []string{"B2:D3=Title", "F10:G10="}; !slices.Equal(merges, want) {
		t.Errorf("merges %v, want %v", merges, want)
	}
	if len(f.Comments) != 1 || f.Comments[0].Cell != "A5" || !bytes.Contains([]byte(f.Comments[0].Text), []byte("check this")) {
		t.Errorf("comments %+v", f.Comments)
	}
	if len(f.Hyperlinks) != 1 || f.Hyperlinks[0].Cell != "A6" || strings.TrimSuffix(f.Hyperlinks[0].Address, "/") != "https://example.com" {
		t.Errorf("hyperlinks %+v", f.Hyperlinks)
	}
	if len(f.DataValidations) != 1 || f.DataValidations[0].Type != "list" || f.DataValidations[0].Range != "C10:C12" {
		t.Errorf("validations %+v", f.DataValidations)
	}
	if len(f.ConditionalFormats) != 1 || f.ConditionalFormats[0].Type != "cellIs" || f.ConditionalFormats[0].Operator != "greaterThan" {
		t.Errorf("conditional formats %+v", f.ConditionalFormats)
	}
	if f.FreezePanes == nil || f.FreezePanes.FrozenRows != 1 || f.FreezePanes.FrozenCols != 0 {
		t.Errorf("freeze panes %+v (unsupported %v)", f.FreezePanes, f.Unsupported)
	}
	t.Logf("unsupported=%v truncated=%v", f.Unsupported, f.Truncated)
}

func TestPicture(t *testing.T) {
	requireExcel(t)
	wb := openExcel(t, fixtureRaw(t, t.TempDir()), store.ReadOnly)
	sh, err := wb.Sheet(ctx, "Data")
	if err != nil {
		t.Fatal(err)
	}
	clipboardMu.Lock()
	restoreClipboard("user text on the clipboard", true)
	clipboardMu.Unlock()

	data, err := sh.(excel.PictureTaker).Picture(ctx, excel.MustParseRect("A1:C9"))
	if err != nil {
		t.Fatal(err)
	}
	assertDrawn(t, data)
	clipboardMu.Lock()
	text, ok, _ := clipboardText()
	clipboardMu.Unlock()
	if !ok || text != "user text on the clipboard" {
		t.Errorf("clipboard text after Picture = %q (present %v)", text, ok)
	}
}

// assertDrawn checks data is a PNG with visible content: a blank export (Excel
// drew nothing) is a single colour, while cells and gridlines are not.
func assertDrawn(t *testing.T, data []byte) {
	t.Helper()
	img, err := png.Decode(bytes.NewReader(data))
	if err != nil {
		t.Fatalf("not a valid PNG: %v", err)
	}
	b := img.Bounds()
	if b.Dx() < 50 || b.Dy() < 50 {
		t.Errorf("picture is only %dx%d", b.Dx(), b.Dy())
	}
	colours := map[[4]uint32]bool{}
	for y := b.Min.Y; y < b.Max.Y; y += 2 {
		for x := b.Min.X; x < b.Max.X; x += 2 {
			r, g, bl, a := img.At(x, y).RGBA()
			colours[[4]uint32{r, g, bl, a}] = true
		}
	}
	if len(colours) < 3 {
		t.Errorf("picture has %d colours; Excel exported a blank image", len(colours))
	}
	t.Logf("PNG %d bytes, %dx%d, %d colours", len(data), b.Dx(), b.Dy(), len(colours))
}

// TestPivotTableMatchesXLSX checks pivot discovery, including the source
// range, which Excel's object model gives in R1C1 and the file in A1.
func TestPivotTableMatchesXLSX(t *testing.T) {
	requireExcel(t)
	f := excelize.NewFile()
	for r, row := range [][]any{{"Region", "Month", "Sales"}, {"N", "Jan", 1}, {"S", "Jan", 2}, {"N", "Feb", 3}} {
		if err := f.SetSheetRow("Sheet1", excel.CellName(1, r+1), &row); err != nil {
			t.Fatal(err)
		}
	}
	err := f.AddPivotTable(&excelize.PivotTableOptions{
		Name:            "Pivot1",
		DataRange:       "Sheet1!A1:C4",
		PivotTableRange: "Sheet1!F2:H6",
		Rows:            []excelize.PivotTableField{{Data: "Region"}},
		Data:            []excelize.PivotTableField{{Data: "Sales", Subtotal: "Sum"}},
	})
	if err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "pivot.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()

	pivots := func(wb excel.Workbook) []excel.PivotTable {
		sheets, err := wb.Sheets(ctx)
		if err != nil {
			t.Fatal(err)
		}
		return sheets[0].PivotTables
	}
	got, want := pivots(openExcel(t, path, store.ReadOnly)), pivots(openXLSX(t, path))
	if len(got) != 1 || len(want) != 1 {
		t.Fatalf("pivots: excel %+v, xlsx %+v", got, want)
	}
	gs, gr, gerr := excel.ParseSheetRef(got[0].SourceRange)
	ws, wr, werr := excel.ParseSheetRef(want[0].SourceRange)
	if gerr != nil || werr != nil || gs != ws || gr != wr {
		t.Errorf("source: excel %q, xlsx %q", got[0].SourceRange, want[0].SourceRange)
	}
	if got[0].Name != want[0].Name || !slices.Equal(got[0].RowFields, want[0].RowFields) {
		t.Errorf("excel %+v\nxlsx %+v", got[0], want[0])
	}
	t.Logf("excel %+v", got[0])
}

func chartFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for r, row := range [][]any{{"Month", "Sales"}, {"Jan", 10}, {"Feb", 20}, {"Mar", 15}} {
		if err := f.SetSheetRow("Sheet1", excel.CellName(1, r+1), &row); err != nil {
			t.Fatal(err)
		}
	}
	err := f.AddChart("Sheet1", "D2", &excelize.Chart{
		Type:   excelize.Line,
		Title:  excelize.ChartTitle{Paragraph: []excelize.RichTextRun{{Text: "Sales by month"}}},
		Series: []excelize.ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"}},
	})
	if err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "chart.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

// TestChartsThroughExcel checks the route .xlsb takes (asking Excel) against
// the package reader on the same file.
func TestChartsThroughExcel(t *testing.T) {
	requireExcel(t)
	path := chartFixture(t)
	wb := openExcel(t, path, store.ReadOnly)
	var viaExcel []excel.Chart
	if err := wb.s.do(ctx, func() error {
		var err error
		viaExcel, err = wb.comCharts()
		return err
	}); err != nil {
		t.Fatal(err)
	}
	viaPackage, err := wb.Charts(ctx)
	if err != nil {
		t.Fatal(err)
	}
	if len(viaExcel) != 1 || len(viaPackage) != 1 {
		t.Fatalf("charts: excel %d, package %d", len(viaExcel), len(viaPackage))
	}
	a, b := viaExcel[0], viaPackage[0]
	if a.Sheet != b.Sheet || a.Type != b.Type || a.Title != b.Title || len(a.Series) != len(b.Series) {
		t.Fatalf("excel %+v\npackage %+v", a, b)
	}
	sa, sb := a.Series[0], b.Series[0]
	if sa.NameRef != sb.NameRef || sa.CategoriesRef != sb.CategoriesRef || sa.ValuesRef != sb.ValuesRef || sa.Name != "Sales" {
		t.Errorf("series: excel %+v, package %+v", sa, sb)
	}
	if a.Anchor.IsZero() {
		t.Error("no anchor from Excel")
	}
}

func TestVBAWithoutProject(t *testing.T) {
	requireExcel(t)
	wb := openExcel(t, fixtureRaw(t, t.TempDir()), store.ReadOnly)
	if _, err := wb.VBA(ctx); !errors.Is(err, ooxml.ErrNoVBA) {
		t.Fatalf("VBA on an .xlsx = %v, want ErrNoVBA", err)
	}
}
