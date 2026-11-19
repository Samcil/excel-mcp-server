//go:build windows

package excelcom

import (
	"context"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"slices"
	"strings"
	"testing"
	"time"

	ole "github.com/go-ole/go-ole"
	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/excel/xlsx"
	"office-mcp/internal/ooxml"
	"office-mcp/internal/store"
)

var ctx = context.Background()

// requireExcel skips tests that need a real Excel, so CI without one passes.
func requireExcel(t *testing.T) {
	t.Helper()
	if os.Getenv("OFFICE_MCP_SKIP_EXCEL") != "" {
		t.Skip("OFFICE_MCP_SKIP_EXCEL is set")
	}
	if !Available() {
		t.Skip("Excel is not registered (HKCR\\Excel.Application)")
	}
}

func openExcel(t *testing.T, path string, mode store.OpenMode) *Workbook {
	t.Helper()
	wb, closeFn, err := New().Open(ctx, path, mode)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(closeFn)
	return wb.(*Workbook)
}

func openXLSX(t *testing.T, path string) *xlsx.Workbook {
	t.Helper()
	wb, err := xlsx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { wb.Close() })
	return wb
}

// fixtureRaw writes, with excelize, a workbook covering every value kind and
// formula shape the two backends must agree on.
func fixtureRaw(t *testing.T, dir string) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	must(f.SetSheetName("Sheet1", "Data"))
	for _, name := range []string{"Calc", "My Sheet", "Hidden"} {
		_, err := f.NewSheet(name)
		must(err)
	}
	must(f.SetSheetVisible("Hidden", false))

	pct, err := f.NewStyle(&excelize.Style{NumFmt: 10}) // 0.00%
	must(err)
	date, err := f.NewStyle(&excelize.Style{NumFmt: 14})
	must(err)
	clock := "h:mm"
	timeStyle, err := f.NewStyle(&excelize.Style{CustomNumFmt: &clock})
	must(err)
	text, err := f.NewStyle(&excelize.Style{NumFmt: 49}) // @
	must(err)

	set := func(cell string, v any) { t.Helper(); must(f.SetCellValue("Data", cell, v)) }
	formula := func(sheet, cell, text string) { t.Helper(); must(f.SetCellFormula(sheet, cell, text)) }
	set("A1", "Label")
	set("B1", "Value")
	set("B2", 0.0219745)
	must(f.SetCellStyle("Data", "B2", "B2", pct))
	set("B3", 45747) // 2025-03-31
	must(f.SetCellStyle("Data", "B3", "B3", date))
	must(f.SetCellStyle("Data", "B4", "B4", text))
	must(f.SetCellStr("Data", "B4", "00123"))
	set("B5", true)
	formula("Data", "B6", "NA()")
	formula("Data", "B7", "1/0")
	for r := 2; r <= 6; r++ {
		set(excel.CellName(3, r), r*10)
	}
	ref, shared := "D2:D6", "shared"
	must(f.SetCellFormula("Data", "D2", "C2*2", excelize.FormulaOpts{Ref: &ref, Type: &shared}))
	formula("Data", "E2", "Calc!A1+1")
	formula("Data", "E3", "'My Sheet'!B2*3")
	set("A9", "Merged title")
	must(f.MergeCell("Data", "A9", "C9"))
	set("B10", 0.75)
	must(f.SetCellStyle("Data", "B10", "B10", timeStyle))
	set("B11", 1234567890123456789.0)
	set("B12", -1.5e-10)
	formula("Data", "B13", `IF(1,"","x")`)
	formula("Data", "B14", `"ab"&"cd"`)
	set("B15", "TRUE")
	set("B16", "1/2")
	set("B17", 3.14159265358979)
	// A merge spanning rows, followed in its last row by a date: SpreadsheetML
	// omits the covered cell, so the date must still land in the right column.
	set("F2", "tall")
	must(f.MergeCell("Data", "F2", "F3"))
	set("G3", 45000)
	must(f.SetCellStyle("Data", "G3", "G3", date))

	must(f.SetCellValue("Calc", "A1", 5))
	formula("Calc", "A2", "SUM(Data!C2:C6)")
	formula("Calc", "A3", "rate*100")
	must(f.SetCellValue("My Sheet", "B2", 7))
	must(f.SetCellValue("Hidden", "A1", "secret"))

	must(f.SetDefinedName(&excelize.DefinedName{Name: "rate", RefersTo: "Data!$B$2"}))
	must(f.SetDefinedName(&excelize.DefinedName{Name: "local", RefersTo: "Calc!$A$1", Scope: "Calc"}))

	path := filepath.Join(dir, "fixture.xlsx")
	must(f.SaveAs(path))
	return path
}

// fixture is fixtureRaw recalculated and saved by Excel, so every formula has
// a cached value and the file is laid out the way Excel writes it.
func fixture(t *testing.T) string {
	t.Helper()
	path := fixtureRaw(t, t.TempDir())
	wb, closeFn, err := New().Open(ctx, path, store.Writable)
	if err != nil {
		t.Fatal(err)
	}
	defer closeFn()
	s := wb.(*Workbook).s
	if err := s.do(ctx, func() error { return call(s.app, "CalculateFull") }); err != nil {
		t.Fatal(err)
	}
	if err := wb.(*Workbook).Save(ctx); err != nil {
		t.Fatal(err)
	}
	return path
}

func diffGrids(a, b *excel.Grid) []string {
	var out []string
	for i := range a.Cells {
		x, y := a.Cells[i], b.Cells[i]
		if x.Value != y.Value || x.Kind != y.Kind || x.Formula != y.Formula {
			col := a.Rect.Col1 + i%a.Rect.Cols()
			row := a.Rect.Row1 + i/a.Rect.Cols()
			out = append(out, excel.CellName(col, row)+": excel="+describe(x)+" xlsx="+describe(y))
		}
	}
	return out
}

func describe(c excel.Cell) string {
	return "{" + c.Kind.String() + " " + quote(c.Value) + " " + quote(c.Formula) + "}"
}

func quote(s string) string { return `"` + s + `"` }

func TestReadMatchesXLSXBackend(t *testing.T) {
	requireExcel(t)
	path := fixture(t)

	groups, err := mustPackage(t, path).SharedGroups("Data")
	if err != nil || len(groups) == 0 {
		t.Fatalf("fixture lost its shared formulas after Excel saved it (groups=%v, err=%v)", groups, err)
	}

	com := openExcel(t, path, store.ReadOnly)
	ref := openXLSX(t, path)

	comSheets, err := com.Sheets(ctx)
	if err != nil {
		t.Fatal(err)
	}
	refSheets, err := ref.Sheets(ctx)
	if err != nil {
		t.Fatal(err)
	}
	if len(comSheets) != len(refSheets) {
		t.Fatalf("sheets: excel %d, xlsx %d", len(comSheets), len(refSheets))
	}
	cells := 0
	for i, rs := range refSheets {
		cs := comSheets[i]
		if cs.Name != rs.Name || cs.Visibility != rs.Visibility || cs.IsChart != rs.IsChart {
			t.Errorf("sheet %d: excel %+v, xlsx %+v", i+1, cs, rs)
		}
		if cs.UsedRange != rs.UsedRange {
			t.Errorf("sheet %s used range: excel %s, xlsx %s", rs.Name, cs.UsedRange, rs.UsedRange)
		}
		want := excel.Values | excel.Formulas
		a := readGrid(t, com, rs.Name, rs.UsedRange, want)
		b := readGrid(t, ref, rs.Name, rs.UsedRange, want)
		for _, d := range diffGrids(a, b) {
			t.Errorf("%s!%s", rs.Name, d)
		}
		cells += len(a.Cells)
		agreeOnDates(t, com, rs.Name, rs.UsedRange)
	}
	t.Logf("compared %d cells across %d sheets", cells, len(refSheets))

	// Spot-check the cases the comparison exists for.
	g := readGrid(t, com, "Data", excel.MustParseRect("B2:B17"), excel.Values|excel.Formulas)
	for cell, want := range map[string]excel.Cell{
		"B2":  {Value: "0.0219745", Kind: excel.Number},
		"B3":  {Value: "2025-03-31", Kind: excel.Date},
		"B4":  {Value: "00123", Kind: excel.Text},
		"B5":  {Value: "TRUE", Kind: excel.Bool},
		"B6":  {Value: "#N/A", Kind: excel.Error, Formula: "=NA()"},
		"B7":  {Value: "#DIV/0!", Kind: excel.Error, Formula: "=1/0"},
		"B10": {Value: "1899-12-30T18:00:00", Kind: excel.Date},
		"B13": {Formula: `=IF(1,"","x")`},
		"B15": {Value: "TRUE", Kind: excel.Text},
	} {
		col, row, _ := excel.ParseCell(cell)
		if got := *g.At(col, row); got != want {
			t.Errorf("%s = %s, want %s", cell, describe(got), describe(want))
		}
	}
}

// agreeOnDates checks that the one-call SpreadsheetML route and the
// number-format fallback mark exactly the same cells as dates.
func agreeOnDates(t *testing.T, wb *Workbook, sheet string, r excel.Rect) {
	t.Helper()
	if r.IsZero() {
		return
	}
	var viaXML, viaFormat []bool
	err := wb.s.do(ctx, func() error {
		ws, err := wb.s.worksheet(sheet)
		if err != nil {
			return err
		}
		defer ws.Release()
		return withRange(ws, r.String(), func(rng *ole.IDispatch) error {
			g := excel.NewGrid(r)
			values, err := bulk(rng, "Value2", g)
			if err != nil {
				return err
			}
			defer values.release()
			if viaXML, err = dateCellsXML(rng, r); err != nil {
				return err
			}
			viaFormat, err = dateCellsByFormat(rng, r, values)
			if err != nil {
				return err
			}
			// Only numeric cells matter; the XML route also types empty ones.
			for i := range viaXML {
				if _, ok := scalarFloat(&values.cells[(i%r.Cols())*r.Rows()+i/r.Cols()]); !ok {
					viaXML[i], viaFormat[i] = false, false
				}
			}
			return nil
		})
	})
	if err != nil {
		t.Fatal(err)
	}
	dates := 0
	for i := range viaXML {
		if viaXML[i] != viaFormat[i] {
			t.Errorf("%s!%s: SpreadsheetML says date=%v, number format says %v", sheet,
				excel.CellName(r.Col1+i%r.Cols(), r.Row1+i/r.Cols()), viaXML[i], viaFormat[i])
		}
		if viaXML[i] {
			dates++
		}
	}
	t.Logf("%s!%s: both date routes agree (%d date cells)", sheet, r, dates)
}

func TestSpreadsheetMLDates(t *testing.T) {
	doc := `<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet><Table>
<Row><Cell><Data ss:Type="Number">1</Data></Cell><Cell><Data ss:Type="DateTime">2025-03-31T00:00:00.000</Data></Cell></Row>
<Row ss:Index="3"><Cell ss:MergeAcross="1"><Data ss:Type="String">m</Data></Cell><Cell><Data ss:Type="DateTime">1899-12-31T18:00:00.000</Data></Cell></Row>
<Row><Cell ss:Index="2"><Data ss:Type="DateTime">2025-01-01T00:00:00.000</Data></Cell></Row>
<Row ss:Span="1"><Cell><Data ss:Type="DateTime">2025-02-01T00:00:00.000</Data></Cell></Row>
<Row><Cell ss:Index="3"><Data ss:Type="DateTime">2025-04-01T00:00:00.000</Data></Cell></Row>
</Table></Worksheet></Workbook>`
	got, err := spreadsheetMLDates(doc, 7, 3)
	if err != nil {
		t.Fatal(err)
	}
	want := []bool{
		false, true, false,
		false, false, false,
		false, false, true,
		false, true, false,
		true, false, false, // a Row with ss:Span="1" stands for this row
		true, false, false, // and this one
		false, false, true,
	}
	if !slices.Equal(got, want) {
		t.Errorf("got %v, want %v", got, want)
	}
}

func mustPackage(t *testing.T, path string) *ooxml.Package {
	t.Helper()
	p, err := ooxml.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	return p
}

func readGrid(t *testing.T, wb excel.Workbook, sheet string, r excel.Rect, want excel.Want) *excel.Grid {
	t.Helper()
	sh, err := wb.Sheet(ctx, sheet)
	if err != nil {
		t.Fatal(err)
	}
	g, err := sh.Read(ctx, r, want)
	if err != nil {
		t.Fatalf("%s %s: %v", wb.Backend(), sheet, err)
	}
	return g
}

func TestNamesMatchXLSXBackend(t *testing.T) {
	requireExcel(t)
	path := fixture(t)
	got, err := openExcel(t, path, store.ReadOnly).Names(ctx)
	if err != nil {
		t.Fatal(err)
	}
	want, err := openXLSX(t, path).Names(ctx)
	if err != nil {
		t.Fatal(err)
	}
	index := func(ns []excel.DefinedName) map[string]excel.DefinedName {
		m := map[string]excel.DefinedName{}
		for _, n := range ns {
			m[n.Scope+"!"+n.Name] = n
		}
		return m
	}
	g, w := index(got), index(want)
	for k, wn := range w {
		if gn, ok := g[k]; !ok || gn != wn {
			t.Errorf("name %s: excel %+v, xlsx %+v", k, gn, wn)
		}
	}
	if len(g) != len(w) {
		t.Errorf("excel has %d names, xlsx %d", len(g), len(w))
	}
}

func TestDisplayText(t *testing.T) {
	requireExcel(t)
	wb := openExcel(t, fixture(t), store.ReadOnly)
	g := readGrid(t, wb, "Data", excel.MustParseRect("B2:B4"), excel.Values|excel.Display)
	if d := g.Cells[0].Display; d != "2.20%" {
		t.Errorf("B2 display = %q, want 2.20%%", d)
	}
	if d := g.Cells[2].Display; d != "00123" {
		t.Errorf("B4 display = %q, want 00123", d)
	}
}

// excelProcesses counts running EXCEL.EXE processes.
func excelProcesses(t *testing.T) int {
	t.Helper()
	out, err := exec.Command("tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH").Output()
	if err != nil {
		t.Fatal(err)
	}
	return strings.Count(strings.ToUpper(string(out)), `"EXCEL.EXE"`)
}

func waitForProcesses(t *testing.T, want int) int {
	t.Helper()
	got := excelProcesses(t)
	for deadline := time.Now().Add(20 * time.Second); got != want && time.Now().Before(deadline); {
		time.Sleep(250 * time.Millisecond)
		got = excelProcesses(t)
	}
	return got
}

func TestNoOrphanExcel(t *testing.T) {
	requireExcel(t)
	path := fixtureRaw(t, t.TempDir())
	before := excelProcesses(t)
	for _, mode := range []store.OpenMode{store.ReadOnly, store.Recalculate, store.Writable} {
		wb, closeFn, err := New().Open(ctx, path, mode)
		if err != nil {
			t.Fatalf("mode %d: %v", mode, err)
		}
		if during := excelProcesses(t); during != before+1 {
			t.Errorf("mode %d: %d Excel processes while open, want %d", mode, during, before+1)
		}
		// Use it, so references are obtained and must be released.
		readGrid(t, wb, "Data", excel.MustParseRect("A1:E9"), excel.Values|excel.Formulas|excel.Display)
		if _, err := wb.(*Workbook).Sheets(ctx); err != nil {
			t.Fatal(err)
		}
		closeFn()
		if after := waitForProcesses(t, before); after != before {
			t.Fatalf("mode %d: %d Excel processes after close, want %d", mode, after, before)
		}
	}
	if n := forcedKills.Load(); n != 0 {
		t.Fatalf("%d Excel processes had to be terminated: a COM reference leaked", n)
	}
	t.Logf("EXCEL.EXE count before=%d, after every open/close=%d, forced kills=0", before, before)
}

func TestCancelledContextReturnsPromptly(t *testing.T) {
	requireExcel(t)
	path := fixtureRaw(t, t.TempDir())
	before := excelProcesses(t)
	c, cancel := context.WithTimeout(ctx, 300*time.Millisecond)
	defer cancel()
	start := time.Now()
	_, _, err := New().Open(c, path, store.ReadOnly)
	if elapsed := time.Since(start); elapsed > 2*time.Second {
		t.Errorf("Open took %v after its context ended", elapsed)
	}
	if !errors.Is(err, context.DeadlineExceeded) {
		t.Fatalf("got %v, want DeadlineExceeded (Excel started unusually fast?)", err)
	}
	// The abandoned Excel must still be cleaned up in the background.
	if after := waitForProcesses(t, before); after != before {
		t.Fatalf("%d Excel processes after a cancelled open, want %d", after, before)
	}
}

func TestOpenMissingFile(t *testing.T) {
	requireExcel(t)
	_, _, err := New().Open(ctx, filepath.Join(t.TempDir(), "nope.xlsx"), store.ReadOnly)
	if !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("got %v, want ErrNotExist", err)
	}
}

// TestPasswordProtectedFileFailsFast guards against Excel's password dialog,
// which in a hidden instance would block the open for ever.
func TestPasswordProtectedFileFailsFast(t *testing.T) {
	requireExcel(t)
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetCellValue("Sheet1", "A1", 1); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "locked.xlsx")
	if err := f.SaveAs(path, excelize.Options{Password: "secret"}); err != nil {
		t.Fatal(err)
	}
	before := excelProcesses(t)
	c, cancel := context.WithTimeout(ctx, 60*time.Second)
	defer cancel()
	_, _, err := New().Open(c, path, store.ReadOnly)
	if err == nil || !strings.Contains(strings.ToLower(err.Error()), "password") {
		t.Fatalf("got %v, want a password error", err)
	}
	if after := waitForProcesses(t, before); after != before {
		t.Fatalf("%d Excel processes after a refused open, want %d", after, before)
	}
}

func TestReadOnlyRefusesSave(t *testing.T) {
	requireExcel(t)
	wb := openExcel(t, fixtureRaw(t, t.TempDir()), store.ReadOnly)
	if err := wb.Save(ctx); err == nil {
		t.Fatal("Save on a read-only workbook succeeded")
	}
}
