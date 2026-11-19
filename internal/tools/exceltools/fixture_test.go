package exceltools

import (
	"archive/zip"
	"bytes"
	"context"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

var ctx = context.Background()

func newEnv(t *testing.T) *tool.Env {
	t.Helper()
	s := store.New(store.Options{})
	t.Cleanup(s.Close)
	return &tool.Env{Store: s, PageCells: 4000}
}

const fixtureRows = 51 // Calc rows 2..51

// modelFixture writes a small model:
//
//	Inputs   A1 rate, B1 0.05 (name "rate"); A2 start, B2 100
//	Calc     B2 =Inputs!B2; B3:B51 =B2*(1+rate) (shared, a recurrence);
//	         C2:C51 =B2*rate (shared); D2 =_xll.Spline(B2) (add-in)
//	Summary  B1 =SUM(Calc!C2:C51); B2 =Calc!B51; B3 =1/0 saved as #DIV/0!
//	Scratch  hidden; Settings veryHidden
//
// plus a broken name, a name over empty cells, features on several sheets,
// and a chart of Calc!B2:B51.
func modelFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	must(f.SetSheetName("Sheet1", "Inputs"))
	for _, n := range []string{"Calc", "Summary", "Scratch", "Settings"} {
		_, err := f.NewSheet(n)
		must(err)
	}
	must(f.SetSheetRow("Inputs", "A1", &[]any{"rate", 0.05}))
	must(f.SetSheetRow("Inputs", "A2", &[]any{"start", 100}))
	must(f.SetSheetRow("Calc", "A1", &[]any{"year", "balance", "interest", "spline"}))
	for row := 2; row <= fixtureRows; row++ {
		must(f.SetCellValue("Calc", "A"+strconv.Itoa(row), row-1))
	}
	must(f.SetCellFormula("Calc", "B2", "Inputs!B2"))
	shared := excelize.STCellFormulaTypeShared
	ref := "B3:B" + strconv.Itoa(fixtureRows)
	must(f.SetCellFormula("Calc", "B3", "B2*(1+rate)", excelize.FormulaOpts{Type: &shared, Ref: &ref}))
	ref2 := "C2:C" + strconv.Itoa(fixtureRows)
	must(f.SetCellFormula("Calc", "C2", "B2*rate", excelize.FormulaOpts{Type: &shared, Ref: &ref2}))
	must(f.SetCellFormula("Calc", "D2", "_xll.Spline(B2)"))
	must(f.SetCellValue("Summary", "A1", "total"))
	must(f.SetCellFormula("Summary", "B1", "SUM(Calc!C2:C51)"))
	must(f.SetCellFormula("Summary", "B2", "Calc!B51"))
	must(f.SetCellFormula("Summary", "B3", "1/0"))
	must(f.SetCellValue("Scratch", "A1", "old notes"))
	must(f.SetCellValue("Settings", "A1", "secret"))
	must(f.SetSheetVisible("Scratch", false))
	must(f.SetSheetVisible("Settings", false, true))

	must(f.SetDefinedName(&excelize.DefinedName{Name: "rate", RefersTo: "Inputs!$B$1"}))
	must(f.SetDefinedName(&excelize.DefinedName{Name: "gone", RefersTo: "#REF!"}))
	must(f.SetDefinedName(&excelize.DefinedName{Name: "blank", RefersTo: "Inputs!$Z$99"}))

	must(f.MergeCell("Summary", "A4", "C4"))
	must(f.SetCellValue("Summary", "A4", "Merged title"))
	must(f.AddComment("Inputs", excelize.Comment{Cell: "B1", Author: "Analyst", Text: "Annual rate"}))
	dv := excelize.NewDataValidation(true)
	dv.Sqref = "B1"
	must(dv.SetRange(0, 1, excelize.DataValidationTypeDecimal, excelize.DataValidationOperatorBetween))
	must(f.AddDataValidation("Inputs", dv))
	style, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Color: "9A0511"}})
	must(err)
	must(f.SetConditionalFormat("Calc", "C2:C51", []excelize.ConditionalFormatOptions{{Type: "cell", Criteria: ">", Format: &style, Value: "10"}}))
	must(f.SetPanes("Calc", &excelize.Panes{Freeze: true, YSplit: 1, TopLeftCell: "A2", ActivePane: "bottomLeft"}))
	must(f.SetCellHyperLink("Summary", "A5", "Calc!A1", "Location"))
	must(f.ProtectSheet("Summary", &excelize.SheetProtectionOptions{Password: "x"}))
	must(f.AddChart("Summary", "E1", &excelize.Chart{
		Type:   excelize.Line,
		Series: []excelize.ChartSeries{{Name: "Calc!$B$1", Categories: "Calc!$A$2:$A$51", Values: "Calc!$B$2:$B$51"}},
		Title:  excelize.ChartTitle{Paragraph: []excelize.RichTextRun{{Text: "Balance"}}},
	}))

	path := filepath.Join(t.TempDir(), "model.xlsx")
	must(f.SaveAs(path))
	saveErrorValue(t, path, "Summary", "B3", "#DIV/0!")
	return path
}

// saveErrorValue gives a formula cell a saved error result, which excelize
// cannot write: it never calculates.
func saveErrorValue(t *testing.T, path, sheet, cell, value string) {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	part := map[string]string{"Inputs": "sheet1", "Calc": "sheet2", "Summary": "sheet3"}[sheet]
	re := regexp.MustCompile(`<c r="` + cell + `"([^>]*)><f>([^<]*)</f>(<v>[^<]*</v>)?</c>`)
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	replaced := false
	for _, zf := range zr.File {
		rc, _ := zf.Open()
		body, _ := io.ReadAll(rc)
		rc.Close()
		if zf.Name == "xl/worksheets/"+part+".xml" {
			next := re.ReplaceAll(body, []byte(`<c r="`+cell+`"$1 t="e"><f>$2</f><v>`+value+`</v></c>`))
			replaced = !bytes.Equal(next, body)
			body = next
		}
		w, _ := zw.Create(zf.Name)
		w.Write(body)
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	if !replaced {
		t.Fatalf("did not find %s!%s to give it an error value", sheet, cell)
	}
	if err := os.WriteFile(path, out.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
}
