package xlsx

import (
	"archive/zip"
	"io"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/ooxml"
)

// TestRenameSheetRewritesEveryReference: besides cell formulas and defined
// names, a sheet's name appears in chart series, data validation and
// conditional formatting formulas and hyperlink locations. excelize renames
// none of them, which left charts and lists pointing at a sheet that no
// longer exists.
func TestRenameSheetRewritesEveryReference(t *testing.T) {
	f := excelize.NewFile()
	_, _ = f.NewSheet("Data")
	for r, v := range []any{"x", 1, 2, 3} {
		_ = f.SetCellValue("Data", "A"+string(rune('1'+r)), v)
		_ = f.SetCellValue("Data", "B"+string(rune('1'+r)), v)
	}
	if err := f.AddChart("Sheet1", "D2", &excelize.Chart{
		Type:   excelize.Line,
		Series: []excelize.ChartSeries{{Name: "Data!$B$1", Categories: "Data!$A$2:$A$4", Values: "Data!$B$2:$B$4"}},
	}); err != nil {
		t.Fatal(err)
	}
	dv := excelize.NewDataValidation(true)
	dv.Sqref = "A1"
	dv.SetSqrefDropList("Data!$A$2:$A$4")
	if err := f.AddDataValidation("Sheet1", dv); err != nil {
		t.Fatal(err)
	}
	style, _ := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err := f.SetConditionalFormat("Sheet1", "A2:A4", []excelize.ConditionalFormatOptions{
		{Type: "formula", Criteria: "Data!$B$2>1", Format: &style},
	}); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellHyperLink("Sheet1", "B5", "Data!A1", "Location"); err != nil {
		t.Fatal(err)
	}
	_ = f.SetCellFormula("Sheet1", "C1", `Data!A2&"Data!A1"`)
	path := filepath.Join(t.TempDir(), "chart.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()

	wb, _ := Open(path)
	if err := wb.RenameSheet(ctx, "Data", "Rates 2025"); err != nil {
		t.Fatal(err)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	parts := map[string]string{}
	for _, zf := range zr.File {
		if strings.HasPrefix(zf.Name, "xl/charts/chart") || zf.Name == "xl/worksheets/sheet1.xml" {
			rc, _ := zf.Open()
			b, _ := io.ReadAll(rc)
			rc.Close()
			parts[zf.Name] = strings.NewReplacer("&#39;", "'", "&apos;", "'", "&#34;", `"`, "&quot;", `"`).Replace(string(b))
		}
	}
	if len(parts) != 2 {
		t.Fatalf("parts read: %v", len(parts))
	}
	for name, s := range parts {
		// The string literal inside the cell formula is text, not a reference.
		if n := strings.Count(s, "Data!") - strings.Count(s, `"Data!A1"`); n > 0 {
			t.Errorf("%s still names the old sheet %d times", name, n)
		}
		if !strings.Contains(s, "'Rates 2025'!") {
			t.Errorf("%s does not name the new sheet", name)
		}
	}
	sheet := parts["xl/worksheets/sheet1.xml"]
	for _, want := range []string{`location="'Rates 2025'!A1"`, "<formula1>'Rates 2025'!$A$2:$A$4</formula1>", "<formula>'Rates 2025'!$B$2&gt;1</formula>"} {
		if !strings.Contains(sheet, want) {
			t.Errorf("sheet1.xml lacks %s", want)
		}
	}
	pkg, err := ooxml.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	charts, err := pkg.Charts()
	if err != nil || len(charts) != 1 || len(charts[0].Series) != 1 {
		t.Fatalf("charts = %+v, %v", charts, err)
	}
	if s := charts[0].Series[0]; s.ValuesRef != "'Rates 2025'!$B$2:$B$4" || s.CategoriesRef != "'Rates 2025'!$A$2:$A$4" {
		t.Errorf("series = %+v", s)
	}
}

func TestRenamePart(t *testing.T) {
	renames := []sheetRename{{"Data", "Rates 2025"}}
	tests := []struct{ part, in, want string }{
		{"xl/worksheets/sheet1.xml",
			`<x14:dataValidation><x14:formula1><xm:f>Data!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A1</xm:sqref></x14:dataValidation>`,
			`<x14:dataValidation><x14:formula1><xm:f>&#39;Rates 2025&#39;!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A1</xm:sqref></x14:dataValidation>`},
		{"xl/worksheets/sheet1.xml", `<c r="A1"><f>Data!A1</f></c>`, ""}, // cell formulas are not this pass's job
		{"xl/worksheets/sheet1.xml", `<hyperlink ref="A1" location="OtherData!A1"/>`, ""},
		{"xl/charts/chart1.xml", `<c:tx><c:strRef><c:f>(Data!$A$1,Data!$A$3)</c:f></c:strRef></c:tx>`,
			`<c:tx><c:strRef><c:f>(&#39;Rates 2025&#39;!$A$1,&#39;Rates 2025&#39;!$A$3)</c:f></c:strRef></c:tx>`},
		{"xl/pivotCache/pivotCacheDefinition1.xml", `<cacheSource type="worksheet"><worksheetSource ref="A1:C9" sheet="data"/></cacheSource>`,
			`<cacheSource type="worksheet"><worksheetSource ref="A1:C9" sheet="Rates 2025"/></cacheSource>`},
		{"xl/styles.xml", `<formula>Data!A1</formula>`, ""},
		{"xl/workbook.xml", `<definedName name="n" localSheetId="0">OFFSET(Data!$A$1,0,0,COUNTA(Data!$A:$A),1)</definedName>`,
			`<definedName name="n" localSheetId="0">OFFSET(&#39;Rates 2025&#39;!$A$1,0,0,COUNTA(&#39;Rates 2025&#39;!$A:$A),1)</definedName>`},
		{"xl/tables/table1.xml", `<tableColumn id="2" name="x"><calculatedColumnFormula>Data!B1*2</calculatedColumnFormula></tableColumn>`,
			`<tableColumn id="2" name="x"><calculatedColumnFormula>&#39;Rates 2025&#39;!B1*2</calculatedColumnFormula></tableColumn>`},
	}
	for _, tt := range tests {
		got := renamePart(tt.part, []byte(tt.in), renames)
		if string(got) != tt.want {
			t.Errorf("%s %s:\n got  %s\n want %s", tt.part, tt.in, got, tt.want)
		}
	}
}

// TestRenameQuotedSheetUpdatesDefinedNames: excelize renames a sheet in
// defined names only when its name needs no quotes and the reference stands
// alone, so 'My Data'!... and OFFSET(Data!...) kept the old name.
func TestRenameQuotedSheetUpdatesDefinedNames(t *testing.T) {
	f := excelize.NewFile()
	_, _ = f.NewSheet("My Data")
	for _, dn := range []*excelize.DefinedName{
		{Name: "block", RefersTo: "'My Data'!$A$1:$A$5"},
		{Name: "dynamic", RefersTo: "OFFSET('My Data'!$A$1,0,0,COUNTA('My Data'!$A:$A),1)"},
		{Name: "_xlnm.Print_Area", RefersTo: "'My Data'!$A$1:$C$9", Scope: "My Data"},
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
	if err := wb.RenameSheet(ctx, "My Data", "Rates"); err != nil {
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
	want := map[string]string{
		"block":            "Rates!$A$1:$A$5",
		"dynamic":          "OFFSET(Rates!$A$1,0,0,COUNTA(Rates!$A:$A),1)",
		"_xlnm.Print_Area": "Rates!$A$1:$C$9",
	}
	for _, n := range names {
		if n.RefersTo != want[n.Name] {
			t.Errorf("%s = %q, want %q", n.Name, n.RefersTo, want[n.Name])
		}
	}
}
