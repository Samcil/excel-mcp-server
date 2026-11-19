package ooxml

import (
	"archive/zip"
	"bytes"
	"reflect"
	"testing"

	"office-mcp/internal/excel"
)

// fixturePackage builds a minimal package by hand, so the test controls the
// exact XML: theme and indexed colours, inherited column and row styles, a
// namespace prefix, a comment and CDATA that a naive scanner would trip on.
func fixturePackage(t *testing.T) *Package {
	t.Helper()
	parts := map[string]string{
		"xl/workbook.xml": `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
		"xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme7.xml"/>
</Relationships>`,
		"xl/theme/theme7.xml": `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
<a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>
<a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4>
<a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6>
<a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink>
</a:clrScheme></a:themeElements></a:theme>`,
		"xl/styles.xml": `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2">
 <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
 <font><b/><i val="0"/><u/><sz val="10"/><color rgb="FFFF0000"/><name val="Arial"/></font>
</fonts>
<fills count="4">
 <fill><patternFill patternType="none"/></fill>
 <fill><patternFill patternType="gray125"/></fill>
 <fill><patternFill patternType="solid"><fgColor theme="4" tint="0.7999816888943144"/><bgColor indexed="64"/></patternFill></fill>
 <fill><patternFill patternType="solid"><fgColor indexed="13"/></patternFill></fill>
</fills>
<borders count="2">
 <border><left/><right/><top/><bottom/><diagonal/></border>
 <border><left style="thin"><color rgb="FF00FF00"/></left><right/><top/><bottom style="medium"><color theme="1"/></bottom><diagonal/></border>
</borders>
<cellXfs count="4">
 <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
 <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyAlignment="1"><alignment horizontal="centerContinuous" vertical="top" wrapText="1" indent="1"/></xf>
 <xf numFmtId="0" fontId="0" fillId="3" borderId="0"/>
 <xf numFmtId="14" fontId="0" fillId="0" borderId="0"/>
</cellXfs>
</styleSheet>`,
		"xl/worksheets/sheet1.xml": `<?xml version="1.0"?>
<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<x:dimension ref="A1:D7"/>
<x:sheetViews><x:sheetView showGridLines="0" workbookViewId="0"><x:pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/></x:sheetView></x:sheetViews>
<x:sheetFormatPr defaultColWidth="10" defaultRowHeight="14"/>
<x:cols><x:col min="2" max="2" width="20" style="2" customWidth="1"/><x:col min="4" max="4" width="5" hidden="1"/></x:cols>
<!-- a comment with <row r="99"> inside -->
<x:sheetData>
<x:row r="1"><x:c r="A1" s="1" t="s"><x:v>0</x:v></x:c></x:row>
<x:row r="2" s="2" customFormat="1" ht="30" customHeight="1"><x:c r="C2" s="3"><x:f>A1&lt;B1</x:f><x:v>1</x:v></x:c></x:row>
<x:row r="3" hidden="1"><x:c r="A3" t="inlineStr"><x:is><x:t><![CDATA[<c r="D3" s="1">]]></x:t></x:is></x:c></x:row>
<x:row r="4"><x:c r="B4"><x:v>2</x:v></x:c></x:row>
<x:row r="6"><x:c r="A6" s="1"/></x:row>
<x:row r="7"><x:c r="A7" s="1"/></x:row>
</x:sheetData>
<x:mergeCells count="2"><x:mergeCell ref="A5:B6"/><x:mergeCell ref="C9:D9"/></x:mergeCells>
</x:worksheet>`,
	}
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for name, body := range parts {
		w, err := zw.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		w.Write([]byte(body))
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	p, err := FromBytes("fixture.xlsx", buf.Bytes())
	if err != nil {
		t.Fatal(err)
	}
	return p
}

func TestAppearanceGeometryAndInheritedStyles(t *testing.T) {
	p := fixturePackage(t)
	app, err := p.Appearance("S", excel.MustParseRect("A1:D5"))
	if err != nil {
		t.Fatal(err)
	}
	if want := []float64{10, 20, 10, 0}; !reflect.DeepEqual(app.ColWidths, want) {
		t.Errorf("ColWidths = %v, want %v", app.ColWidths, want)
	}
	if want := []float64{14, 30, 0, 14, 14}; !reflect.DeepEqual(app.RowHeights, want) {
		t.Errorf("RowHeights = %v, want %v", app.RowHeights, want)
	}
	if app.ShowGridlines || app.FrozenRows != 2 || app.FrozenCols != 1 {
		t.Errorf("gridlines %v frozen %d,%d; want false 2,1", app.ShowGridlines, app.FrozenRows, app.FrozenCols)
	}
	if want := []excel.Rect{excel.MustParseRect("A5:B6")}; !reflect.DeepEqual(app.Merges, want) {
		t.Errorf("Merges = %v, want %v (C9:D9 lies outside)", app.Merges, want)
	}
	// xf 3 differs from xf 0 only in number format, so it interns to Formats[0].
	if len(app.Formats) != 3 {
		t.Fatalf("Formats = %+v, want 3 distinct", app.Formats)
	}
	fill := func(cell string) string {
		c, r, _ := excel.ParseCell(cell)
		return app.FormatAt(c, r).Fill
	}
	want := map[string]string{
		"A1": "#DBE5F1", // own style: theme 4 lightened 80%
		"B1": "#FFFF00", // empty cell takes column B's style (indexed 13)
		"C1": "",
		"A2": "#FFFF00", "D2": "#FFFF00", // the row's customFormat style
		"C2": "",        // own s=3 overrides the row
		"B3": "#FFFF00", // hidden row, column style
		"D3": "",        // the CDATA look-alike tag is not a cell
		"B4": "",        // a cell with no s is style 0, not its column's
		"B5": "#FFFF00",
	}
	for cell, w := range want {
		if got := fill(cell); w != "" && got != "" {
			within1(t, got, w)
		} else if got != w {
			t.Errorf("%s fill = %q, want %q", cell, got, w)
		}
	}
	f := *app.FormatAt(1, 1)
	within1(t, f.Fill, "#DBE5F1")
	f.Fill = "#DBE5F1"
	wantFmt := excel.CellFormat{
		Fill: "#DBE5F1", FontName: "Arial", FontSize: 10, FontColor: "#FF0000",
		Bold: true, Underline: true, HAlign: "center", VAlign: "top", Wrap: true, Indent: 1,
		Borders: [4]excel.Edge{{Style: "thin", Color: "#00FF00"}, {}, {}, {Style: "medium", Color: "#000000"}},
	}
	if f != wantFmt {
		t.Errorf("A1 format = %+v\nwant %+v", f, wantFmt)
	}
	if d := app.Formats[0]; d.FontName != "Calibri" || d.FontSize != 11 || d.FontColor != "#000000" || d.HAlign != "general" {
		t.Errorf("default format = %+v", d)
	}
}

func TestAppearanceDefaultsWithoutSheetFormat(t *testing.T) {
	data := []byte(`<worksheet><sheetData><row r="2"><c r="B2"/></row></sheetData></worksheet>`)
	app := scanGeometry(data, excel.MustParseRect("A1:B2"))
	if app.ColWidths[0] != defaultColWidth || app.RowHeights[0] != defaultRowHeight || !app.ShowGridlines {
		t.Errorf("defaults: %+v", app)
	}
}

func TestTagScannerSkipsMarkup(t *testing.T) {
	sc := tagScanner{data: []byte(`<?xml version="1.0"?><!DOCTYPE x><a k='v' j="w"><!-- <b> --><![CDATA[<c>]]><p:d/></a>`)}
	var got []string
	for {
		name, end, attrs, ok := sc.next()
		if !ok {
			break
		}
		s := string(name)
		if end {
			s = "/" + s
		}
		if v := attrValue(attrs, "j"); v != nil {
			s += "[j=" + string(v) + "]"
		}
		got = append(got, s)
	}
	if want := []string{"a[j=w]", "d", "/a"}; !reflect.DeepEqual(got, want) {
		t.Errorf("tags = %v, want %v", got, want)
	}
}
