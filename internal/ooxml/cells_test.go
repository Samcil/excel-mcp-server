package ooxml

import (
	"archive/zip"
	"bytes"
	"fmt"
	"strings"
	"testing"

	"office-mcp/internal/excel"
)

func packageOf(t *testing.T, parts map[string]string) *Package {
	t.Helper()
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for name, body := range parts {
		w, err := zw.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write([]byte(body)); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	p, err := FromBytes("test.xlsx", buf.Bytes())
	if err != nil {
		t.Fatal(err)
	}
	return p
}

// TestArrayMemberWithVolatileMarker covers how Excel saves a volatile CSE
// array formula: the master holds the formula, and each other member carries
// an empty <f ca="1"/>. The members must report the array's formula, as
// Excel's Range.Formula does, not an empty one.
func TestArrayMemberWithVolatileMarker(t *testing.T) {
	p := packageOf(t, map[string]string{
		"xl/workbook.xml": `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
			`<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
		"xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
			`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
		"xl/worksheets/sheet1.xml": `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>` +
			`<row r="1"><c r="A1"><f t="array" ref="A1:A2" ca="1">TRANSPOSE(B1:C1)</f><v>2</v></c></row>` +
			`<row r="2"><c r="A2"><f ca="1"></f><v>4</v></c></row>` +
			`</sheetData></worksheet>`,
	})
	g, err := p.ReadCells("S", excel.MustParseRect("A1:A2"), excel.Formulas)
	if err != nil {
		t.Fatal(err)
	}
	for i, c := range g.Cells {
		if c.Formula != "=TRANSPOSE(B1:C1)" {
			t.Errorf("A%d formula = %q, want the array's", i+1, c.Formula)
		}
	}
}

func sheetPackage(t *testing.T, sheetXML string) *Package {
	t.Helper()
	return packageOf(t, map[string]string{
		"xl/workbook.xml": `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
			`<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
		"xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
			`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
		"xl/worksheets/sheet1.xml": sheetXML,
	})
}

// TestBoundsDistrustsStaleDimension: a <dimension> that a writer forgot to
// move (excelize after inserting rows) must not hide the cells past it.
func TestBoundsDistrustsStaleDimension(t *testing.T) {
	rows := func(n int, trailer string) string {
		var b strings.Builder
		b.WriteString(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B10"/><sheetData>`)
		for r := 1; r <= n; r++ {
			fmt.Fprintf(&b, `<row r="%d"><c r="A%d"><v>%d</v></c><c r="B%d"><v>1</v></c></row>`, r, r, r, r)
		}
		b.WriteString(trailer + `</sheetData></worksheet>`)
		return b.String()
	}
	tests := []struct {
		name, xml, want string
	}{
		{"trusted", rows(10, ""), "A1:B10"},
		{"formatted empty rows after the data", rows(10, `<row r="40" ht="20" customHeight="1"/>`), "A1:B10"},
		{"one row past it", rows(11, ""), "A1:B11"},
		// Long enough that the last cell lies in a later read chunk than the first.
		{"far past it", rows(5000, ""), "A1:B5000"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got, err := sheetPackage(t, tt.xml).Bounds("S")
			if err != nil {
				t.Fatal(err)
			}
			if got.String() != tt.want {
				t.Errorf("Bounds = %s, want %s", got, tt.want)
			}
		})
	}
}
