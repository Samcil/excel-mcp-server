package ooxml

import (
	"archive/zip"
	"bytes"
	"testing"
)

func zipOf(t *testing.T, parts map[string]string) []byte {
	t.Helper()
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
	return buf.Bytes()
}

// A conditional format reading another sheet lives only in the x14
// extension; a data bar has a classic rule plus an x14 twin with the same id.
// Pictures may sit inside groups or absolute anchors.
func TestSheetFeaturesExtensionsAndGroups(t *testing.T) {
	const rel = `http://schemas.openxmlformats.org/officeDocument/2006/relationships`
	parts := map[string]string{
		"xl/workbook.xml":            `<workbook xmlns:r="` + rel + `"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
		"xl/_rels/workbook.xml.rels": `<Relationships><Relationship Id="rId1" Type="` + rel + `/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
		"xl/worksheets/sheet1.xml": `<worksheet xmlns:r="` + rel + `" xmlns:x14="x14" xmlns:xm="xm"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<conditionalFormatting sqref="B1:B9"><cfRule type="dataBar" priority="1"><dataBar/><extLst><ext uri="{B025F937}"><x14:id>{AAA}</x14:id></ext></extLst></cfRule></conditionalFormatting>
<drawing r:id="rId2"/>
<extLst><ext uri="{78C0D931}"><x14:conditionalFormattings>
<x14:conditionalFormatting><x14:cfRule type="dataBar" id="{AAA}"/><xm:sqref>B1:B9</xm:sqref></x14:conditionalFormatting>
<x14:conditionalFormatting><x14:cfRule type="expression" priority="2" id="{BBB}"><xm:f>Other!$A$1&gt;5</xm:f></x14:cfRule><xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting>
</x14:conditionalFormattings></ext></extLst></worksheet>`,
		"xl/worksheets/_rels/sheet1.xml.rels": `<Relationships><Relationship Id="rId2" Type="` + rel + `/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
		"xl/drawings/drawing1.xml": `<wsDr xmlns:r="` + rel + `">
<twoCellAnchor><from><col>1</col><row>2</row></from><grpSp><pic><nvPicPr><cNvPr name="Logo" descr="company logo"/></nvPicPr><blipFill><blip r:embed="rIdImg"/></blipFill></pic></grpSp></twoCellAnchor>
<absoluteAnchor><pic><nvPicPr><cNvPr name="Stamp"/></nvPicPr><blipFill><blip r:embed="rIdImg"/></blipFill></pic></absoluteAnchor>
</wsDr>`,
		"xl/drawings/_rels/drawing1.xml.rels": `<Relationships><Relationship Id="rIdImg" Type="` + rel + `/image" Target="../media/image1.png"/></Relationships>`,
	}
	p, err := FromBytes("test.xlsx", zipOf(t, parts))
	if err != nil {
		t.Fatal(err)
	}
	f, err := p.SheetFeatures("S")
	if err != nil {
		t.Fatal(err)
	}
	if len(f.ConditionalFormats) != 2 {
		t.Fatalf("conditional formats %+v, want the data bar once and the x14 expression", f.ConditionalFormats)
	}
	if cf := f.ConditionalFormats[1]; cf.Range != "C1:C9" || cf.Type != "expression" || cf.Formula != "Other!$A$1>5" {
		t.Errorf("x14 rule %+v", cf)
	}
	if len(f.Pictures) != 2 || f.Pictures[0].Name != "Logo" || f.Pictures[0].AnchorCell != "B3" || f.Pictures[0].Extension != ".png" || f.Pictures[1].Name != "Stamp" {
		t.Errorf("pictures %+v", f.Pictures)
	}
}
