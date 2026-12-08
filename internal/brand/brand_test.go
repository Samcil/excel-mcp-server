package brand

import (
	"archive/zip"
	"bytes"
	"image/png"
	"os"
	"path/filepath"
	"testing"
)

func TestContrastHealingAndMonogramSynthesis(t *testing.T) {
	bk := Preset("tillflow")
	if bk.Monogram != "TF" {
		t.Fatalf("expected monogram TF, got %q", bk.Monogram)
	}
	for _, c := range bk.Contrast {
		if c.Grade == "FAIL" {
			t.Fatalf("contrast pair %s failed: %.2f", c.Pair, c.Ratio)
		}
	}
	if len(bk.FontFallbacks["display"]) < 2 || bk.ResolvedFonts["display"] == "" {
		t.Fatalf("expected resolved OS fallback fonts, got fallbacks=%v resolved=%v", bk.FontFallbacks, bk.ResolvedFonts)
	}
	pngBytes, err := RenderMonogramPNG(bk, 192, true)
	if err != nil {
		t.Fatalf("RenderMonogramPNG: %v", err)
	}
	cfg, err := png.DecodeConfig(bytes.NewReader(pngBytes))
	if err != nil || cfg.Width != 192 || cfg.Height != 192 {
		t.Fatalf("unexpected monogram PNG dimensions: %+v err=%v", cfg, err)
	}
}

func TestValidateOOXMLDetectsForegroundOverlap(t *testing.T) {
	dir := t.TempDir()
	badDeck := filepath.Join(dir, "overlap.pptx")

	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	writePart := func(name, body string) {
		w, _ := zw.Create(name)
		_, _ = w.Write([]byte(body))
	}
	writePart("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`)
	writePart("_rels/.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`)
	writePart("ppt/presentation.xml", `<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldSz cx="12192000" cy="6858000"/><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>`)
	writePart("ppt/_rels/presentation.xml.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`)
	writePart("ppt/slides/slide1.xml", `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Box A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="3000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Hello A</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="3" name="Box B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1500000" y="1100000"/><a:ext cx="3000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Hello B</a:t></a:r></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld>
</p:sld>`)
	_ = zw.Close()
	if err := os.WriteFile(badDeck, buf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}

	rep, err := ValidateOOXML(badDeck)
	if err != nil {
		t.Fatalf("ValidateOOXML: %v", err)
	}
	if rep.Valid || len(rep.Issues) == 0 {
		t.Fatalf("expected foreground overlap error to be caught, got valid=%v issues=%+v", rep.Valid, rep.Issues)
	}
}
