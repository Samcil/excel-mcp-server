package lint_test

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"office-mcp/internal/dna"
	"office-mcp/internal/kit"
	"office-mcp/internal/lint"
)

func buildKit(t *testing.T) *kit.Result {
	t.Helper()
	tok := func(role, hex string) dna.ColorToken { return dna.ColorToken{Role: role, Hex: hex, Confidence: 0.9} }
	face := func(role, f string) dna.FontChoice { return dna.FontChoice{Role: role, Brand: f, Office: f} }
	res, err := kit.Build(dna.Spec{Schema: dna.SchemaID, Name: "Lint Co", Footer: "Lint Co",
		Colors: []dna.ColorToken{tok("ground", "#FFFFFF"), tok("ink", "#111111"), tok("accent", "#0B6E4F"), tok("darkGround", "#06281D")},
		Type:   []dna.FontChoice{face("display", "Arial"), face("body", "Arial"), face("serif", "Times New Roman"), face("mono", "Courier New")}}, t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	return res
}

// rewrite copies a package, letting edit change or drop (return nil) parts.
func rewrite(t *testing.T, src string, edit func(name string, data []byte) []byte) string {
	t.Helper()
	zr, err := zip.OpenReader(src)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, f := range zr.File {
		rc, _ := f.Open()
		data, _ := io.ReadAll(rc)
		rc.Close()
		if data = edit(f.Name, data); data == nil {
			continue
		}
		w, _ := zw.Create(f.Name)
		w.Write(data)
	}
	zw.Close()
	out := filepath.Join(t.TempDir(), "broken"+filepath.Ext(src))
	if err := os.WriteFile(out, buf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
	return out
}

func codes(t *testing.T, file string) map[string]string {
	t.Helper()
	rep, err := lint.File(file)
	if err != nil {
		t.Fatal(err)
	}
	got := map[string]string{}
	for _, is := range rep.Issues {
		got[is.Code] = is.Level
	}
	return got
}

// Each case breaks a sound file in one way a hand-built generator typically
// does, and the validator must name that break as an error.
func TestValidatorCatchesBrokenPackages(t *testing.T) {
	res := buildKit(t)
	deck, _ := fillOne(t, res.DeckTemplate, `{"slides":[{"layout":"Statement","slots":{"Title":"One clear sentence."}}]}`, ".pptx")
	cases := []struct {
		name, src, wantPrefix string
		edit                  func(name string, data []byte) []byte
	}{
		{"a part a relationship points to is missing", deck, "opc.", func(n string, d []byte) []byte {
			if n == "ppt/slideLayouts/slideLayout3.xml" {
				return nil
			}
			return d
		}},
		{"a part is not well-formed XML", deck, "xml.malformed", func(n string, d []byte) []byte {
			if n == "ppt/slides/slide1.xml" {
				return bytes.Replace(d, []byte("</p:sld>"), []byte("</p:sp></p:sld>"), 1)
			}
			return d
		}},
		{"a part has no content type", deck, "opc.", func(n string, d []byte) []byte {
			if n == "[Content_Types].xml" {
				return bytes.Replace(d, []byte(`<Override PartName="/ppt/slides/slide1.xml"`), []byte(`<Override PartName="/ppt/slides/gone.xml"`), 1)
			}
			return d
		}},
		{"a shape sits off the slide", deck, "geom.off-slide", func(n string, d []byte) []byte {
			if n == "ppt/slides/slide1.xml" {
				return bytes.Replace(d, []byte("<p:spPr/>"), []byte(`<p:spPr><a:xfrm><a:off x="11887200" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm></p:spPr>`), 1)
			}
			return d
		}},
		{"a paragraph names a style that does not exist", res.Doc, "doc.", func(n string, d []byte) []byte {
			if n == "word/document.xml" {
				return bytes.Replace(d, []byte(`<w:pStyle w:val="Title"/>`), []byte(`<w:pStyle w:val="NoSuchStyle"/>`), 1)
			}
			return d
		}},
		{"a cell names a style index that does not exist", res.Book, "book.", func(n string, d []byte) []byte {
			if n == "xl/worksheets/sheet1.xml" {
				return bytes.Replace(d, []byte(` s="`), []byte(` s="9`), 1)
			}
			return d
		}},
	}
	for _, c := range cases {
		t.Run(c.name, func(t *testing.T) {
			before := codes(t, c.src)
			for code, level := range before {
				if level == "error" {
					t.Fatalf("the starting file is not sound: %s", code)
				}
			}
			got := codes(t, rewrite(t, c.src, c.edit))
			found := false
			for code, level := range got {
				found = found || level == "error" && strings.HasPrefix(code, c.wantPrefix)
			}
			if !found {
				t.Errorf("want an error starting %q, got %v", c.wantPrefix, got)
			}
		})
	}
}

func fillOne(t *testing.T, template, data, ext string) (string, *kit.FillReport) {
	t.Helper()
	out := filepath.Join(t.TempDir(), "out"+ext)
	rep, err := kit.Fill(template, out, []byte(data))
	if err != nil {
		t.Fatal(err)
	}
	return out, rep
}

func TestValidatorRejectsNonPackages(t *testing.T) {
	p := filepath.Join(t.TempDir(), "notes.pptx")
	os.WriteFile(p, []byte("this is not a zip"), 0o644)
	if rep, err := lint.File(p); err == nil && rep.Errors == 0 {
		t.Error("a file that is not a package passed validation")
	}
}
