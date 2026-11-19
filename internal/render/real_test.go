package render

import (
	"context"
	"os"
	"path/filepath"
	"testing"
	"time"

	"office-mcp/internal/excel"
	"office-mcp/internal/excel/xlsx"
)

// TestRealWorkbookPictures renders sheets of the workbook named by
// OFFICE_MCP_REAL_XLSM into %TEMP%/office-mcp-render, for looking at.
func TestRealWorkbookPictures(t *testing.T) {
	path := os.Getenv("OFFICE_MCP_REAL_XLSM")
	if path == "" {
		t.Skip("OFFICE_MCP_REAL_XLSM not set")
	}
	ctx := context.Background()
	wb, err := xlsx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	defer wb.Close()
	largest, smallest := pickSheets(t, wb)
	cases := []struct {
		style, sheet, rng string
	}{
		{"layout", largest, ""},
		{"appearance", largest, ""},
		{"layout", smallest, ""},
		{"appearance", smallest, ""},
	}
	for _, tc := range cases {
		sh, err := wb.Sheet(ctx, tc.sheet)
		if err != nil {
			t.Fatal(err)
		}
		r, _ := sh.UsedRange(ctx)
		if tc.rng != "" {
			r = excel.MustParseRect(tc.rng)
		}
		start := time.Now()
		var png []byte
		if tc.style == "layout" {
			g, err := sh.Read(ctx, r, excel.Values|excel.Formulas)
			if err != nil {
				t.Fatal(err)
			}
			app, err := sh.(excel.AppearanceReader).Appearance(ctx, r)
			if err != nil {
				t.Fatal(err)
			}
			res := Layout(g, app, LayoutOptions{Title: tc.sheet + "!" + r.String()})
			png, _ = EncodePNG(res.Image)
			t.Logf("%s %s: %v %dx%d %s counts=%v", tc.style, tc.sheet, time.Since(start), res.Image.Rect.Dx(), res.Image.Rect.Dy(), res.Scale(), res.Counts)
		} else {
			r = excel.Rect{Col1: r.Col1, Row1: r.Row1, Col2: min(r.Col2, r.Col1+25), Row2: min(r.Row2, r.Row1+59)}
			app, err := sh.(excel.AppearanceReader).Appearance(ctx, r)
			if err != nil {
				t.Fatal(err)
			}
			shown := FitAppearance(app, 2000)
			g, err := sh.Read(ctx, shown, excel.Values|excel.Display)
			if err != nil {
				t.Fatal(err)
			}
			img := Appearance(g, app, AppearanceOptions{})
			png, _ = EncodePNG(img)
			t.Logf("%s %s: %v %dx%d shown=%s", tc.style, tc.sheet, time.Since(start), img.Rect.Dx(), img.Rect.Dy(), shown)
		}
		writeLook(t, tc.style+"-"+tc.sheet+".png", png)
	}
}

// writeLook saves a PNG to the test's temp dir and to %TEMP%/office-mcp-render.
func writeLook(t *testing.T, name string, png []byte) {
	t.Helper()
	if err := os.WriteFile(filepath.Join(t.TempDir(), name), png, 0o644); err != nil {
		t.Fatal(err)
	}
	dir := filepath.Join(os.TempDir(), "office-mcp-render")
	_ = os.MkdirAll(dir, 0o755)
	p := filepath.Join(dir, name)
	if err := os.WriteFile(p, png, 0o644); err == nil {
		t.Logf("wrote %s", p)
	}
}
