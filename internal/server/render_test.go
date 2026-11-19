package server

import (
	"bytes"
	"encoding/base64"
	"image/png"
	"path/filepath"
	"strings"
	"testing"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/xuri/excelize/v2"
)

func renderFixture(t *testing.T) string {
	t.Helper()
	f := excelize.NewFile()
	_, _ = f.NewSheet("Data")
	_ = f.SetCellValue("Data", "A1", 3)
	for r := 1; r <= 40; r++ {
		row := strings.TrimPrefix(excelizeCell(2, r), "B")
		_ = f.SetCellValue("Sheet1", "A"+row, "label")
		_ = f.SetCellValue("Sheet1", "B"+row, r)
		_ = f.SetCellFormula("Sheet1", "C"+row, "B"+row+"*2")
		_ = f.SetCellFormula("Sheet1", "D"+row, "Data!A1")
	}
	_ = f.MergeCell("Sheet1", "E1", "F2")
	_ = f.SetPanes("Sheet1", &excelize.Panes{Freeze: true, YSplit: 1, TopLeftCell: "A2", ActivePane: "bottomLeft"})
	path := filepath.Join(t.TempDir(), "render.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func excelizeCell(col, row int) string {
	name, _ := excelize.CoordinatesToCellName(col, row)
	return name
}

func imageOf(t *testing.T, res *mcp.CallToolResult) (w, h int) {
	t.Helper()
	for _, c := range res.Content {
		if ic, ok := c.(mcp.ImageContent); ok {
			if ic.MIMEType != "image/png" {
				t.Fatalf("image type %q", ic.MIMEType)
			}
			raw, err := base64.StdEncoding.DecodeString(ic.Data)
			if err != nil {
				t.Fatal(err)
			}
			img, err := png.Decode(bytes.NewReader(raw))
			if err != nil {
				t.Fatal(err)
			}
			return img.Bounds().Dx(), img.Bounds().Dy()
		}
	}
	t.Fatalf("no image in %q", text(res))
	return 0, 0
}

func TestRenderTool(t *testing.T) {
	c := newClient(t)
	path := renderFixture(t)

	res := call(t, c, "excel_render", map[string]any{"path": path, "sheet": "Sheet1", "range": "A1:F40"})
	if res.IsError {
		t.Fatal(text(res))
	}
	w, h := imageOf(t, res)
	out := text(res)
	for _, want := range []string{"Sheet1!A1:F40", "| blue | input number | 40 |", "| green | formula → other sheet | 40 |",
		"| grey | formula | 40 |", "| amber | text | 40 |", "1 merged areas: E1:F2", "Frozen panes: row 1 ", "A text · B input number · C formula · D formula → other sheet · E–F empty", "1–40 text, input number, formula, formula → other sheet"} {
		if !strings.Contains(out, want) {
			t.Errorf("layout reply lacks %q:\n%s", want, out)
		}
	}
	if w > 2000 || h > 2000 {
		t.Errorf("image %dx%d", w, h)
	}

	res = call(t, c, "excel_render", map[string]any{"path": path, "sheet": "Sheet1", "style": "appearance", "range": "A1:D10"})
	if res.IsError {
		t.Fatal(text(res))
	}
	imageOf(t, res)
	if out := text(res); !strings.Contains(out, "Sheet1!A1:D10** · appearance") || !strings.Contains(out, "10 input number") {
		t.Errorf("appearance reply:\n%s", out)
	}

	res = call(t, c, "excel_render", map[string]any{"path": path, "sheet": "Sheet1", "style": "appearance", "maxPixels": 400})
	if out := text(res); res.IsError || !strings.Contains(out, "Showing A1:") || !strings.Contains(out, "Next: range") {
		t.Errorf("a cropped appearance must say so:\n%s", out)
	}

	for _, bad := range []map[string]any{
		{"path": path, "sheet": "Sheet1", "engine": "excel", "style": "appearance"},
		{"path": path, "sheet": "Sheet1", "engine": "excel"},
		{"path": path, "sheet": "Sheet1", "maxPixels": 50},
		{"path": path, "sheet": "Sheet1", "style": "photo"},
	} {
		if res := call(t, c, "excel_render", bad); !res.IsError {
			t.Errorf("%v should fail: %s", bad, text(res))
		}
	}
}
