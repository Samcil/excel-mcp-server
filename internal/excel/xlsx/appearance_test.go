package xlsx

import (
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

// TestAppearanceOfExcelizeWorkbook checks the appearance reader against a
// workbook written by a different library than the hand-built ooxml fixture.
func TestAppearanceOfExcelizeWorkbook(t *testing.T) {
	f := excelize.NewFile()
	head, _ := f.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Bold: true, Italic: true, Size: 14, Color: "1F4E79", Family: "Arial"},
		Fill:      excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"FFC000"}},
		Alignment: &excelize.Alignment{Horizontal: "center", WrapText: true},
		Border:    []excelize.Border{{Type: "bottom", Color: "FF0000", Style: 5}, {Type: "left", Color: "000000", Style: 1}},
	})
	_ = f.SetCellValue("Sheet1", "A1", "Heading")
	_ = f.SetCellStyle("Sheet1", "A1", "B1", head)
	_ = f.MergeCell("Sheet1", "A1", "B1")
	_ = f.SetColWidth("Sheet1", "B", "B", 25)
	_ = f.SetColVisible("Sheet1", "C", false)
	_ = f.SetRowHeight("Sheet1", 2, 33)
	_ = f.SetRowVisible("Sheet1", 3, false)
	_ = f.SetPanes("Sheet1", &excelize.Panes{Freeze: true, XSplit: 0, YSplit: 1, TopLeftCell: "A2", ActivePane: "bottomLeft"})
	off := false
	_ = f.SetSheetView("Sheet1", 0, &excelize.ViewOptions{ShowGridLines: &off})
	_ = f.SetCellValue("Sheet1", "C4", 1)
	path := filepath.Join(t.TempDir(), "look.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}

	wb, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	defer wb.Close()
	sh, _ := wb.Sheet(ctx, "Sheet1")
	app, err := sh.(excel.AppearanceReader).Appearance(ctx, excel.MustParseRect("A1:C4"))
	if err != nil {
		t.Fatal(err)
	}
	if app.ColWidths[1] < 25 || app.ColWidths[1] > 26 || app.ColWidths[2] != 0 {
		t.Errorf("ColWidths = %v, want B≈25 and C hidden", app.ColWidths)
	}
	if app.RowHeights[1] != 33 || app.RowHeights[2] != 0 {
		t.Errorf("RowHeights = %v, want row 2 = 33 and row 3 hidden", app.RowHeights)
	}
	if app.FrozenRows != 1 || app.FrozenCols != 0 || app.ShowGridlines {
		t.Errorf("frozen %d,%d gridlines %v", app.FrozenRows, app.FrozenCols, app.ShowGridlines)
	}
	if len(app.Merges) != 1 || app.Merges[0] != excel.MustParseRect("A1:B1") {
		t.Errorf("Merges = %v", app.Merges)
	}
	got := *app.FormatAt(1, 1)
	want := excel.CellFormat{
		Fill: "#FFC000", FontName: "Arial", FontSize: 14, FontColor: "#1F4E79", Bold: true, Italic: true,
		HAlign: "center", VAlign: "bottom", Wrap: true,
		Borders: [4]excel.Edge{{Style: "thin", Color: "#000000"}, {}, {}, {Style: "thick", Color: "#FF0000"}},
	}
	if got != want {
		t.Errorf("A1 format = %+v\nwant %+v", got, want)
	}
	if *app.FormatAt(1, 4) != app.Formats[0] {
		t.Errorf("A4 should have the default format")
	}

	wb.stale = true
	if _, err := sh.(excel.AppearanceReader).Appearance(ctx, excel.MustParseRect("A1:A1")); err == nil {
		t.Error("an edited, unsaved workbook must not report the stale package's appearance")
	}
}
