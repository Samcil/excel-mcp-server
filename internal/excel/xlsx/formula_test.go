package xlsx

import (
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

// TestFormulaWriteDropsCachedValueAndKeepsCalcSettings: a formula written
// over a constant must not read back the constant as its result; Excel is
// told to recalculate on opening, without losing the workbook's other
// calculation settings.
func TestFormulaWriteDropsCachedValueAndKeepsCalcSettings(t *testing.T) {
	f := excelize.NewFile()
	_ = f.SetCellValue("Sheet1", "A1", 3)
	_ = f.SetCellValue("Sheet1", "B1", 7)
	manual, off := "manual", false
	if err := f.SetCalcProps(&excelize.CalcPropsOptions{CalcMode: &manual, FullPrecision: &off}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "calc.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()
	wb, _ := Open(path)
	sh, _ := wb.Sheet(ctx, "Sheet1")
	if err := sh.(*Sheet).Write(ctx, 2, 1, [][]any{{"=A1*100"}}); err != nil {
		t.Fatal(err)
	}
	g, _ := sh.Read(ctx, excel.MustParseRect("B1"), excel.Values|excel.Formulas)
	if c := g.Cells[0]; c.Formula != "=A1*100" || c.Kind != excel.Empty {
		t.Errorf("in memory B1 = %+v, want the formula with no value", c)
	}
	if err := wb.Save(ctx); err != nil {
		t.Fatal(err)
	}
	wb2, _ := Open(path)
	sh2, _ := wb2.Sheet(ctx, "Sheet1")
	g, _ = sh2.Read(ctx, excel.MustParseRect("B1"), excel.Values|excel.Formulas)
	if c := g.Cells[0]; c.Formula != "=A1*100" || c.Kind != excel.Empty {
		t.Errorf("saved B1 = %+v, want the formula with no value", c)
	}
	x, _ := excelize.OpenFile(path)
	defer x.Close()
	props, _ := x.GetCalcProps()
	if props.FullCalcOnLoad == nil || !*props.FullCalcOnLoad {
		t.Error("fullCalcOnLoad not set")
	}
	if props.CalcMode == nil || *props.CalcMode != "manual" || props.FullPrecision == nil || *props.FullPrecision {
		t.Errorf("calc settings lost: mode %v, fullPrecision %v", props.CalcMode, props.FullPrecision)
	}
}
