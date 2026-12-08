package exceltools

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/tool"
)

func TestDiffDetectsSheetNameFormulaAndValueChanges(t *testing.T) {
	dir := t.TempDir()
	pathA := filepath.Join(dir, "v1.xlsx")
	pathB := filepath.Join(dir, "v2.xlsx")

	writeWB := func(path string, rate float64, f string, extraSheet bool, nameRef string) {
		wb := excelize.NewFile()
		defer wb.Close()
		wb.SetSheetName("Sheet1", "Inputs")
		wb.SetCellValue("Inputs", "A1", "Rate")
		wb.SetCellValue("Inputs", "B1", rate)
		wb.NewSheet("Calc")
		wb.SetCellFormula("Calc", "A1", f)
		wb.SetCellValue("Calc", "B1", rate*100)
		if extraSheet {
			wb.NewSheet("Notes")
			wb.SetCellValue("Notes", "A1", "Added")
		}
		_ = wb.SetDefinedName(&excelize.DefinedName{Name: "Rate", RefersTo: nameRef})
		if err := wb.SaveAs(path); err != nil {
			t.Fatal(err)
		}
	}

	writeWB(pathA, 0.10, "Inputs!B1*2", false, "Inputs!$B$1")
	writeWB(pathB, 0.15, "Inputs!B1*3", true, "Inputs!$B$1:$B$2")

	env := newEnv(t)
	out := mustRun(t, env, diffSpec, &diffArgs{
		Workbook: tool.Workbook{Path: pathA},
		Other:    pathB,
	})
	for _, want := range []string{"Notes", "added", "Rate", "changed", "Inputs!B1*2", "Inputs!B1*3", "+0.05", "+5"} {
		if !strings.Contains(out, want) {
			t.Errorf("diff output missing %q:\n%s", want, out)
		}
	}

	// Identical workbook reports no differences.
	same := mustRun(t, env, diffSpec, &diffArgs{
		Workbook: tool.Workbook{Path: pathA},
		Other:    pathA,
	})
	if !strings.Contains(same, "No differences") {
		t.Errorf("identical diff should report no differences:\n%s", same)
	}
}

func TestFindPrecedentsAndMultiHopReferences(t *testing.T) {
	dir := t.TempDir()
	path := filepath.Join(dir, "chain.xlsx")
	wb := excelize.NewFile()
	defer wb.Close()
	wb.SetSheetName("Sheet1", "Inputs")
	wb.SetCellValue("Inputs", "B2", 10.0)
	wb.NewSheet("Calc")
	wb.SetCellFormula("Calc", "B2", "Inputs!B2*2")
	wb.SetCellFormula("Calc", "C2", "B2+5")
	wb.NewSheet("Summary")
	wb.SetCellFormula("Summary", "B2", "Calc!C2")
	if err := wb.SaveAs(path); err != nil {
		t.Fatal(err)
	}

	env := newEnv(t)
	// Multi-hop precedents from Summary!B2 should reach Calc!C2 (hop 1), Calc!B2 (hop 2), Inputs!B2 (hop 3 input).
	prec := mustRun(t, env, findSpec, &findArgs{
		Workbook: tool.Workbook{Path: path},
		What:     "precedents",
		Query:    "Summary!B2",
		Depth:    4,
	})
	for _, want := range []string{"hop 1 ← Summary!B2", "hop 2 ← Calc!C2", "hop 3 ← Calc!B2 (input)", "Inputs"} {
		if !strings.Contains(prec, want) {
			t.Errorf("precedents output missing %q:\n%s", want, prec)
		}
	}

	// Multi-hop downstream references from Inputs!B2 should reach Calc!B2 (hop 1), Calc!C2 (hop 2), Summary!B2 (hop 3).
	deps := mustRun(t, env, findSpec, &findArgs{
		Workbook: tool.Workbook{Path: path},
		What:     "references",
		Query:    "Inputs!B2",
		Depth:    4,
	})
	for _, want := range []string{"hop 1:", "hop 2 ← Calc!B2", "hop 3 ← Calc!C2", "Summary"} {
		if !strings.Contains(deps, want) {
			t.Errorf("multi-hop references output missing %q:\n%s", want, deps)
		}
	}
}
