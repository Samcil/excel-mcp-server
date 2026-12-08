package exceledit

import (
	"path/filepath"
	"strings"
	"testing"

	"office-mcp/internal/excel"
	"office-mcp/internal/store"
)

func TestCreateFeaturesAndHeadlessRecalc(t *testing.T) {
	h := newHarness(t)
	path := filepath.Join(t.TempDir(), "fresh.xlsx")

	mustCall := func(name string, args map[string]any) string {
		t.Helper()
		out, isErr := h.call(name, args)
		if isErr {
			t.Fatalf("%s failed: %s", name, out)
		}
		return out
	}

	// 1. Create a brand-new workbook with two sheets.
	out := mustCall("excel_create", map[string]any{
		"path":   path,
		"sheets": []string{"Inputs", "Model"},
	})
	if !strings.Contains(out, "Inputs, Model") {
		t.Fatalf("unexpected create output: %s", out)
	}
	// Refuses to overwrite without overwrite=true.
	if _, isErr := h.call("excel_create", map[string]any{"path": path}); !isErr {
		t.Fatal("expected error when file exists and overwrite=false")
	}

	// 2. Write inputs + formulas (including an intentional division by zero).
	mustCall("excel_write", map[string]any{
		"path":  path,
		"sheet": "Inputs",
		"range": "A1",
		"values": [][]any{
			{"Metric", "Value"},
			{"Rev", 100},
			{"Growth", 0.25},
			{"Zero", 0},
		},
	})
	mustCall("excel_write", map[string]any{
		"path":  path,
		"sheet": "Model",
		"range": "A1",
		"values": [][]any{
			{"Year", "Rev"},
			{2027, "=Inputs!B2*(1+Inputs!B3)"},
			{2028, "=B2*(1+Inputs!B3)"},
			{"Total", "=SUM(B2:B3)"},
			{"Broken", "=B4/Inputs!B4"},
		},
	})

	// 3. Apply features: merge, comment, freeze, dropdown validation, chart.
	mustCall("excel_feature", map[string]any{"path": path, "sheet": "Inputs", "range": "A6:B6", "op": "merge"})
	mustCall("excel_feature", map[string]any{
		"path":   path,
		"sheet":  "Inputs",
		"range":  "B3",
		"op":     "comment_set",
		"author": "Sam",
		"text":   "Base case YoY growth",
	})
	mustCall("excel_feature", map[string]any{"path": path, "sheet": "Model", "range": "B2", "op": "freeze"})
	mustCall("excel_feature", map[string]any{
		"path":   path,
		"sheet":  "Inputs",
		"range":  "C2:C4",
		"op":     "validation_set",
		"type":   "list",
		"values": []string{"Active", "Archived"},
		"prompt": "Choose status",
	})
	mustCall("excel_feature", map[string]any{
		"path":  path,
		"sheet": "Model",
		"range": "D2",
		"op":    "chart_add",
		"type":  "col",
		"title": "Revenue",
		"series": []map[string]any{
			{"name": "Model!$B$1", "categories": "Model!$A$2:$A$3", "values": "Model!$B$2:$B$3"},
		},
	})

	// 4. Verify features persisted cleanly via FeatureReader and ChartReader.
	err := h.store.ReadWorkbook(ctx, path, store.Saved, func(wb excel.Workbook) error {
		shIn, _ := wb.Sheet(ctx, "Inputs")
		fin, err := shIn.(excel.FeatureReader).Features(ctx)
		if err != nil {
			return err
		}
		if len(fin.MergedCells) != 1 || fin.MergedCells[0].Range != "A6:B6" {
			t.Errorf("merges = %+v, want A6:B6", fin.MergedCells)
		}
		if len(fin.Comments) != 1 || !strings.Contains(fin.Comments[0].Text, "Base case") {
			t.Errorf("comments = %+v", fin.Comments)
		}
		if len(fin.DataValidations) != 1 {
			t.Errorf("validations = %+v", fin.DataValidations)
		}

		shMod, _ := wb.Sheet(ctx, "Model")
		fmod, err := shMod.(excel.FeatureReader).Features(ctx)
		if err != nil {
			return err
		}
		if fmod.FreezePanes == nil || fmod.FreezePanes.FrozenRows != 1 || fmod.FreezePanes.FrozenCols != 1 || fmod.FreezePanes.TopLeftCell != "B2" {
			t.Errorf("panes = %+v, want frozen at B2", fmod.FreezePanes)
		}

		charts, err := wb.(excel.ChartReader).Charts(ctx)
		if err != nil {
			return err
		}
		if len(charts) != 1 {
			t.Errorf("charts = %+v, want 1", charts)
		}
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}

	// 5. Verify headless pure-Go Recalc through excel_read source=recalc!
	recalcOut := mustCall("excel_read", map[string]any{
		"path":   path,
		"sheet":  "Model",
		"range":  "A1:B5",
		"source": "recalc",
	})
	for _, want := range []string{"backend=xlsx (recalc)", "→ 125", "→ 156.25", "→ 281.25", "→ #DIV/0!"} {
		if !strings.Contains(recalcOut, want) {
			t.Errorf("recalc output missing %q:\n%s", want, recalcOut)
		}
	}
}
