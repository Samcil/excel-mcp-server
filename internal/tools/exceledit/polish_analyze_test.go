package exceledit

import (
	"path/filepath"
	"strings"
	"testing"
)

func TestPolishAndAnalyzeEngine(t *testing.T) {
	h := newHarness(t)
	path := filepath.Join(t.TempDir(), "model.xlsx")

	mustCall := func(name string, args map[string]any) string {
		t.Helper()
		out, isErr := h.call(name, args)
		if isErr {
			t.Fatalf("%s failed: %s", name, out)
		}
		return out
	}

	mustCall("excel_create", map[string]any{"path": path, "sheets": []string{"Assumptions", "DCF", "Summary"}})
	mustCall("excel_write", map[string]any{
		"path": path, "sheet": "Assumptions", "range": "A1",
		"values": [][]any{
			{"Parameter", "Value", "Note"},
			{"Base Rev", 100, "FY26"},
			{"Growth", 0.10, "YoY"},
			{"Margin", 0.30, "EBITDA"},
			{"WACC", 0.10, "Discount rate"},
		},
	})
	mustCall("excel_name", map[string]any{"path": path, "op": "set", "name": "Growth", "refersTo": "Assumptions!$B$3"})
	mustCall("excel_name", map[string]any{"path": path, "op": "set", "name": "Margin", "refersTo": "Assumptions!$B$4"})
	mustCall("excel_name", map[string]any{"path": path, "op": "set", "name": "WACC", "refersTo": "Assumptions!$B$5"})

	mustCall("excel_write", map[string]any{
		"path": path, "sheet": "DCF", "range": "A1",
		"values": [][]any{
			{"Year", "Revenue", "EBITDA", "PV"},
			{2027, "=Assumptions!$B$2*(1+Growth)", "=B2*Margin", "=C2/((1+WACC)^1)"},
			{2028, "=B2*(1+Growth)", "=B3*Margin", "=C3/((1+WACC)^2)"},
			{2029, "=B3*(1+Growth)", "=B4*Margin", "=C4/((1+WACC)^3)"},
			{"Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)"},
		},
	})
	mustCall("excel_write", map[string]any{
		"path": path, "sheet": "Summary", "range": "A1",
		"values": [][]any{
			{"Metric", "Value"},
			{"3Y PV", "=DCF!D5"},
		},
	})

	// 1. Polish all sheets + auto-populate cached values!
	pol := mustCall("excel_polish", map[string]any{"path": path, "theme": "editorial"})
	if !strings.Contains(pol, "Polished **3** sheet(s)") {
		t.Fatalf("unexpected polish output: %s", pol)
	}
	// Verify cached values were written directly to disk (source=saved has real numbers!).
	saved := mustCall("excel_read", map[string]any{"path": path, "sheet": "Summary", "range": "A1:B2", "source": "saved"})
	if !strings.Contains(saved, "→ 90") {
		t.Fatalf("expected cached value ~90 in saved read after polish:\n%s", saved)
	}

	// 2. Model Health Audit (clean model should score 100/100 A+!).
	aud := mustCall("excel_analyze", map[string]any{"path": path, "op": "audit"})
	if !strings.Contains(aud, "100/100 (A+)") {
		t.Errorf("clean model should score 100/100:\n%s", aud)
	}

	// 3. 2-Way Sensitivity + Heatmap Sheet Writer.
	sens := mustCall("excel_analyze", map[string]any{
		"path": path, "op": "sensitivity",
		"output":     "Summary!B2",
		"rowInput":   "WACC",
		"rowValues":  []float64{0.08, 0.10, 0.12},
		"colInput":   "Growth",
		"colValues":  []float64{0.05, 0.10, 0.15},
		"writeSheet": "Sensitivity",
	})
	if !strings.Contains(sens, "Wrote styled heatmap sheet `Sensitivity`") {
		t.Errorf("sensitivity missing sheet confirmation:\n%s", sens)
	}

	// 4. Goal Seek: solve for Growth to hit 3Y PV = 100.
	gs := mustCall("excel_analyze", map[string]any{
		"path": path, "op": "goal_seek",
		"output":      "Summary!B2",
		"byChanging":  "Growth",
		"targetValue": 100.0,
	})
	if !strings.Contains(gs, "Converged") || !strings.Contains(gs, "100.00") {
		t.Errorf("goal_seek did not converge cleanly:\n%s", gs)
	}

	// 5. Tornado Driver Ranking + Chart Sheet Writer.
	tor := mustCall("excel_analyze", map[string]any{
		"path": path, "op": "tornado",
		"output":     "Summary!B2",
		"shockPct":   0.10,
		"writeSheet": "Tornado",
	})
	if !strings.Contains(tor, "Margin") || !strings.Contains(tor, "Wrote styled Tornado analysis sheet `Tornado`") {
		t.Errorf("tornado unexpected:\n%s", tor)
	}
}
