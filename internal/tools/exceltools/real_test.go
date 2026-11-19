package exceltools

import (
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"office-mcp/internal/tool"
)

// TestRealWorkbook runs the three tools on a real workbook named by
// OFFICE_MCP_REAL_XLSM. Exports go to a temporary folder only.
func TestRealWorkbook(t *testing.T) {
	path := os.Getenv("OFFICE_MCP_REAL_XLSM")
	if path == "" {
		t.Skip("OFFICE_MCP_REAL_XLSM not set")
	}
	env := newEnv(t)
	wb := tool.Workbook{Path: path}
	timed := func(name string, fn func() string) string {
		start := time.Now()
		out := fn()
		t.Logf("%s: %.2f s, %d bytes", name, time.Since(start).Seconds(), len(out))
		return out
	}
	cold := timed("inspect cold", func() string { return mustRun(t, env, inspectSpec, &inspectArgs{Workbook: wb}) })
	timed("inspect warm", func() string { return mustRun(t, env, inspectSpec, &inspectArgs{Workbook: wb}) })
	if !strings.Contains(cold, "veryHidden") {
		t.Errorf("the very hidden sheet should be flagged:\n%s", cold)
	}
	t.Logf("\n%s", cold)

	full := timed("inspect names+formulas cold", func() string {
		return mustRun(t, env, inspectSpec, &inspectArgs{Workbook: wb, Include: []string{"names", "formulas"}})
	})
	timed("inspect names+formulas warm", func() string {
		return mustRun(t, env, inspectSpec, &inspectArgs{Workbook: wb, Include: []string{"names", "formulas"}})
	})
	if !strings.Contains(full, "Defined names") || !strings.Contains(full, "Formula families: ") {
		t.Errorf("detail sections missing")
	}
	if os.Getenv("OFFICE_MCP_REAL_VERBOSE") != "" {
		t.Logf("\n%s", full)
	}

	first := firstSheet(t, wb.Path)
	refs := timed("find references to the first sheet", func() string {
		return mustRun(t, env, findSpec, &findArgs{Workbook: wb, What: "references", Query: first, MaxResults: 10})
	})
	t.Logf("\n%s", refs)
	errs := timed("find errors", func() string {
		return mustRun(t, env, findSpec, &findArgs{Workbook: wb, What: "errors", MaxResults: 10})
	})
	t.Logf("\n%s", errs)

	out := t.TempDir()
	summary := timed("export model", func() string {
		return mustRun(t, env, exportSpec, &exportArgs{Workbook: wb, To: "model", Out: out})
	})
	t.Logf("\n%s", summary)
	matches, _ := filepath.Glob(filepath.Join(out, "*.model.json"))
	if len(matches) != 1 {
		t.Fatalf("model file not written: %v", matches)
	}
	b, _ := os.ReadFile(matches[0])
	var pm portModel
	if err := json.Unmarshal(b, &pm); err != nil {
		t.Fatalf("model JSON does not parse: %v", err)
	}
	t.Logf("model: %d inputs, %d families, %d steps, %d outputs, %d udf calls, cellOrder sheets %d, notes %v",
		len(pm.Inputs), len(pm.Families), len(pm.Calculation), len(pm.Outputs), len(pm.UDFCalls), len(pm.CellOrder), pm.Notes)
	vba := timed("export vba", func() string { return mustRun(t, env, exportSpec, &exportArgs{Workbook: wb, To: "vba", Out: out}) })
	t.Logf("\n%s", vba)
	if keep := os.Getenv("OFFICE_MCP_REAL_KEEP"); keep != "" {
		os.WriteFile(filepath.Join(keep, "inspect-full.md"), []byte(full), 0o644)
		os.WriteFile(filepath.Join(keep, "model.json"), b, 0o644)
	}
}
