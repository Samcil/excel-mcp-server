package ooxml

import (
	"os"
	"strings"
	"testing"
	"time"
)

// TestRealWorkbook runs against a real workbook named by OFFICE_MCP_REAL_XLSM.
// It guards the readers moved out of v1 against regressions on files too large
// and too confidential to commit as fixtures.
func TestRealWorkbook(t *testing.T) {
	path := os.Getenv("OFFICE_MCP_REAL_XLSM")
	if path == "" {
		t.Skip("OFFICE_MCP_REAL_XLSM not set")
	}
	p, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	sheets, err := p.Sheets()
	if err != nil || len(sheets) == 0 {
		t.Fatalf("Sheets: %v %v", sheets, err)
	}
	for _, s := range sheets {
		dim, _ := p.Dimension(s.Name)
		t.Logf("%-32s %-28s %-10s %s", s.Name, s.Part, s.Visibility, dim)
	}
	vba, err := p.VBA()
	if err != nil {
		t.Fatalf("VBA: %v", err)
	}
	var all strings.Builder
	for name, src := range vba {
		all.WriteString(name + "\n" + src)
	}
	t.Logf("VBA modules: %d, %d chars", len(vba), all.Len())
	charts, err := p.Charts()
	if err != nil {
		t.Fatalf("Charts: %v", err)
	}
	t.Logf("charts: %d", len(charts))
	meta, err := p.Metadata()
	if err != nil {
		t.Fatalf("Metadata: %v", err)
	}
	t.Logf("external links: %d, slicers: %d", len(meta.ExternalLinks), len(meta.Slicers))
}

// TestRealBoundsTrustExcelsDimension: Excel keeps <dimension> right, so the
// last-cell check must accept it on every sheet, and stay cheap.
func TestRealBoundsTrustExcelsDimension(t *testing.T) {
	path := os.Getenv("OFFICE_MCP_REAL_XLSM")
	if path == "" {
		t.Skip("OFFICE_MCP_REAL_XLSM not set")
	}
	p, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	sheets, _ := p.Sheets()
	start := time.Now()
	for _, s := range sheets {
		if s.IsChart {
			continue
		}
		dim, _ := p.Dimension(s.Name)
		got, err := p.Bounds(s.Name)
		if err != nil {
			t.Fatal(err)
		}
		if dim.Cells() > 1 && got != dim {
			t.Errorf("%s: Bounds %s, but Excel recorded %s", s.Name, got, dim)
		}
	}
	t.Logf("Bounds of %d sheets: %v", len(sheets), time.Since(start))
}
