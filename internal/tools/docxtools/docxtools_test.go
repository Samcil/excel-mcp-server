package docxtools

import (
	"archive/zip"
	"context"
	"path/filepath"
	"strings"
	"testing"

	"office-mcp/internal/lint"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

func TestDocxToolsRoundTrip(t *testing.T) {
	st := store.New(store.Options{})
	t.Cleanup(st.Close)
	env := &tool.Env{Store: st, PageCells: 4000}
	ctx := context.Background()
	path := filepath.Join(t.TempDir(), "memo.docx")

	// 1. Create a structured document.
	wa := &writeArgs{
		Path:  path,
		Op:    "create",
		Title: "Quarterly Valuation Memo",
		Blocks: []blockArg{
			{Kind: "heading", Level: 1, Text: "Executive Summary"},
			{Kind: "paragraph", Text: "Status: Draft valuation under WACC 9.5%."},
			{Kind: "heading", Level: 2, Text: "Key Metrics"},
			{Kind: "table", Rows: [][]string{{"Metric", "Value"}, {"NPV", "$420M"}, {"IRR", "14%"}}},
		},
	}
	if err := wa.Normalize(); err != nil {
		t.Fatal(err)
	}
	if _, err := writeSpec.Run(ctx, env, wa); err != nil {
		t.Fatal(err)
	}

	// 2. Append a new section + bullet.
	wa2 := &writeArgs{
		Path: path,
		Op:   "append",
		Blocks: []blockArg{
			{Kind: "heading", Level: 1, Text: "Next Steps"},
			{Kind: "bullet", Text: "Finalize sensitivity table"},
		},
	}
	if err := wa2.Normalize(); err != nil {
		t.Fatal(err)
	}
	if _, err := writeSpec.Run(ctx, env, wa2); err != nil {
		t.Fatal(err)
	}

	// 3. Replace text + update table cell.
	wa3 := &writeArgs{Path: path, Op: "replace_text", Query: "Draft", Replacement: "Final"}
	if err := wa3.Normalize(); err != nil {
		t.Fatal(err)
	}
	if _, err := writeSpec.Run(ctx, env, wa3); err != nil {
		t.Fatal(err)
	}

	wa4 := &writeArgs{Path: path, Op: "set_table", TableIndex: 1, StartRow: 1, StartCol: 1, Values: [][]string{{"$455M"}}}
	if err := wa4.Normalize(); err != nil {
		t.Fatal(err)
	}
	if _, err := writeSpec.Run(ctx, env, wa4); err != nil {
		t.Fatal(err)
	}

	// 4. Inspect.
	ia := &inspectArgs{Document: tool.Document{Path: path}}
	if err := ia.Normalize(); err != nil {
		t.Fatal(err)
	}
	inspRes, err := inspectSpec.Run(ctx, env, ia)
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{"Quarterly Valuation Memo", "Executive Summary", "Key Metrics", "Next Steps", "1 tables"} {
		if !strings.Contains(inspRes.String(), want) {
			t.Errorf("inspect output missing %q:\n%s", want, inspRes.String())
		}
	}

	// 5. Read with section filter ("Key Metrics").
	ra := &readArgs{Document: tool.Document{Path: path}, Section: "Key Metrics"}
	if err := ra.Normalize(); err != nil {
		t.Fatal(err)
	}
	readRes, err := readSpec.Run(ctx, env, ra)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(readRes.String(), "$455M") || strings.Contains(readRes.String(), "Next Steps") {
		t.Errorf("section read unexpected:\n%s", readRes.String())
	}

	// 6. Search.
	fa := &findArgs{Document: tool.Document{Path: path}, Query: "Final"}
	if err := fa.Normalize(); err != nil {
		t.Fatal(err)
	}
	findRes, err := findSpec.Run(ctx, env, fa)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(findRes.String(), "Final valuation") {
		t.Errorf("find output missing replacement:\n%s", findRes.String())
	}
}

func TestDocxNativeChartAndRender(t *testing.T) {
	st := store.New(store.Options{})
	t.Cleanup(st.Close)
	env := &tool.Env{Store: st, PageCells: 4000}
	ctx := context.Background()
	path := filepath.Join(t.TempDir(), "chart_memo.docx")

	wa := &writeArgs{
		Path:     path,
		Op:       "create",
		Theme:    "tillflow",
		Title:    "TillFlow FY27 Plan",
		Subtitle: "Revenue & Cash Bridge",
		Blocks: []blockArg{
			{Kind: "heading", Level: 1, Text: "Recurring Revenue"},
			{
				Kind: "chart",
				Text: "Figure 1 — Ending ARR by Tier (GH₵M)",
				Chart: &chartArg{
					Type:       "stacked_column",
					Title:      "Ending ARR (GH₵M)",
					Categories: []string{"FY26E", "FY27E", "FY28E", "FY29E"},
					Series: []chartSeriesArg{
						{Name: "Starter", Values: []float64{2.1, 3.0, 4.4, 6.5}},
						{Name: "Growth", Values: []float64{5.1, 7.5, 11.0, 16.1}},
						{Name: "Pro", Values: []float64{3.8, 5.6, 8.2, 12.1}},
					},
				},
			},
		},
	}
	if err := wa.Normalize(); err != nil {
		t.Fatal(err)
	}
	if _, err := writeSpec.Run(ctx, env, wa); err != nil {
		t.Fatal(err)
	}

	// Verify word/charts/chart1.xml exists inside the .docx zip.
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	foundChart := false
	for _, f := range zr.File {
		if f.Name == "word/charts/chart1.xml" {
			foundChart = true
		}
	}
	zr.Close()
	if !foundChart {
		t.Fatal("expected word/charts/chart1.xml in generated .docx")
	}

	// Verify Fable's structural linter reports 0 errors on the native-chart .docx!
	rep, err := lint.File(path)
	if err != nil {
		t.Fatal(err)
	}
	if rep.Errors > 0 {
		t.Fatalf("lint reported %d error(s): %+v", rep.Errors, rep.Issues)
	}

	// Verify pure-Go docx_render produces PNG pages cleanly.
	ra := &docxRenderArgs{Path: path, Width: 800}
	if err := ra.Normalize(); err != nil {
		t.Fatal(err)
	}
	if _, err := renderSpec.Run(ctx, env, ra); err != nil {
		t.Fatalf("docx_render failed: %v", err)
	}
}
