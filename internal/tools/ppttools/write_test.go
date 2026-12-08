package ppttools

import (
	"context"
	"path/filepath"
	"strings"
	"testing"

	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

func TestPPTXWriteRoundTrip(t *testing.T) {
	st := store.New(store.Options{})
	t.Cleanup(st.Close)
	env := &tool.Env{Store: st, PageCells: 4000}
	ctx := context.Background()
	path := filepath.Join(t.TempDir(), "deck.pptx")

	runWrite := func(a *pptWriteArgs) string {
		t.Helper()
		if err := a.Normalize(); err != nil {
			t.Fatalf("normalize: %v", err)
		}
		res, err := writeSpec.Run(ctx, env, a)
		if err != nil {
			t.Fatalf("run %s: %v", a.Op, err)
		}
		return res.String()
	}

	// 1. Create a 2-slide deck with a table and notes.
	runWrite(&pptWriteArgs{
		Path: path,
		Op:   "create",
		DeckSlides: []slideContentArg{
			{Title: "Q1 Review", Bullets: []string{"Revenue: $120M", "Status: Draft"}, Notes: "Check Draft numbers"},
			{Title: "Metrics", Table: [][]string{{"Metric", "Val"}, {"IRR", "14%"}, {"WACC", "9.5%"}}},
		},
	})

	// 2. Preview replace_text (should not write).
	prev := runWrite(&pptWriteArgs{Path: path, Op: "replace_text", Query: "Draft", Replacement: "Final", Preview: true})
	if !strings.Contains(prev, "Preview") || !strings.Contains(prev, "2") {
		t.Fatalf("unexpected preview: %s", prev)
	}
	// Apply replace_text.
	runWrite(&pptWriteArgs{Path: path, Op: "replace_text", Query: "Draft", Replacement: "Final"})

	// 3. Update table cell on slide 2 (row 1, col 1 -> "18%").
	runWrite(&pptWriteArgs{
		Path:     path,
		Op:       "set_table",
		Slide:    2,
		StartRow: 1,
		StartCol: 1,
		Values:   [][]string{{"18%"}},
	})

	// 4. Add a 3rd slide and update its notes.
	runWrite(&pptWriteArgs{Path: path, Op: "add_slide", Title: "Next Steps", Bullets: []string{"Ship v2"}})
	runWrite(&pptWriteArgs{Path: path, Op: "set_notes", Slide: 3, Notes: "Confirm release tag"})

	// 5. Read back via pptx_read and verify all mutations landed and cache refreshed.
	ra := &readArgs{Presentation: tool.Presentation{Path: path}}
	if err := ra.Normalize(); err != nil {
		t.Fatal(err)
	}
	readRes, err := readSpec.Run(ctx, env, ra)
	if err != nil {
		t.Fatal(err)
	}
	txt := readRes.String()
	for _, want := range []string{"Status: Final", "Check Final numbers", "18%", "Next Steps", "Confirm release tag"} {
		if !strings.Contains(txt, want) {
			t.Errorf("read output missing %q:\n%s", want, txt)
		}
	}

	// 6. Delete slide 3 and verify 2 slides remain.
	runWrite(&pptWriteArgs{Path: path, Op: "delete_slide", Slides: []int{3}})
	ia := &inspectArgs{Presentation: tool.Presentation{Path: path}}
	if err := ia.Normalize(); err != nil {
		t.Fatal(err)
	}
	inspRes, err := inspectSpec.Run(ctx, env, ia)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(inspRes.String(), "**2 slides**") {
		t.Errorf("expected 2 slides after delete:\n%s", inspRes.String())
	}
}
