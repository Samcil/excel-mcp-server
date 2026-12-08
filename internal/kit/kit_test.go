package kit_test

import (
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"office-mcp/internal/dna"
	"office-mcp/internal/kit"
	"office-mcp/internal/lint"
)

// spec is a synthetic test brand with distinct palette and fonts, so tests verify generic discovery.
// a default: a warm ground, a green accent, different faces.
func spec() dna.Spec {
	color := func(role, hex string) dna.ColorToken {
		return dna.ColorToken{Role: role, Hex: hex, Confidence: 0.9, Evidence: []string{"test fixture"}}
	}
	font := func(role, face string) dna.FontChoice {
		return dna.FontChoice{Role: role, Brand: face, Office: face, Why: "fixture"}
	}
	return dna.Spec{
		Schema: dna.SchemaID, Name: "Baobab Foods", Tagline: "Grown here.", Footer: "Baobab Foods Ltd · Confidential", Confidence: 0.9,
		Colors: []dna.ColorToken{
			color("ground", "#FBF8F1"), color("surface", "#F1ECDF"), color("surfaceAlt", "#E6DFCC"), color("rule", "#D9D1BC"),
			color("ink", "#1B1A17"), color("inkMuted", "#5F5B52"), color("accent", "#1F6F4A"), color("accentDeep", "#0F3D29"),
			color("accentSoft", "#4FA57C"), color("darkGround", "#0C2419"), color("inkOnDark", "#FFFFFF"), color("accentOnDark", "#A9DFC3"),
			color("positive", "#1F8A4C"), color("warning", "#C77800"), color("negative", "#B3261E"), color("input", "#1F6F4A"),
		},
		Type:  []dna.FontChoice{font("display", "Arial"), font("body", "Arial"), font("serif", "Times New Roman"), font("mono", "Courier New")},
		Voice: dna.Voice{Currency: "£"},
	}
}

func build(t *testing.T) *kit.Result {
	t.Helper()
	res, err := kit.Build(spec(), t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	return res
}

func clean(t *testing.T, file string, allowWarnings ...string) *lint.Report {
	t.Helper()
	rep, err := lint.File(file)
	if err != nil {
		t.Fatalf("%s: %v", filepath.Base(file), err)
	}
	for _, is := range rep.Issues {
		allowed := false
		for _, a := range allowWarnings {
			allowed = allowed || is.Code == a
		}
		if is.Level == "error" || !allowed {
			t.Errorf("%s: %s %s: %s", filepath.Base(file), is.Level, is.Code, is.Message)
		}
	}
	return rep
}

// Every file of a fresh kit is a structurally sound package.
func TestKitIsValid(t *testing.T) {
	res := build(t)
	for _, f := range []string{res.DeckTemplate, res.DocTemplate, res.BookTemplate, res.Book} {
		clean(t, f)
	}
	clean(t, res.Deck, "deck.empty")
	clean(t, res.Doc, "text.unfilled-token")
}

// Create, then discover: auditing the kit must recover the spec it was built
// from. This is the test that ties the two halves of the engine together.
func TestDiscoveryRecoversTheKit(t *testing.T) {
	res := build(t)
	want := spec()

	deck, _, err := dna.AuditDeck(res.DeckTemplate, "")
	if err != nil {
		t.Fatal(err)
	}
	if len(deck.Masters) != 1 || len(deck.Masters[0].Layouts) != 11 {
		t.Fatalf("want 1 master with 11 layouts, got %d masters", len(deck.Masters))
	}
	roles := map[string]string{}
	for _, l := range deck.Masters[0].Layouts {
		roles[l.Name] = l.Role
		if len(l.Slots) == 0 {
			t.Errorf("layout %s has no slots", l.Name)
		}
		for _, s := range l.Slots {
			if s.Box.W <= 0 || s.Box.X+s.Box.W > deck.SlideW+1 || s.Box.Y+s.Box.H > deck.SlideH+1 {
				t.Errorf("layout %s slot %s is off the slide: %+v", l.Name, s.ShapeName, s.Box)
			}
		}
	}
	for name, role := range map[string]string{"Cover": "cover", "Section": "section", "Closing": "closing", "Table": "table", "Chart": "chart"} {
		if roles[name] != role {
			t.Errorf("layout %s: role %q, want %q", name, roles[name], role)
		}
	}
	if got := deck.Masters[0].Theme.Colors["accent1"]; !strings.EqualFold(got, want.Color("accent")) {
		t.Errorf("theme accent1 = %s, want %s", got, want.Color("accent"))
	}

	doc, _, err := dna.AuditDoc(res.DocTemplate, "")
	if err != nil {
		t.Fatal(err)
	}
	styles := map[string]dna.StyleProfile{}
	for _, s := range doc.Styles {
		styles[s.Name] = s
	}
	if s := styles["Title"]; s.Text.SizePt != 36 || !s.Text.Bold || s.Text.Font != "Arial" {
		t.Errorf("Title resolved to %+v, want 36 pt bold Arial", s.Text)
	}
	if s := styles["Quote"]; !s.Text.Italic || s.Text.Font != "Times New Roman" {
		t.Errorf("Quote resolved to %+v, want italic Times New Roman", s.Text)
	}
	if doc.Page.MarginLeft <= doc.Page.MarginRight {
		t.Errorf("page should be asymmetric: left %.0f pt, right %.0f pt", doc.Page.MarginLeft, doc.Page.MarginRight)
	}

	audit, err := dna.Discover([]string{res.DeckTemplate, res.DocTemplate, res.BookTemplate}, dna.Options{})
	if err != nil {
		t.Fatal(err)
	}
	for _, role := range []string{"accent", "ink", "darkGround"} {
		if got := audit.Spec.Color(role); !strings.EqualFold(got, want.Color(role)) {
			t.Errorf("discovered %s = %s, want %s", role, got, want.Color(role))
		}
	}
	if got := audit.Spec.Font("display").Brand; got != "Arial" {
		t.Errorf("discovered display face = %q, want Arial", got)
	}
	if audit.Spec.Logo == nil {
		t.Error("the kit's logo was not found")
	}
	if audit.Spec.Name != want.Name {
		t.Errorf("discovered name = %q, want %q (from the Company property)", audit.Spec.Name, want.Name)
	}
}

func fill(t *testing.T, template string, data any, ext string) (string, *kit.FillReport) {
	t.Helper()
	raw, _ := json.Marshal(data)
	out := filepath.Join(t.TempDir(), "out"+ext)
	rep, err := kit.Fill(template, out, raw)
	if err != nil {
		t.Fatal(err)
	}
	return out, rep
}

func TestFillDeck(t *testing.T) {
	res := build(t)
	out, rep := fill(t, res.DeckTemplate, map[string]any{"slides": []map[string]any{
		{"layout": "Cover", "slots": map[string]string{"Kicker": "Annual review", "Title": "Grown _here._", "Subtitle": "A year in the orchard.", "Meta": "2026"}},
		{"layout": "KPI Row", "slots": map[string]string{"Title": "Four numbers", "KPI 1 value": "£4.2m", "kpi 2 VALUE": "312", "KPI 1 label": "Revenue"}},
		{"layout": "table", "slots": map[string]string{"Title": "Sales by region"},
			"table": map[string]any{"header": []string{"Region", "Sales", "Share"}, "rows": [][]string{{"North", "£1,200", "40%"}, {"South", "£1,800", "60%"}}}},
		{"layout": "Closing", "slots": map[string]string{"title": "Thank you", "No such slot": "x"}},
	}}, ".pptx")
	if rep.Slides != 4 {
		t.Errorf("slides = %d, want 4", rep.Slides)
	}
	if len(rep.Warnings) != 1 || !strings.Contains(rep.Warnings[0], "No such slot") {
		t.Errorf("want one warning about the unknown slot, got %v", rep.Warnings)
	}
	lr := clean(t, out)
	if lr.Stats["slides"] != 4 || lr.Stats["tables"] != 1 {
		t.Errorf("stats = %v", lr.Stats)
	}
	deck, _, err := dna.AuditDeck(out, "")
	if err != nil {
		t.Fatal(err)
	}
	if deck.Slides != 4 || deck.InSlotShare < 0.99 {
		t.Errorf("filled deck: %d slides, %.2f of text in placeholders; want 4 and 1.00", deck.Slides, deck.InSlotShare)
	}
	if _, err := kit.Fill(res.DeckTemplate, out, []byte(`{"slides":[{"layout":"Nonexistent"}]}`)); err == nil || !strings.Contains(err.Error(), "Cover") {
		t.Errorf("an unknown layout should fail and list the layouts, got %v", err)
	}
}

// The linter must see what a reviewer would: text too long for its slot, and
// a glyph the face cannot draw.
func TestLintCatchesVisualDefects(t *testing.T) {
	res := build(t)
	long := strings.Repeat("This sentence is far too long for a kicker. ", 12)
	out, _ := fill(t, res.DeckTemplate, map[string]any{"slides": []map[string]any{
		{"layout": "Statement", "slots": map[string]string{"Kicker": long, "Title": "Fine"}},
	}}, ".pptx")
	rep, err := lint.File(out)
	if err != nil {
		t.Fatal(err)
	}
	found := map[string]bool{}
	for _, is := range rep.Issues {
		found[is.Code] = true
	}
	if !found["text.overflow"] {
		t.Errorf("an overflowing kicker was not reported: %+v", rep.Issues)
	}
	if _, ok := dna.FontFile("Times New Roman", false, true); ok && !dna.GlyphCovered("Times New Roman", false, true, '₵') {
		out, _ = fill(t, res.DeckTemplate, map[string]any{"slides": []map[string]any{
			{"layout": "Cover", "slots": map[string]string{"Title": "Prices", "Subtitle": "From GH₵199 a month"}},
		}}, ".pptx")
		rep, _ = lint.File(out)
		ok := false
		for _, is := range rep.Issues {
			ok = ok || is.Code == "text.missing-glyph"
		}
		if !ok {
			t.Errorf("a cedi sign set in a face without one was not reported: %+v", rep.Issues)
		}
	}
}

func TestFillDocument(t *testing.T) {
	res := build(t)
	out, rep := fill(t, res.DocTemplate, map[string]any{
		"tokens": map[string]string{"title": "Annual review", "kicker": "Report", "subtitle": "A year in the orchard", "date": "2026", "author": "Finance", "status": "Final"},
		"blocks": []map[string]any{
			{"style": "Heading 1", "text": "Results"},
			{"style": "Lead", "text": "Revenue grew **18%** and _nobody was surprised._"},
			{"kpis": []map[string]string{{"value": "£4.2m", "label": "Revenue"}, {"value": "312", "label": "Growers"}}},
			{"table": map[string]any{"header": []string{"Region", "Sales"}, "rows": [][]string{{"North", "£1,200"}, {"South", "£1,800"}, {"Total", "£3,000"}}, "totalRow": true}},
			{"items": []string{"One", "Two"}},
			{"style": "No Such Style", "text": "Falls back"},
		},
	}, ".docx")
	if len(rep.Warnings) != 1 || !strings.Contains(rep.Warnings[0], "No Such Style") {
		t.Errorf("want one warning about the unknown style, got %v", rep.Warnings)
	}
	lr := clean(t, out)
	if lr.Stats["tables"] != 2 {
		t.Errorf("tables = %d, want 2 (a ledger and a KPI strip)", lr.Stats["tables"])
	}
	doc, _, err := dna.AuditDoc(out, "")
	if err != nil {
		t.Fatal(err)
	}
	if len(doc.Tokens) != 0 {
		t.Errorf("tokens left in the filled document: %v", doc.Tokens)
	}
	if doc.DirectShare > 0.05 {
		t.Errorf("%.0f%% of runs are hand-formatted; a filled template should use its styles", doc.DirectShare*100)
	}
}

func TestFillWorkbook(t *testing.T) {
	res := build(t)
	out, rep := fill(t, res.BookTemplate, map[string]any{
		"tokens": map[string]string{"title": "Annual review", "kpi1_value": "4200000", "kpi1_label": "REVENUE"},
		"cells":  map[string]any{"Data!E5": 12, "Data!F5": 2.5},
		"rows":   map[string][][]any{"Summary!B12": {{"North", 1200, 1300}, {"South", 1800, 1900}}},
	}, ".xlsx")
	if rep.Cells != 8 {
		t.Errorf("cells written = %d, want 8", rep.Cells)
	}
	lr := clean(t, out)
	if lr.Stats["cellStyles"] < 15 {
		t.Errorf("the filled workbook kept %d named cell styles; the template has 20", lr.Stats["cellStyles"])
	}
	book, _, err := dna.AuditBook(out, "")
	if err != nil {
		t.Fatal(err)
	}
	if len(book.Sheets) != 4 {
		t.Errorf("sheets = %d, want 4", len(book.Sheets))
	}
	if _, err := kit.Fill(res.BookTemplate, out, []byte(`{"cells":{"Nowhere!A1":1}}`)); err == nil {
		t.Error("a cell on a missing sheet should fail")
	}

	// A block addressed by its defined name: unused reserved rows are hidden,
	// and more rows than the template reserves is an error, not an overwrite.
	out, _ = fill(t, res.BookTemplate, map[string]any{"rows": map[string][][]any{"Data_Rows": {{"Jan", "Flour", "Stock", 4, 25}, {"Jan", "Oil", "Stock", 2, 60}}}}, ".xlsx")
	clean(t, out)
	f, err := excelize.OpenFile(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	if v, _ := f.GetCellValue("Data", "C6"); v != "Oil" {
		t.Errorf("Data!C6 = %q, want Oil", v)
	}
	if vis, _ := f.GetRowVisible("Data", 6); !vis {
		t.Error("a filled row was hidden")
	}
	if vis, _ := f.GetRowVisible("Data", 7); vis {
		t.Error("the first unused reserved row should be hidden")
	}
	if total, _ := f.CalcCellValue("Data", "G25"); strings.TrimSpace(total) != "220" { // the number format pads positives
		t.Errorf("total = %s, want 220", total)
	}
	var many [][]any
	for i := 0; i < 21; i++ {
		many = append(many, []any{"Jan", "Item", "Stock", 1, 1})
	}
	raw, _ := json.Marshal(map[string]any{"rows": map[string][][]any{"Data_Rows": many}})
	if _, err := kit.Fill(res.BookTemplate, out+".over.xlsx", raw); err == nil || !strings.Contains(err.Error(), "reserves 20") {
		t.Errorf("overfilling a named block should fail, got %v", err)
	}
	if _, err := kit.Fill(res.BookTemplate, out+".bad.xlsx", []byte(`{"rows":{"No_Such_Block":[[1]]}}`)); err == nil || !strings.Contains(err.Error(), "Data_Rows") {
		t.Errorf("an unknown block should fail and list the blocks, got %v", err)
	}
	_ = os.Remove(out)
}
