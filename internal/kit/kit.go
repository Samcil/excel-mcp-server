package kit

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"office-mcp/internal/dna"
)

// Result lists what Build wrote.
type Result struct {
	Dir          string   `json:"dir"`
	Files        []string `json:"files"`
	Deck         string   `json:"deck"`
	DeckTemplate string   `json:"deckTemplate"`
	Doc          string   `json:"doc"`
	DocTemplate  string   `json:"docTemplate"`
	Book         string   `json:"book"`
	BookTemplate string   `json:"bookTemplate"`
	Spec         string   `json:"spec"`
	Guide        string   `json:"guide"`
}

func slug(name string) string {
	var b strings.Builder
	for _, r := range name {
		switch {
		case r >= 'a' && r <= 'z', r >= 'A' && r <= 'Z', r >= '0' && r <= '9':
			b.WriteRune(r)
		case b.Len() > 0 && !strings.HasSuffix(b.String(), "-"):
			b.WriteByte('-')
		}
	}
	return strings.Trim(b.String(), "-")
}

// Build writes a company template kit from a brand spec: a deck, a document
// and a workbook, each as a true Office template and as an openable starter,
// plus the mark, the spec and a guide. Every file is built from the same
// tokens, so the three formats cannot drift apart.
func Build(spec dna.Spec, outDir string) (*Result, error) {
	t := NewTokens(spec)
	art := RenderMark(t)
	if err := os.MkdirAll(filepath.Join(outDir, "logo"), 0o755); err != nil {
		return nil, err
	}
	base := slug(t.Name)
	if base == "" {
		base = "Company"
	}
	res := &Result{Dir: outDir}
	add := func(p string) string { res.Files = append(res.Files, p); return p }
	p := func(name string) string { return filepath.Join(outDir, name) }

	res.DeckTemplate = add(p(base + "-deck.potx"))
	res.Deck = add(p(base + "-deck.pptx"))
	res.DocTemplate = add(p(base + "-document.dotx"))
	res.Doc = add(p(base + "-document.docx"))
	res.BookTemplate = add(p(base + "-workbook.xltx"))
	res.Book = add(p(base + "-workbook.xlsx"))
	for path, parts := range map[string]map[string][]byte{
		res.DeckTemplate: buildDeckParts(t, art, true), res.Deck: buildDeckParts(t, art, false),
		res.DocTemplate: buildDocParts(t, art, true), res.Doc: buildDocParts(t, art, false),
		res.BookTemplate: buildBookParts(t, true), res.Book: buildBookParts(t, false),
	} {
		if err := writeZip(path, parts); err != nil {
			return nil, err
		}
	}
	for name, data := range map[string][]byte{
		"logo/mark.png": art.Tile, "logo/mark-reversed.png": art.TileReversed, "logo/lockup.png": art.Lockup, "logo/lockup-reversed.png": art.LockupReversed,
		"logo/lockup.svg": []byte(art.SVG), "logo/lockup-reversed.svg": []byte(art.SVGReversed),
	} {
		if err := os.WriteFile(add(p(name)), data, 0o644); err != nil {
			return nil, err
		}
	}
	res.Spec = add(p("brand.json"))
	if err := dna.SaveSpec(res.Spec, spec); err != nil {
		return nil, err
	}
	res.Guide = add(p("KIT.md"))
	if err := os.WriteFile(res.Guide, []byte(guide(t, art, base)), 0o644); err != nil {
		return nil, err
	}
	return res, nil
}

// guide is the human-readable brand spec that ships with the kit.
func guide(t Tokens, art MarkArt, base string) string {
	var b strings.Builder
	w := func(format string, args ...any) { fmt.Fprintf(&b, format+"\n", args...) }
	w("# %s template kit\n", t.Name)
	if t.Tagline != "" {
		w("> %s\n", t.Tagline)
	}
	w("Built by `office-mcp kit` from `brand.json` (discovery confidence %.0f%%). The deck, the document and the workbook share one theme, one palette and one set of type roles.\n", t.Spec.Confidence*100)
	w("## Files\n")
	w("| File | What it is |\n|---|---|")
	w("| `%s-deck.potx` / `.pptx` | Slide master + 11 named layouts on a 12-column grid |", base)
	w("| `%s-document.dotx` / `.docx` | A4 page with an offset text column and a full paragraph, character and table style sheet |", base)
	w("| `%s-workbook.xltx` / `.xlsx` | Cover, summary, data and a living guide to %d named cell styles |", base, len(BookStyles(t)))
	w("| `logo/` | Mark and lockup, positive and reversed, PNG and SVG |")
	w("| `brand.json` | The machine-readable spec every file was built from |\n")
	w("## Colour\n")
	w("| Role | Hex | Confidence | Evidence |\n|---|---|---|---|")
	for _, c := range t.Spec.Colors {
		ev := ""
		if len(c.Evidence) > 0 {
			ev = c.Evidence[0]
		}
		w("| %s | `%s` | %.0f%% | %s |", c.Role, c.Hex, c.Confidence*100, ev)
	}
	w("\nOne signal colour (`accent`). Status colours are for status only.\n")
	w("## Type\n")
	w("| Role | Brand face | In Office files | Why |\n|---|---|---|---|")
	for _, f := range t.Spec.Type {
		w("| %s | %s | **%s** | %s |", f.Role, f.Brand, f.Office, f.Why)
	}
	w("\n## Deck layouts\n")
	w("Slide %.3f × %.1f in. Margins %.2f in, 12 columns, %.1f in gutters. Fill slots by the names below.\n", slideW, slideH, marginX, gutter)
	w("| Layout | Ground | Slots |\n|---|---|---|")
	aspect := float64(art.LockupW) / float64(max(art.LockupH, 1))
	for _, l := range deckLayouts(t, aspect) {
		var slots []string
		for _, e := range l.els {
			if e.kind == "ph" && e.ph != "ftr" && e.ph != "sldNum" {
				slots = append(slots, e.name)
			}
		}
		ground := "light"
		switch l.bg {
		case t.Dark:
			ground = "dark"
		case t.Accent:
			ground = "accent"
		case t.SurfaceAlt:
			ground = "tint"
		}
		w("| %s | %s | %s |", l.name, ground, strings.Join(slots, ", "))
	}
	w("\n## Document styles\n")
	w("| Style | Kind | Face | Size |\n|---|---|---|---|")
	for _, s := range docStyles(t) {
		face := s.R.font
		switch {
		case s.R.theme == "major":
			face = t.Display
		case face == "":
			face = t.Body
		}
		size := s.R.size
		if size == 0 {
			size = 10.5
		}
		w("| %s | %s | %s | %g pt |", s.Name, s.Kind, face, size)
	}
	w("\nTable styles: `%s Ledger` (hairlines, no fills, no vertical rules) and `%s KPI Strip`.\n", t.Name, t.Name)
	w("## Workbook cell styles\n")
	w("| Style | Use it for |\n|---|---|")
	for _, s := range BookStyles(t) {
		w("| %s | %s |", s.Name, s.Purpose)
	}
	w("\n## Filling the templates\n")
	w("```\noffice-mcp fill -template %s-deck.potx -data deck.json -out out.pptx\n```\n", base)
	w("```json\n{\"slides\": [{\"layout\": \"Cover\", \"slots\": {\"Kicker\": \"BOARD PAPER\", \"Title\": \"A title with a _serif accent_\", \"Subtitle\": \"…\"}}]}\n```")
	w("\nDocuments take `tokens` and `blocks` (style + text, table, image, kpis); workbooks take `tokens`, `cells` and `rows`. Address a rows block by its defined name (`Data_Rows`, `Summary_Ledger`): rows the data does not use are hidden, so the total sits under the last real row. `office-mcp validate` checks the result.")
	return b.String()
}
