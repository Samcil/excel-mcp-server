package dna

import (
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"strings"
)

// Markdown renders the audit as a document a person can read top to bottom:
// what the brand is, how sure the audit is, and what is wrong with the
// source templates.
func (a *Audit) Markdown() string {
	var b strings.Builder
	p := func(format string, args ...any) { fmt.Fprintf(&b, format+"\n", args...) }
	s := a.Spec
	p("# Brand DNA audit: %s", s.Name)
	p("")
	if s.Tagline != "" {
		p("> %s", s.Tagline)
		p("")
	}
	errs, warns, infos := 0, 0, 0
	for _, d := range a.Diagnostics {
		switch d.Level {
		case "error":
			errs++
		case "warn":
			warns++
		default:
			infos++
		}
	}
	p("Overall confidence **%.0f%%** from %d source file(s): %s.", s.Confidence*100, len(a.Sources), strings.Join(a.Sources, ", "))
	p("Diagnostics: %d error(s), %d warning(s), %d note(s).", errs, warns, infos)
	p("")

	p("## Palette")
	p("")
	p("| Role | Hex | Confidence | Contrast | Evidence |")
	p("|---|---|---|---|---|")
	for _, c := range s.Colors {
		on := "on ground"
		if c.Role == "inkOnDark" || c.Role == "accentOnDark" {
			on = "on dark ground"
		}
		p("| %s | `%s` | %.0f%% | %.1f:1 %s | %s |", c.Role, c.Hex, c.Confidence*100, c.Contrast, on, strings.Join(c.Evidence, "; "))
	}
	p("")

	p("## Typography")
	p("")
	p("| Role | Brand face | Declared fallback chain | Office face | Weights | Resolution |")
	p("|---|---|---|---|---|---|")
	for _, t := range s.Type {
		w := "-"
		if len(t.Weights) > 0 {
			w = strings.Trim(strings.Join(strings.Fields(fmt.Sprint(t.Weights)), ", "), "[]")
		}
		p("| %s | %s | %s | **%s** | %s | %s |", t.Role, t.Brand, strings.Join(t.Stack, " > "), t.Office, w, t.Why)
	}
	p("")
	if len(s.Scale) > 0 {
		p("### Type scale")
		p("")
		p("| Step | Family | Web (px) | Slide (pt) | Page (pt) | Weight | Leading | Tracking | Case | Source |")
		p("|---|---|---|---|---|---|---|---|---|---|")
		for _, st := range s.Scale {
			fam := st.Family
			if st.Italic {
				fam += " italic"
			}
			web := "-"
			if st.MaxPx > 0 {
				web = fmt.Sprintf("%.4g to %.4g", st.MinPx, st.MaxPx)
			}
			p("| %s | %s | %s | %s | %s | %s | %s | %s | %s | %s |", st.Role, fam, web, num(st.SlidePt), num(st.PagePt), numInt(st.Weight), num(st.LineHeight), em(st.TrackingEm), dash(st.Transform), st.Source)
		}
		p("")
	}

	p("## Mark")
	p("")
	if l := s.Logo; l != nil {
		p("- Found in **%s** (`%s`, %s), confidence %.0f%%: %s.", l.Source, l.Media, l.Format, l.Score*100, l.Why)
		if l.WidthPx > 0 {
			p("- Pixel size %d x %d, sha256 `%s`.", l.WidthPx, l.HeightPx, l.SHA256[:16])
		}
		for _, pl := range l.Placements {
			p("- Placement: %s", pl)
		}
		if m := l.Synth; m != nil {
			p("- A CSS monogram, not an image: \"%s\" in %s on a %s tile, corner radius %.0f%% of the side, weight %d, tracking %+.2fem. The kit redraws it as vector and PNG.", m.Text, m.Ink, m.Fill, m.RadiusRatio*100, m.Weight, m.TrackingEm)
		}
		if l.Exported != "" {
			p("- Extracted to `%s`.", l.Exported)
		}
	} else {
		p("No mark was found in any source.")
	}
	p("")

	if v := s.Voice; v.Words > 0 {
		p("## Voice")
		p("")
		p("Measured over %d words in %d sentences: **%.1f words per sentence**, %s person, %.0f%% questions, %.1f contractions per 100 words, currency %s, %s-case headings.",
			v.Words, v.Sentences, v.AvgSentence, v.Person, v.QuestionShare*100, v.Contractions, dash(v.Currency), dash(v.HeadingCase))
		p("")
		list := func(label string, items []string, limit int) {
			if len(items) == 0 {
				return
			}
			if len(items) > limit {
				items = items[:limit]
			}
			p("- **%s:** %s", label, strings.Join(items, " | "))
		}
		list("Traits", v.Traits, 8)
		list("Taglines", v.Taglines, 3)
		list("Kickers", v.Kickers, 8)
		list("Headlines", v.Headlines, 8)
		list("Calls to action", v.CTAs, 5)
		p("")
	}
	if len(s.Restraint) > 0 {
		p("## Design rules observed")
		p("")
		for _, r := range s.Restraint {
			p("- %s", r)
		}
		p("")
	}

	for _, d := range a.Decks {
		p("## Deck: %s", filepath.Base(d.Path))
		p("")
		p("%s slide (%d x %d EMU), %d slide(s), %d master(s), %d chart(s), %d table(s). %.0f%% of slide text sits in layout placeholders.",
			d.Aspect, d.SlideW, d.SlideH, d.Slides, len(d.Masters), d.Charts, d.Tables, d.InSlotShare*100)
		g := d.Grid
		p("Grid: margins L %.1f%% R %.1f%% T %.1f%% B %.1f%%, up to %d column(s), gutter %.1f%% (agreement %.0f%%).",
			g.MarginLeft*100, g.MarginRight*100, g.MarginTop*100, g.MarginBottom*100, g.Columns, g.Gutter*100, g.Confidence*100)
		p("")
		for _, m := range d.Masters {
			p("**Master `%s`**, theme \"%s\" (%s / %s), title %s %.4gpt, %d furniture shape(s).", m.Part, m.Theme.Name, m.Theme.MajorFont, m.Theme.MinorFont, m.Title.Font, m.Title.SizePt, len(m.Furniture))
			p("")
			p("| Layout | Role | Conf. | Ground | Used by | Slots (name: type @ x,y w x h, face size) |")
			p("|---|---|---|---|---|---|")
			for _, l := range m.Layouts {
				var slots []string
				for _, sl := range l.Slots {
					slots = append(slots, fmt.Sprintf("`%s`: %s @ %.0f%%,%.0f%% %.0f%% x %.0f%%, %s %.4gpt", sl.Name, sl.PhType, sl.Box.FX*100, sl.Box.FY*100, sl.Box.FW*100, sl.Box.FH*100, sl.Text.Font, sl.Text.SizePt))
				}
				p("| %s | %s | %.0f%% | %s | %d | %s |", l.Name, l.Role, l.RoleConfidence*100, dash(l.Background), l.UsedBy, strings.Join(slots, "<br>"))
			}
			p("")
		}
		usage(&b, "Colours in use", d.ColorUse, 8)
		usage(&b, "Fonts in use", d.FontUse, 6)
		usage(&b, "Sizes in use (pt)", d.SizeUse, 8)
		if len(d.Tokens) > 0 {
			p("Fill tokens: %s", strings.Join(d.Tokens, ", "))
		}
		p("")
	}
	for _, d := range a.Docs {
		p("## Document: %s", filepath.Base(d.Path))
		p("")
		pg := d.Page
		p("%s %s, margins T %.0f B %.0f L %.0f R %.0f pt, text column %.0f pt (about %d characters per line), %d column(s). %d paragraph(s); %.0f%% of text is formatted by hand.",
			pg.Paper, pg.Orientation, pg.MarginTop, pg.MarginBottom, pg.MarginLeft, pg.MarginRight, pg.TextWidthPt, pg.Measure, pg.Columns, d.Paragraphs, d.DirectShare*100)
		p("")
		p("| Style | Role | Face | Size | Weight | Colour | Before / after | Leading | Keep with next | Uses |")
		p("|---|---|---|---|---|---|---|---|---|---|")
		for _, st := range d.Styles {
			wt := "regular"
			if st.Text.Bold {
				wt = "bold"
			}
			if st.Text.Italic {
				wt += " italic"
			}
			if st.Text.Caps != "" {
				wt += " caps"
			}
			p("| %s | %s | %s | %.4gpt | %s | %s | %.4g / %.4g | %s | %v | %d |", st.Name, dash(st.Role), st.Text.Font, st.Text.SizePt, wt, dash(st.Text.Color), st.SpaceBefore, st.SpaceAfter, num(st.LineHeight), st.KeepNext, st.Uses)
		}
		p("")
		for _, t := range d.Tables {
			p("- Table `%s` (%d use(s)): header fill %s, header ink %s, bold %v, banding %v, outer borders %v, vertical rules %v, rule %s, numerics right-aligned %v.",
				t.Style, t.Uses, dash(t.HeaderFill), dash(t.HeaderInk), t.HeaderBold, t.Banding, t.OuterBorders, t.VerticalRule, dash(t.RuleColor), t.NumericRight)
		}
		for _, f := range d.Furnishings {
			p("- %s `%s`: \"%s\" fields %v media %v", f.Kind, f.Part, f.Text, f.Fields, f.Media)
		}
		for _, f := range d.Fonts {
			if f.AltName != "" || f.Embedded {
				p("- Font table: %s (altName %s, embedded %v)", f.Name, dash(f.AltName), f.Embedded)
			}
		}
		if len(d.Tokens)+len(d.Controls)+len(d.Fields) > 0 {
			p("- Fill slots: tokens %v, content controls %v, fields %v", d.Tokens, d.Controls, d.Fields)
		}
		p("")
	}
	for _, bk := range a.Books {
		p("## Workbook: %s", filepath.Base(bk.Path))
		p("")
		p("%d sheet(s), %d defined name(s), %d named cell style(s). Body face %s %.4gpt; header rows %s on %s.",
			len(bk.Sheets), bk.Names, len(bk.NamedStyles), bk.BodyFont, bk.BodySize, dash(bk.HeaderInk), dash(bk.HeaderFill))
		p("")
		p("| Sheet | Role | Cells | Formulas | Gridlines | Freeze | Charts | Cond. formats | Print |")
		p("|---|---|---|---|---|---|---|---|---|")
		for _, sh := range bk.Sheets {
			pr := "portrait"
			if sh.Landscape {
				pr = "landscape"
			}
			if sh.FitToPage {
				pr += ", fit to page"
			}
			p("| %s | %s | %d | %.0f%% | %v | %s | %d | %d | %s |", sh.Name, sh.Role, sh.Cells, sh.FormulaShare*100, sh.Gridlines, dash(sh.Freeze), sh.Charts, sh.CondFormats, pr)
		}
		p("")
		for _, c := range bk.Conventions {
			p("- Convention (%.0f%%): %s. Evidence: %s.", c.Confidence*100, c.Rule, c.Evidence)
		}
		for _, u := range bk.NumFmtUse {
			p("- Number format `%s` on %d cell(s): %s", u.Value, u.Count, dash(u.Note))
		}
		if len(bk.NamedStyles) > 0 {
			p("- Named styles: %s", strings.Join(bk.NamedStyles, ", "))
		}
		p("")
	}
	if w := a.Web; w != nil {
		p("## Web design system")
		p("")
		p("%d custom properties across %s; %d box-shadow rule(s), %d gradient(s), %d inline SVG(s).", len(w.Vars), strings.Join(w.Files, ", "), w.Shadows, w.Gradients, w.SVGs)
		p("")
		usage(&b, "Most-referenced tokens", w.VarUse, 10)
		usage(&b, "Corner radii", w.Radii, 5)
		for _, f := range w.Facts {
			p("- Fact: %s", f)
		}
		p("")
	}

	p("## Diagnostics")
	p("")
	if len(a.Diagnostics) == 0 {
		p("None.")
	}
	for _, d := range a.Diagnostics {
		p("- **%s** `%s` (%s): %s", d.Level, d.Code, d.Source, d.Message)
	}
	return b.String()
}

func usage(b *strings.Builder, label string, u []Usage, limit int) {
	if len(u) == 0 {
		return
	}
	if len(u) > limit {
		u = u[:limit]
	}
	parts := make([]string, len(u))
	for i, x := range u {
		parts[i] = fmt.Sprintf("`%s` %dx", x.Value, x.Count)
	}
	fmt.Fprintf(b, "%s: %s\n\n", label, strings.Join(parts, ", "))
}

func num(v float64) string {
	if v == 0 {
		return "-"
	}
	return fmt.Sprintf("%.4g", v)
}

func numInt(v int) string {
	if v == 0 {
		return "-"
	}
	return fmt.Sprint(v)
}

func em(v float64) string {
	if v == 0 {
		return "-"
	}
	return fmt.Sprintf("%+.3gem", v)
}

func dash(s string) string {
	if s == "" {
		return "-"
	}
	return s
}

// Write saves brand.json (the spec), audit.json (everything) and
// BRAND_AUDIT.md into dir and returns the three paths.
func (a *Audit) Write(dir string) (specPath, auditPath, mdPath string, err error) {
	if err = os.MkdirAll(dir, 0o755); err != nil {
		return
	}
	specPath, auditPath, mdPath = filepath.Join(dir, "brand.json"), filepath.Join(dir, "audit.json"), filepath.Join(dir, "BRAND_AUDIT.md")
	if err = SaveSpec(specPath, a.Spec); err != nil {
		return
	}
	data, e := json.MarshalIndent(a, "", "  ")
	if e != nil {
		err = e
		return
	}
	if err = os.WriteFile(auditPath, append(data, '\n'), 0o644); err != nil {
		return
	}
	err = os.WriteFile(mdPath, []byte(a.Markdown()), 0o644)
	return
}
