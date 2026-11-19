package ppttools

import (
	"context"
	"errors"
	"fmt"
	"regexp"
	"strconv"
	"strings"

	"office-mcp/internal/pptx"
	"office-mcp/internal/tool"
)

type findArgs struct {
	tool.Presentation
	Query         string `json:"query" jsonschema:"Text to look for. With regex set, an RE2 regular expression"`
	Regex         bool   `json:"regex,omitempty" jsonschema:"Treat query as a regular expression (Go RE2 syntax). Default false: plain text"`
	CaseSensitive bool   `json:"caseSensitive,omitempty" jsonschema:"Match letter case exactly. Default false"`
	SlideSelection
	MaxResults int `json:"maxResults,omitempty" jsonschema:"Most matches to return. Default 200"`
	tool.Format

	re *regexp.Regexp
}

func (a *findArgs) Normalize() error {
	if strings.TrimSpace(a.Query) == "" {
		return errors.New("query is required")
	}
	if a.MaxResults <= 0 {
		a.MaxResults = 200
	}
	pattern := a.Query
	if !a.Regex {
		pattern = regexp.QuoteMeta(pattern)
	}
	if !a.CaseSensitive {
		pattern = "(?i)" + pattern
	}
	re, err := regexp.Compile(pattern)
	if err != nil {
		return fmt.Errorf("query is not a valid regular expression: %w", err)
	}
	a.re = re
	return tool.First(a.ResolvePath(), a.SlideSelection.Check(), a.Format.Check())
}

var findSpec = tool.Spec[findArgs]{
	Name:   "pptx_find",
	Title:  "Find text in a presentation",
	Effect: tool.Reads,
	Description: `Search a deck for text: shape text (including grouped shapes and SmartArt), table cells, chart titles, series and category names, speaker notes, and reviewer comments and replies. Hidden slides are searched too.

Case-insensitive plain text by default; set regex for a regular expression and caseSensitive for exact case. Each match reports its slide, where it was found, and a snippet around it. Follow up with pptx_read on the slides that matter.`,
	Run: runFind,
}

type match struct {
	Slide   int    `json:"slide"`
	Title   string `json:"title,omitempty"`
	Hidden  bool   `json:"hidden,omitempty"`
	Where   string `json:"where"`
	Snippet string `json:"snippet"`
}

func runFind(ctx context.Context, env *tool.Env, a *findArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadPresentation(ctx, a.Path, func(d *pptx.Deck) error {
		slides, err := a.Pick(d)
		if err != nil {
			return err
		}
		var matches []match
		total := 0
		onSlides := map[int]bool{}
		for _, s := range slides {
			searchSlide(s, func(where, text string) {
				for _, loc := range a.re.FindAllStringIndex(text, -1) {
					if loc[0] == loc[1] {
						continue // an empty match finds nothing useful
					}
					total++
					onSlides[s.Number] = true
					if len(matches) < a.MaxResults {
						matches = append(matches, match{s.Number, oneLine(s.Title), s.Hidden, where, snippet(text, loc)})
					}
				}
			})
		}
		if a.JSON() {
			if matches == nil {
				matches = []match{}
			}
			res = tool.JSON(map[string]any{"query": a.Query, "total": total, "slides": len(onSlides), "matches": matches})
			return nil
		}
		res = findMarkdown(a, matches, total, len(onSlides))
		return nil
	})
	return res, err
}

// searchSlide calls visit for every searchable piece of text on the slide.
func searchSlide(s *pptx.Slide, visit func(where, text string)) {
	s.Walk(func(sh *pptx.Shape) {
		name := strconv.Quote(sh.Name)
		if sh.Text != "" {
			where := "shape " + name
			switch {
			case sh.IsTitle():
				where = "title"
			case sh.Kind == pptx.KindSmartArt:
				where = "SmartArt " + name
			}
			visit(where, sh.Text)
		}
		if sh.AltText != "" {
			visit("alt text of "+name, sh.AltText)
		}
		if sh.Table != nil {
			for r, row := range sh.Table.Rows {
				for c, cell := range row {
					if cell != "" {
						visit(fmt.Sprintf("table %s row %d col %d", name, r+1, c+1), cell)
					}
				}
			}
		}
		if ch := sh.Chart; ch != nil {
			if ch.Title != "" {
				visit("chart "+name+" title", ch.Title)
			}
			for i, ser := range ch.Series {
				if ser.Name != "" {
					visit(fmt.Sprintf("chart %s series %d name", name, i+1), ser.Name)
				}
				if len(ser.Categories) > 0 && i == 0 {
					visit("chart "+name+" categories", strings.Join(ser.Categories, " | "))
				}
			}
		}
	})
	if s.Notes != "" {
		visit("speaker notes", s.Notes)
	}
	var comments func([]*pptx.Comment, string)
	comments = func(cs []*pptx.Comment, kind string) {
		for _, c := range cs {
			who := c.Author
			if who == "" {
				who = "unknown author"
			}
			visit(kind+" by "+who, c.Text)
			comments(c.Replies, "reply")
		}
	}
	comments(s.Comments, "comment")
}

// snippet shows about 60 characters either side of the match, with the match
// in bold.
func snippet(text string, loc []int) string {
	const span = 60
	start, end := loc[0], loc[1]
	from, to := max(0, start-span), min(len(text), end+span)
	for from > 0 && !utf8Start(text[from]) {
		from--
	}
	for to < len(text) && !utf8Start(text[to]) {
		to++
	}
	pre, hit, post := text[from:start], text[start:end], text[end:to]
	if from > 0 {
		pre = "…" + pre
	}
	if to < len(text) {
		post += "…"
	}
	clean := func(s string) string { return strings.Join(strings.Fields(s), " ") }
	out := clean(pre)
	if strings.HasSuffix(pre, " ") || strings.HasSuffix(pre, "\n") {
		out += " "
	}
	out += "**" + clean(hit) + "**"
	if strings.HasPrefix(post, " ") || strings.HasPrefix(post, "\n") {
		out += " "
	}
	return out + clean(post)
}

func utf8Start(b byte) bool { return b&0xC0 != 0x80 }

func findMarkdown(a *findArgs, matches []match, total, slides int) *tool.Result {
	r := tool.New()
	if total == 0 {
		return tool.Text("No matches for %q.", a.Query)
	}
	r.Linef("**%d match(es)** for %q on %d slide(s).", total, a.Query, slides)
	rows := make([][]string, 0, len(matches))
	for _, m := range matches {
		slide := strconv.Itoa(m.Slide)
		if m.Hidden {
			slide += " (hidden)"
		}
		rows = append(rows, []string{slide, m.Title, m.Where, m.Snippet})
	}
	r.Table([]string{"Slide", "Title", "Where", "Snippet"}, rows)
	if total > len(matches) {
		r.Note("Showing the first %d of %d matches; raise maxResults or narrow slides to see the rest.", len(matches), total)
	}
	return r
}
