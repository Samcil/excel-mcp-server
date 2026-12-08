package docxtools

import (
	"context"
	"fmt"
	"regexp"
	"strings"

	"office-mcp/internal/docx"
	"office-mcp/internal/tool"
)

type findArgs struct {
	tool.Document
	Query      string `json:"query" jsonschema:"Text or regular expression (regex=true) to search for (case-insensitive)"`
	Regex      bool   `json:"regex,omitempty" jsonschema:"Treat query as an RE2 regular expression"`
	MaxResults int    `json:"maxResults,omitempty" jsonschema:"Most matches to list (default 100)"`
	tool.Format
}

func (a *findArgs) Normalize() error {
	if strings.TrimSpace(a.Query) == "" {
		return fmt.Errorf("query is required")
	}
	if a.MaxResults <= 0 {
		a.MaxResults = 100
	}
	return tool.First(a.ResolvePath(), a.Format.Check())
}

var findSpec = tool.Spec[findArgs]{
	Name:   "docx_find",
	Title:  "Search Word document",
	Effect: tool.Reads,
	Description: `Search a Word (.docx) document for text or a regular expression across paragraphs, headings, table cells, headers, footers and comments.`,
	Run: runFind,
}

type findHit struct {
	Where   string `json:"where"`
	Snippet string `json:"snippet"`
}

type findReport struct {
	Query     string    `json:"query"`
	Total     int       `json:"total"`
	Hits      []findHit `json:"hits"`
	Truncated bool      `json:"truncated,omitempty"`
}

func runFind(ctx context.Context, env *tool.Env, a *findArgs) (*tool.Result, error) {
	var test func(string) bool
	if a.Regex {
		re, err := regexp.Compile("(?i)" + a.Query)
		if err != nil {
			return nil, fmt.Errorf("invalid regex %q: %w", a.Query, err)
		}
		test = re.MatchString
	} else {
		q := strings.ToLower(a.Query)
		test = func(s string) bool { return strings.Contains(strings.ToLower(s), q) }
	}

	rep := &findReport{Query: a.Query}
	add := func(where, text string) {
		if !test(text) {
			return
		}
		rep.Total++
		if len(rep.Hits) < a.MaxResults {
			if len(text) > 180 {
				text = text[:180] + "…"
			}
			rep.Hits = append(rep.Hits, findHit{Where: where, Snippet: text})
		} else {
			rep.Truncated = true
		}
	}

	err := env.Store.ReadDocument(ctx, a.Path, func(doc *docx.Doc) error {
		for _, b := range doc.Blocks {
			switch b.Kind {
			case "table":
				for rIdx, row := range b.Rows {
					for cIdx, cell := range row {
						add(fmt.Sprintf("block %d (table %d row %d col %d)", b.Index, b.TableIndex, rIdx+1, cIdx+1), cell)
					}
				}
			default:
				add(fmt.Sprintf("block %d (%s)", b.Index, b.Kind), b.Text)
			}
		}
		for i, h := range doc.Headers {
			add(fmt.Sprintf("header %d", i+1), h)
		}
		for i, f := range doc.Footers {
			add(fmt.Sprintf("footer %d", i+1), f)
		}
		for _, c := range doc.Comments {
			add(fmt.Sprintf("comment %s (%s)", c.ID, c.Author), c.Text)
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	if a.JSON() {
		return tool.JSON(rep), nil
	}
	r := tool.New()
	r.Linef("**%d match(es)** for %q.", rep.Total, rep.Query)
	if len(rep.Hits) > 0 {
		rows := make([][]string, len(rep.Hits))
		for i, h := range rep.Hits {
			rows[i] = []string{h.Where, h.Snippet}
		}
		r.Table([]string{"Where", "Text"}, rows)
	}
	if rep.Truncated {
		r.Note("Showing first %d matches; raise maxResults to see more.", a.MaxResults)
	}
	return r, nil
}
