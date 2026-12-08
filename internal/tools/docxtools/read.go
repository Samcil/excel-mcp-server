package docxtools

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/docx"
	"office-mcp/internal/tool"
)

type readArgs struct {
	tool.Document
	Section string `json:"section,omitempty" jsonschema:"Read only the section whose heading contains this text (case-insensitive), up to the next heading of equal or higher level"`
	Start   int    `json:"start,omitempty" jsonschema:"1-based starting block index (default 1)"`
	Limit   int    `json:"limit,omitempty" jsonschema:"Maximum number of blocks to return (default 100)"`
	Include string `json:"include,omitempty" jsonschema:"Comma-separated extras to append: headers, comments, tracked (or all)"`
	tool.Format
}

func (a *readArgs) Normalize() error {
	if a.Start < 0 {
		return fmt.Errorf("start must be >= 1, not %d", a.Start)
	}
	if a.Start == 0 {
		a.Start = 1
	}
	if a.Limit <= 0 {
		a.Limit = 100
	}
	return tool.First(a.ResolvePath(), a.Format.Check())
}

func (a *readArgs) wants(name string) bool {
	if a.Include == "" {
		return false
	}
	for _, part := range strings.Split(a.Include, ",") {
		p := strings.TrimSpace(strings.ToLower(part))
		if p == "all" || p == name {
			return true
		}
	}
	return false
}

var readSpec = tool.Spec[readArgs]{
	Name:   "docx_read",
	Title:  "Read Word document",
	Effect: tool.Reads,
	Description: `Read the content of a Word (.docx) document as Markdown or JSON: headings, paragraphs and tables in document order, with optional section filtering, block paging, and reviewer comments / tracked changes / headers.`,
	Run: runRead,
}

type readReport struct {
	TotalBlocks    int                  `json:"totalBlocks"`
	Start          int                  `json:"start"`
	Returned       int                  `json:"returned"`
	HasMore        bool                 `json:"hasMore,omitempty"`
	Blocks         []docx.Block         `json:"blocks"`
	Headers        []string             `json:"headers,omitempty"`
	Footers        []string             `json:"footers,omitempty"`
	Comments       []docx.Comment       `json:"comments,omitempty"`
	TrackedChanges []docx.TrackedChange `json:"trackedChanges,omitempty"`
}

func runRead(ctx context.Context, env *tool.Env, a *readArgs) (*tool.Result, error) {
	var rep *readReport
	err := env.Store.ReadDocument(ctx, a.Path, func(doc *docx.Doc) error {
		blocks := doc.Blocks
		if a.Section != "" {
			blocks = sliceSection(blocks, a.Section)
			if len(blocks) == 0 {
				return fmt.Errorf("no heading matching %q found", a.Section)
			}
		}
		total := len(blocks)
		startIdx := min(a.Start-1, total)
		endIdx := min(startIdx+a.Limit, total)
		rep = &readReport{
			TotalBlocks: total,
			Start:       a.Start,
			Returned:    endIdx - startIdx,
			HasMore:     endIdx < total,
			Blocks:      blocks[startIdx:endIdx],
		}
		if a.wants("headers") {
			rep.Headers = doc.Headers
			rep.Footers = doc.Footers
		}
		if a.wants("comments") {
			rep.Comments = doc.Comments
		}
		if a.wants("tracked") {
			rep.TrackedChanges = doc.TrackedChanges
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
	for _, b := range rep.Blocks {
		switch b.Kind {
		case "heading":
			lvl := max(1, min(b.HeadingLevel, 6))
			r.Heading(lvl, "%s", b.Text)
		case "table":
			r.Linef("_Table %d (block %d)_", b.TableIndex, b.Index)
			if len(b.Rows) > 0 {
				header := b.Rows[0]
				body := b.Rows[1:]
				r.Table(header, body)
			}
		default:
			r.Linef("%s", b.Text)
		}
	}
	if len(rep.Headers) > 0 {
		r.Heading(3, "Headers")
		for _, h := range rep.Headers {
			r.Bullet("%s", h)
		}
	}
	if len(rep.Footers) > 0 {
		r.Heading(3, "Footers")
		for _, f := range rep.Footers {
			r.Bullet("%s", f)
		}
	}
	if len(rep.Comments) > 0 {
		r.Heading(3, "Comments (%d)", len(rep.Comments))
		rows := make([][]string, len(rep.Comments))
		for i, c := range rep.Comments {
			rows[i] = []string{c.ID, c.Author, c.Date, c.Text}
		}
		r.Table([]string{"ID", "Author", "Date", "Comment"}, rows)
	}
	if len(rep.TrackedChanges) > 0 {
		r.Heading(3, "Tracked changes (%d)", len(rep.TrackedChanges))
		rows := make([][]string, len(rep.TrackedChanges))
		for i, tc := range rep.TrackedChanges {
			rows[i] = []string{fmt.Sprint(tc.Block), tc.Kind, tc.Author, tc.Text}
		}
		r.Table([]string{"Block", "Kind", "Author", "Text"}, rows)
	}
	if rep.HasMore {
		r.Note("Showing blocks %d–%d of %d. Next: start=%d.", rep.Start, rep.Start+rep.Returned-1, rep.TotalBlocks, rep.Start+rep.Returned)
	}
	return r, nil
}

func sliceSection(blocks []docx.Block, query string) []docx.Block {
	q := strings.ToLower(strings.TrimSpace(query))
	start := -1
	startLvl := 0
	for i, b := range blocks {
		if b.Kind == "heading" && strings.Contains(strings.ToLower(b.Text), q) {
			start = i
			startLvl = b.HeadingLevel
			break
		}
	}
	if start < 0 {
		return nil
	}
	end := len(blocks)
	for i := start + 1; i < len(blocks); i++ {
		if blocks[i].Kind == "heading" && blocks[i].HeadingLevel <= startLvl {
			end = i
			break
		}
	}
	return blocks[start:end]
}
