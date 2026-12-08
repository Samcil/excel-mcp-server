package docxtools

import (
	"context"
	"fmt"

	"office-mcp/internal/docx"
	"office-mcp/internal/paths"
	"office-mcp/internal/tool"
)

type docxRenderArgs struct {
	Path  string `json:"path" jsonschema:"Absolute path of the Word document (.docx or .dotx) to render to paginated PNG images"`
	Pages []int  `json:"pages,omitempty" jsonschema:"Optional 1-based page numbers to render (default: all pages, up to 20 per call)"`
	Width int    `json:"width,omitempty" jsonschema:"Page image width in pixels (default 1240, between 300 and 3200)"`
}

func (a *docxRenderArgs) Normalize() error {
	p, err := paths.Resolve(a.Path, ".docx", ".dotx")
	if err != nil {
		return err
	}
	a.Path = p
	if a.Width == 0 {
		a.Width = 1240
	}
	if a.Width < 300 || a.Width > 3200 {
		return fmt.Errorf("width must be between 300 and 3200 pixels, not %d", a.Width)
	}
	for _, pg := range a.Pages {
		if pg < 1 {
			return fmt.Errorf("page numbers are 1-based, got %d", pg)
		}
	}
	return nil
}

var renderSpec = tool.Spec[docxRenderArgs]{
	Name:   "docx_render",
	Title:  "Render Word document pages to PNG images",
	Effect: tool.Reads,
	Description: `Render a Word (.docx or .dotx) document to paginated high-DPI PNG images in pure Go (no Microsoft Word installation required), showing the executive masthead, typography hierarchy, KPI strips, callouts, pull quotes, embedded visuals, tables, and running headers/footers.`,
	Run: runDocxRender,
}

func runDocxRender(ctx context.Context, env *tool.Env, a *docxRenderArgs) (*tool.Result, error) {
	allPages, err := docx.RenderPagesOOXML(a.Path, a.Width)
	if err != nil {
		return nil, err
	}
	selected := a.Pages
	if len(selected) == 0 {
		for i := range allPages {
			selected = append(selected, i+1)
		}
	}
	if len(selected) > 20 {
		selected = selected[:20]
	}

	r := tool.New()
	r.Linef("Rendered %d page(s) of `%s` (%d total pages, %d px wide).", len(selected), a.Path, len(allPages), a.Width)
	for _, pNum := range selected {
		if pNum < 1 || pNum > len(allPages) {
			return nil, fmt.Errorf("page %d does not exist; document has %d page(s)", pNum, len(allPages))
		}
		r.Image(allPages[pNum-1], fmt.Sprintf("Page %d of %d", pNum, len(allPages)))
	}
	return r, nil
}
