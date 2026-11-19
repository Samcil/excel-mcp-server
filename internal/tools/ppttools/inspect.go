package ppttools

import (
	"context"
	"fmt"
	"path/filepath"
	"slices"
	"strconv"
	"strings"

	"office-mcp/internal/pptx"
	"office-mcp/internal/tool"
)

type inspectArgs struct {
	tool.Presentation
	tool.Format
}

func (a *inspectArgs) Normalize() error {
	return tool.First(a.ResolvePath(), a.Format.Check())
}

var inspectSpec = tool.Spec[inspectArgs]{
	Name:   "pptx_inspect",
	Title:  "Map a presentation",
	Effect: tool.Reads,
	Description: `Map a PowerPoint deck: document properties, slide size and orientation, sections, and for every slide its number, title, layout, role, whether it is hidden, has speaker notes or reviewer comments, and what shapes it holds.

Roles: title, section_header, content, data (tables, charts, embedded worksheets), image_heavy, blank. Hidden slides are skipped in a slideshow but still hold content.

Start here on an unfamiliar deck, then read chosen slides with pptx_read or look at them with pptx_render. .pptx and .pptm are read directly without PowerPoint; legacy .ppt needs PowerPoint.`,
	Run: runInspect,
}

func runInspect(ctx context.Context, env *tool.Env, a *inspectArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadPresentation(ctx, a.Path, func(d *pptx.Deck) error {
		if a.JSON() {
			res = tool.JSON(inspectJSON(d))
		} else {
			res = inspectMarkdown(d)
		}
		return nil
	})
	return res, err
}

type slideSummary struct {
	Number       int               `json:"number"`
	Title        string            `json:"title,omitempty"`
	Layout       string            `json:"layout,omitempty"`
	Role         pptx.Role         `json:"role"`
	Section      string            `json:"section,omitempty"`
	Hidden       bool              `json:"hidden"`
	HasNotes     bool              `json:"hasNotes"`
	CommentCount int               `json:"commentCount"`
	Shapes       map[pptx.Kind]int `json:"shapes"`
}

type inspectResult struct {
	Path        string          `json:"path"`
	Backend     string          `json:"backend"`
	Properties  pptx.Properties `json:"properties"`
	SlideWidth  float64         `json:"slideWidthPt"`
	SlideHeight float64         `json:"slideHeightPt"`
	Orientation string          `json:"orientation"`
	SizeName    string          `json:"sizeName,omitempty"`
	Sections    []pptx.Section  `json:"sections"`
	Slides      []slideSummary  `json:"slides"`
}

func summarise(s *pptx.Slide) slideSummary {
	return slideSummary{
		Number: s.Number, Title: s.Title, Layout: s.Layout, Role: s.Role(), Section: s.Section,
		Hidden: s.Hidden, HasNotes: s.Notes != "", CommentCount: s.CommentCount(), Shapes: s.KindCounts(),
	}
}

func inspectJSON(d *pptx.Deck) inspectResult {
	out := inspectResult{
		Path: d.Path, Backend: d.Backend, Properties: d.Properties,
		SlideWidth: d.SlideWidth, SlideHeight: d.SlideHeight, Orientation: d.Orientation(), SizeName: d.SizeName(),
		Sections: d.Sections, Slides: make([]slideSummary, 0, len(d.Slides)),
	}
	if out.Sections == nil {
		out.Sections = []pptx.Section{}
	}
	for _, s := range d.Slides {
		out.Slides = append(out.Slides, summarise(s))
	}
	return out
}

func inspectMarkdown(d *pptx.Deck) *tool.Result {
	r := tool.New()
	r.Heading(1, "%s", filepath.Base(d.Path))
	size := fmt.Sprintf("%s, %g × %g pt", d.Orientation(), round1(d.SlideWidth), round1(d.SlideHeight))
	if n := d.SizeName(); n != "" {
		size = n + " " + size
	}
	r.Linef("**%d slides** · %s · read by %s", len(d.Slides), size, d.Backend)

	p := d.Properties
	props := [][2]string{
		{"Title", p.Title}, {"Subject", p.Subject}, {"Author", p.Author}, {"Last modified by", p.LastModifiedBy},
		{"Company", p.Company}, {"Created", p.Created}, {"Modified", p.Modified}, {"Revision", p.Revision},
		{"Keywords", p.Keywords}, {"Category", p.Category}, {"Description", p.Description},
		{"Template", p.Template}, {"Application", p.Application},
	}
	r.Heading(2, "Properties")
	for _, kv := range props {
		if kv[1] != "" {
			r.Bullet("%s: %s", kv[0], oneLine(kv[1]))
		}
	}

	if len(d.Sections) > 0 {
		r.Heading(2, "Sections")
		rows := make([][]string, 0, len(d.Sections))
		for _, s := range d.Sections {
			span := "(empty)"
			switch {
			case s.SlideCount == 1:
				span = strconv.Itoa(s.FirstSlide)
			case s.SlideCount > 1:
				span = fmt.Sprintf("%d–%d", s.FirstSlide, s.FirstSlide+s.SlideCount-1)
			}
			rows = append(rows, []string{s.Name, span})
		}
		r.Table([]string{"Section", "Slides"}, rows)
	}

	r.Heading(2, "Slides")
	rows := make([][]string, 0, len(d.Slides))
	roles := map[pptx.Role][]int{}
	var hidden, commented []int
	notes := 0
	for _, s := range d.Slides {
		sum := summarise(s)
		roles[sum.Role] = append(roles[sum.Role], s.Number)
		flags := ""
		if s.Hidden {
			flags = "hidden"
			hidden = append(hidden, s.Number)
		}
		if sum.HasNotes {
			notes++
		}
		comments := ""
		if sum.CommentCount > 0 {
			comments = strconv.Itoa(sum.CommentCount)
			commented = append(commented, s.Number)
		}
		rows = append(rows, []string{
			strconv.Itoa(s.Number), oneLine(s.Title), s.Layout, string(sum.Role), flags,
			yes(sum.HasNotes), comments, kindSummary(sum.Shapes),
		})
	}
	header := []string{"#", "Title", "Layout", "Role", "Hidden", "Notes", "Comments", "Shapes"}
	if len(d.Sections) > 0 {
		header = append(header[:3:3], append([]string{"Section"}, header[3:]...)...)
		for i, s := range d.Slides {
			rows[i] = append(rows[i][:3:3], append([]string{s.Section}, rows[i][3:]...)...)
		}
	}
	r.Table(header, rows)

	r.Heading(2, "Summary")
	for _, role := range []pptx.Role{pptx.RoleTitle, pptx.RoleSectionHeader, pptx.RoleContent, pptx.RoleData, pptx.RoleImageHeavy, pptx.RoleBlank} {
		if ns := roles[role]; len(ns) > 0 {
			r.Bullet("%s: %s", role, slideList(ns))
		}
	}
	r.Bullet("speaker notes on %d slide(s); comments on %d slide(s)", notes, len(commented))
	if len(hidden) > 0 {
		r.Bullet("hidden: %s (skipped in a slideshow, often backup or appendix material, still readable)", slideList(hidden))
	}

	var next []string
	if ns := slices.Concat(roles[pptx.RoleData], roles[pptx.RoleContent]); len(ns) > 0 {
		next = append(next, fmt.Sprintf("pptx_read with slides %s for the text, tables and chart data", slideList(slices.Sorted(slices.Values(ns)))))
	}
	if ns := roles[pptx.RoleImageHeavy]; len(ns) > 0 {
		next = append(next, fmt.Sprintf("pptx_render with slides %s, where the picture carries the meaning", slideList(ns)))
	}
	if len(commented) > 0 {
		next = append(next, fmt.Sprintf("pptx_read with slides %s for the reviewer comments", slideList(commented)))
	}
	if len(next) > 0 {
		r.Note("Next: %s.", strings.Join(next, "; "))
	}
	return r
}

func yes(b bool) string {
	if b {
		return "yes"
	}
	return ""
}

func round1(f float64) float64 { return float64(int(f*10+0.5)) / 10 }
