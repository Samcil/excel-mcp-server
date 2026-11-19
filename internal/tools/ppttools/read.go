package ppttools

import (
	"context"
	"errors"
	"fmt"
	"slices"
	"strings"

	"office-mcp/internal/pptx"
	"office-mcp/internal/tool"
)

type readArgs struct {
	tool.Presentation
	SlideSelection
	IncludePictures bool `json:"includePictures,omitempty" jsonschema:"Attach each embedded picture as an image (markdown format only). Default false: pictures are listed with their alt text"`
	tool.Format
}

func (a *readArgs) Normalize() error {
	if a.IncludePictures && a.JSON() {
		return errors.New("includePictures attaches images, which only the markdown format carries; drop one of them")
	}
	return tool.First(a.ResolvePath(), a.SlideSelection.Check(), a.Format.Check())
}

// Picture limits keep one reply to a size clients accept.
const (
	maxPictures     = 20
	maxPictureBytes = 8 << 20
)

var readSpec = tool.Spec[readArgs]{
	Name:   "pptx_read",
	Title:  "Read slides",
	Effect: tool.Reads,
	Description: `Read the full content of slides: every shape's text in reading order (title first, then top to bottom and left to right), tables as Markdown tables, charts with their type, title, series and cached data, hyperlinks, speaker notes, and reviewer comments with author, initials, date and replies.

Pictures are listed with their alt text; set includePictures to receive them as images. For how a slide looks (layout, colours, diagrams) use pptx_render.

Slides are numbered from 1; omit slides to read the whole deck. Hidden slides are included and marked.`,
	Run: runRead,
}

func runRead(ctx context.Context, env *tool.Env, a *readArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadPresentation(ctx, a.Path, func(d *pptx.Deck) error {
		slides, err := a.Pick(d)
		if err != nil {
			return err
		}
		if a.JSON() {
			res = tool.JSON(map[string]any{"path": d.Path, "slides": slides})
			return nil
		}
		w := &slideWriter{ctx: ctx, r: tool.New(), deck: d, pictures: a.IncludePictures}
		for _, s := range slides {
			w.slide(s)
		}
		w.footer()
		res = w.r
		return nil
	})
	return res, err
}

type slideWriter struct {
	ctx      context.Context
	r        *tool.Result
	deck     *pptx.Deck
	pictures bool

	titleShown              bool // the slide's title shape was folded into its heading
	attached, attachedBytes int
	skipped                 []string
}

func (w *slideWriter) slide(s *pptx.Slide) {
	r := w.r
	w.titleShown = false
	r.Heading(2, "%s", slideHeading(s))
	var facts []string
	if s.Layout != "" {
		facts = append(facts, "layout "+s.Layout)
	}
	if s.Section != "" {
		facts = append(facts, "section "+s.Section)
	}
	facts = append(facts, "role "+string(s.Role()))
	if s.Hidden {
		facts = append(facts, "**hidden** (skipped in a slideshow)")
	}
	r.Linef("%s", strings.Join(facts, " · "))
	empty := true
	for _, sh := range s.Shapes {
		if w.shape(s, sh) {
			empty = false
		}
	}
	if empty {
		r.Linef("")
		r.Linef("_No text or data on this slide._")
	}
	if s.Notes != "" {
		r.Heading(3, "Speaker notes")
		r.Linef("%s", s.Notes)
	}
	if len(s.Comments) > 0 {
		r.Heading(3, "Comments (%d)", s.CommentCount())
		for _, c := range s.Comments {
			w.comment(c, 0)
		}
	}
}

// shape writes one shape and reports whether it wrote anything.
func (w *slideWriter) shape(s *pptx.Slide, sh *pptx.Shape) bool {
	r := w.r
	wrote := true
	switch sh.Kind {
	case pptx.KindText:
		if !w.titleShown && s.Title != "" && oneLine(sh.Text) == oneLine(s.Title) {
			w.titleShown = true // already the heading
			wrote = false
			break
		}
		r.Linef("")
		r.Linef("%s", sh.Text)
	case pptx.KindTable:
		r.Linef("")
		r.Linef("_Table %q_", sh.Name)
		if sh.Table != nil && len(sh.Table.Rows) > 0 {
			r.Table(sh.Table.Rows[0], sh.Table.Rows[1:])
		}
	case pptx.KindChart:
		w.chart(sh)
	case pptx.KindSmartArt:
		r.Linef("")
		r.Linef("_SmartArt %q_", sh.Name)
		if sh.Text != "" {
			r.Linef("%s", sh.Text)
		}
	case pptx.KindPicture:
		w.picture(s, sh)
	case pptx.KindEmbedded:
		r.Linef("")
		r.Linef("_Embedded object %q (%s): its content lives in the embedded file and is not read here; pptx_render shows it._", sh.Name, sh.ProgID)
	case pptx.KindMedia:
		r.Linef("")
		r.Linef("_Media %q_", sh.Name)
	case pptx.KindGroup:
		wrote = false
		for _, c := range sh.Children {
			if w.shape(s, c) {
				wrote = true
			}
		}
	default:
		wrote = false
	}
	for _, l := range sh.Hyperlinks {
		if l.Text != "" {
			r.Linef("")
			r.Linef("Link: %s → %s", l.Text, l.Target)
		} else {
			r.Linef("")
			r.Linef("Link on %q → %s", sh.Name, l.Target)
		}
		wrote = true
	}
	if sh.AltText != "" && sh.Kind != pptx.KindPicture && sh.Kind != pptx.KindGroup {
		r.Linef("")
		r.Linef("_Alt text of %q: %s_", sh.Name, oneLine(sh.AltText))
	}
	return wrote
}

func (w *slideWriter) chart(sh *pptx.Shape) {
	r := w.r
	ch := sh.Chart
	r.Linef("")
	if ch == nil {
		r.Linef("_Chart %q (no data)_", sh.Name)
		return
	}
	title := ""
	if ch.Title != "" {
		title = ": " + ch.Title
	}
	r.Linef("_Chart %q, %s%s_", sh.Name, ch.Type, title)
	if len(ch.Series) == 0 {
		return
	}
	// One table when every series shares the first one's categories.
	cats := ch.Series[0].Categories
	shared := true
	for _, s := range ch.Series {
		if !slices.Equal(s.Categories, cats) {
			shared = false
		}
	}
	if shared {
		header := []string{"Category"}
		for i, s := range ch.Series {
			header = append(header, seriesName(s, i))
		}
		n := len(cats)
		for _, s := range ch.Series {
			n = max(n, len(s.Values))
		}
		rows := make([][]string, n)
		for i := range rows {
			row := []string{at(cats, i)}
			for _, s := range ch.Series {
				row = append(row, at(s.Values, i))
			}
			rows[i] = row
		}
		r.Table(header, rows)
		return
	}
	for i, s := range ch.Series {
		r.Bullet("%s: categories [%s]; values [%s]", seriesName(s, i), strings.Join(s.Categories, ", "), strings.Join(s.Values, ", "))
	}
}

func seriesName(s pptx.Series, i int) string {
	if s.Name != "" {
		return s.Name
	}
	return fmt.Sprintf("Series %d", i+1)
}

func at(xs []string, i int) string {
	if i < len(xs) {
		return xs[i]
	}
	return ""
}

func (w *slideWriter) picture(s *pptx.Slide, sh *pptx.Shape) {
	r := w.r
	desc := fmt.Sprintf("Picture %q", sh.Name)
	if sh.Picture != nil && sh.Picture.Format != "" {
		desc += " (" + sh.Picture.Format + ")"
	}
	if sh.AltText != "" {
		desc += ", alt text: " + oneLine(sh.AltText)
	}
	r.Linef("")
	r.Linef("_%s_", desc)
	if !w.pictures || sh.Picture == nil {
		return
	}
	label := fmt.Sprintf("slide %d %q", s.Number, sh.Name)
	if sh.Picture.Linked != "" {
		w.skipped = append(w.skipped, label+": linked from "+sh.Picture.Linked)
		return
	}
	if w.deck.Pictures == nil {
		w.skipped = append(w.skipped, label+": this backend cannot export pictures")
		return
	}
	if w.attached >= maxPictures {
		w.skipped = append(w.skipped, label+": picture limit reached")
		return
	}
	data, mime, err := w.deck.Pictures.Picture(w.ctx, s.Number, sh.Picture)
	switch {
	case err != nil:
		w.skipped = append(w.skipped, label+": "+err.Error())
	case !webImage(mime):
		w.skipped = append(w.skipped, fmt.Sprintf("%s: %s cannot be sent as an image; pptx_render shows it", label, sh.Picture.Format))
	case w.attachedBytes+len(data) > maxPictureBytes:
		w.skipped = append(w.skipped, label+": size limit reached")
	default:
		w.attached++
		w.attachedBytes += len(data)
		caption := fmt.Sprintf("Slide %d, %s", s.Number, desc)
		r.ImageOf(data, mime, caption)
	}
}

func webImage(mime string) bool {
	switch mime {
	case "image/png", "image/jpeg", "image/gif", "image/webp":
		return true
	}
	return false
}

func (w *slideWriter) comment(c *pptx.Comment, depth int) {
	who := c.Author
	if who == "" {
		who = "(unknown author)"
	}
	if c.Initials != "" {
		who += " (" + c.Initials + ")"
	}
	meta := ""
	if c.Date != "" {
		meta = ", " + c.Date
	}
	if c.Resolved {
		meta += ", resolved"
	}
	prefix := strings.Repeat("  ", depth) + "- "
	if depth > 0 {
		prefix += "reply: "
	}
	w.r.Linef("%s**%s**%s: %s", prefix, who, meta, oneLine(c.Text))
	for _, rp := range c.Replies {
		w.comment(rp, depth+1)
	}
}

func (w *slideWriter) footer() {
	if w.attached > 0 {
		w.r.Note("%d picture(s) attached below, in slide order.", w.attached)
	}
	if len(w.skipped) > 0 {
		w.r.Note("Pictures not attached:\n%s", "- "+strings.Join(w.skipped, "\n- "))
	}
}
