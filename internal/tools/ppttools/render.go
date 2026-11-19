package ppttools

import (
	"context"
	"fmt"

	"office-mcp/internal/excel"
	"office-mcp/internal/pptx"
	"office-mcp/internal/tool"
)

type renderArgs struct {
	tool.Presentation
	SlideSelection
	Width int `json:"width,omitempty" jsonschema:"Image width in pixels; the height follows the slide's shape. Default 1280, at most 4000"`
}

// maxRender bounds the images in one reply.
const maxRender = 20

func (a *renderArgs) Normalize() error {
	if a.Width == 0 {
		a.Width = 1280
	}
	if a.Width < 100 || a.Width > 4000 {
		return fmt.Errorf("width must be between 100 and 4000 pixels, not %d", a.Width)
	}
	return tool.First(a.ResolvePath(), a.SlideSelection.Check())
}

var renderSpec = tool.Spec[renderArgs]{
	Name:   "pptx_render",
	Title:  "Render slides to images",
	Effect: tool.Reads,
	Description: `Render slides to PNG images exactly as PowerPoint draws them: layout, colours, pictures, diagrams and charts. Use it when the look matters or pptx_read cannot show the content (SmartArt, embedded objects, image-heavy slides).

Slides are numbered from 1; omit slides for the whole deck, up to 20 images per call. Needs Microsoft PowerPoint on Windows; the file is opened read-only in a hidden PowerPoint and the clipboard is never used.`,
	Run: runRender,
}

func runRender(ctx context.Context, env *tool.Env, a *renderArgs) (*tool.Result, error) {
	if !env.Store.HasPowerPoint() {
		return nil, fmt.Errorf("pptx_render needs Microsoft PowerPoint, which is not available here; pptx_read gives the text and data: %w", excel.ErrUnsupported)
	}
	slides := a.SlideSelection.Slides
	var rest []int
	if len(slides) == 0 {
		err := env.Store.ReadPresentation(ctx, a.Path, func(d *pptx.Deck) error {
			for _, s := range d.Slides {
				slides = append(slides, s.Number)
			}
			return nil
		})
		if err != nil {
			return nil, err
		}
	}
	if len(slides) > maxRender {
		slides, rest = slides[:maxRender], slides[maxRender:]
	}
	r := tool.New()
	r.Linef("%d slide image(s), %d pixels wide.", len(slides), a.Width)
	err := env.Store.RenderSlides(ctx, a.Path, slides, a.Width, func(s *pptx.Slide, png []byte) error {
		caption := slideHeading(s)
		if s.Hidden {
			caption += " (hidden)"
		}
		r.Image(png, caption)
		return nil
	})
	if err != nil {
		return nil, err
	}
	if len(rest) > 0 {
		r.Note("Only the first %d slides are rendered per call; render slides %s next.", maxRender, slideList(rest))
	}
	return r, nil
}
