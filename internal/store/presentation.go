package store

import (
	"context"
	"fmt"
	"path/filepath"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/pptx"
)

// PowerPoint drives a real PowerPoint. It is implemented on Windows by
// internal/pptx/pptcom; elsewhere, or without PowerPoint, it is nil.
type PowerPoint interface {
	// Open opens path read-only in a hidden PowerPoint.
	Open(ctx context.Context, path string) (Slideshow, error)
}

// Slideshow is one presentation held open in PowerPoint.
type Slideshow interface {
	// Read builds the deck model through PowerPoint (used for legacy .ppt).
	Read(ctx context.Context) (*pptx.Deck, error)
	// Export renders a slide (1-based) to PNG, width pixels wide.
	Export(ctx context.Context, slide, width int) ([]byte, error)
	// Close closes the presentation, and PowerPoint once nothing else is open.
	Close()
}

// presentation is the cached value for a deck: the parsed model, plus the
// PowerPoint copy once a render (or a .ppt read) has needed one. Both are
// dropped together when the file changes or the entry is evicted.
type presentation struct {
	deck *pptx.Deck
	show Slideshow
}

func (p *presentation) close() {
	if p.show != nil {
		p.show.Close()
	}
}

// HasPowerPoint reports whether a real PowerPoint can be driven.
func (s *Store) HasPowerPoint() bool { return s.ppt != nil }

// ReadPresentation runs fn on the parsed deck at path. A .pptx/.pptm is
// parsed without PowerPoint, once per file version; a legacy .ppt is read
// through PowerPoint.
func (s *Store) ReadPresentation(ctx context.Context, path string, fn func(*pptx.Deck) error) error {
	if err := checkPresentation(path); err != nil {
		return err
	}
	return s.cache.with(ctx, path, func() (any, func(), error) { return s.openPresentation(ctx, path) },
		func(v any) error {
			p, ok := v.(*presentation)
			if !ok {
				return fmt.Errorf("%s is open as another kind of document", filepath.Base(path))
			}
			return fn(p.deck)
		})
}

// RenderSlides renders the given slides (1-based) to PNG through PowerPoint,
// calling fn for each in turn. The PowerPoint copy stays open with the cached
// deck, so later renders of the same file skip the start-up cost.
func (s *Store) RenderSlides(ctx context.Context, path string, slides []int, width int, fn func(slide *pptx.Slide, png []byte) error) error {
	if s.ppt == nil {
		return fmt.Errorf("rendering slides needs Microsoft PowerPoint, which is not available here: %w", excel.ErrUnsupported)
	}
	if err := checkPresentation(path); err != nil {
		return err
	}
	return s.cache.with(ctx, path, func() (any, func(), error) { return s.openPresentation(ctx, path) },
		func(v any) error {
			p, ok := v.(*presentation)
			if !ok {
				return fmt.Errorf("%s is open as another kind of document", filepath.Base(path))
			}
			for _, n := range slides {
				if _, err := p.deck.Slide(n); err != nil {
					return err
				}
			}
			if p.show == nil {
				show, err := s.ppt.Open(ctx, path)
				if err != nil {
					return err
				}
				p.show = show
			}
			for _, n := range slides {
				img, err := p.show.Export(ctx, n, width)
				if err != nil {
					return err
				}
				sl, _ := p.deck.Slide(n)
				if err := fn(sl, img); err != nil {
					return err
				}
			}
			return nil
		})
}

func (s *Store) openPresentation(ctx context.Context, path string) (any, func(), error) {
	p := &presentation{}
	if isLegacyPPT(path) {
		if s.ppt == nil {
			return nil, nil, fmt.Errorf(".ppt is a binary format only Microsoft PowerPoint can read, and PowerPoint is not available here; save it as .pptx: %w", excel.ErrUnsupported)
		}
		show, err := s.ppt.Open(ctx, path)
		if err != nil {
			return nil, nil, err
		}
		deck, err := show.Read(ctx)
		if err != nil {
			show.Close()
			return nil, nil, err
		}
		p.deck, p.show = deck, show
		return p, p.close, nil
	}
	deck, err := pptx.Open(path)
	if err != nil {
		return nil, nil, err
	}
	p.deck = deck
	return p, p.close, nil
}

func checkPresentation(path string) error {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".ppt":
		return nil
	}
	return fmt.Errorf("%s is not a PowerPoint presentation (.pptx, .pptm, .ppt)", filepath.Base(path))
}

func isLegacyPPT(path string) bool { return strings.EqualFold(filepath.Ext(path), ".ppt") }
