package store

import (
	"context"
	"fmt"
	"path/filepath"
	"strings"
	"sync"

	"office-mcp/internal/brand"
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

// RenderSlides renders the given slides (1-based) to PNG, preferring PowerPoint
// COM when available and seamlessly falling back to the pure-Go OOXML renderer
// for .pptx/.potx/.pptm when running headless without PowerPoint.
func (s *Store) RenderSlides(ctx context.Context, path string, slides []int, width int, fn func(slide *pptx.Slide, png []byte) error) error {
	if isLegacyPPT(path) && s.ppt == nil {
		return fmt.Errorf("rendering legacy .ppt slides needs Microsoft PowerPoint, which is not available here: %w", excel.ErrUnsupported)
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
			if p.show == nil && s.ppt != nil {
				if show, err := s.ppt.Open(ctx, path); err == nil {
					p.show = show
				} else if isLegacyPPT(path) {
					return err
				}
			}
			for _, n := range slides {
				var img []byte
				var err error
				if p.show != nil {
					img, err = p.show.Export(ctx, n, width)
				}
				if p.show == nil || err != nil {
					if isLegacyPPT(path) {
						if err != nil {
							return err
						}
						return fmt.Errorf("rendering legacy .ppt needs Microsoft PowerPoint: %w", excel.ErrUnsupported)
					}
					img, err = pptx.RenderSlideOOXML(path, n, width)
				}
				if err != nil {
					return err
				}
				sl, _ := p.deck.Slide(n)
				if fn != nil {
					if err := fn(sl, img); err != nil {
						return err
					}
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

// EditPresentation serialises a mutation of the .pptx file at path and evicts
// any cached parsed deck afterwards.
func (s *Store) EditPresentation(ctx context.Context, path string, fn func() error) error {
	if isLegacyPPT(path) {
		return fmt.Errorf("editing legacy .ppt is not supported; save it as .pptx first: %w", excel.ErrUnsupported)
	}
	if err := checkPresentation(path); err != nil {
		return err
	}
	mu, _ := s.edits.LoadOrStore(key(path), &sync.Mutex{})
	mu.(*sync.Mutex).Lock()
	defer mu.(*sync.Mutex).Unlock()
	defer s.cache.evict(path)
	s.cache.evict(path)
	return fn()
}

// CreatePresentation creates a brand-new .pptx at path with the editorial preset.
func (s *Store) CreatePresentation(ctx context.Context, path string, slides []pptx.SlideContent, overwrite bool) error {
	return s.CreatePresentationWithBrand(ctx, path, slides, brand.Preset("editorial"), overwrite)
}

// CreatePresentationWithBrand creates a brand-new .pptx at path styled with bk.
func (s *Store) CreatePresentationWithBrand(ctx context.Context, path string, slides []pptx.SlideContent, bk brand.BrandKit, overwrite bool) error {
	if !strings.EqualFold(filepath.Ext(path), ".pptx") {
		return fmt.Errorf("can only create .pptx presentations, not %s", filepath.Base(path))
	}
	mu, _ := s.edits.LoadOrStore(key(path), &sync.Mutex{})
	mu.(*sync.Mutex).Lock()
	defer mu.(*sync.Mutex).Unlock()
	defer s.cache.evict(path)
	if !overwrite && Exists(path) {
		return fmt.Errorf("%s already exists; pass overwrite=true to replace it", path)
	}
	s.cache.evict(path)
	return pptx.CreateWithBrand(path, slides, bk)
}
