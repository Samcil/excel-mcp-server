package store

import (
	"context"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"office-mcp/internal/excel"
	"office-mcp/internal/pptx"
	"office-mcp/internal/pptx/pptxtest"
)

// fakePowerPoint counts opens, exports and closes.
type fakePowerPoint struct{ opens, exports, closes atomic.Int32 }

type fakeShow struct{ f *fakePowerPoint }

func (f *fakePowerPoint) Open(context.Context, string) (Slideshow, error) {
	f.opens.Add(1)
	return fakeShow{f}, nil
}

func (s fakeShow) Read(context.Context) (*pptx.Deck, error) {
	return &pptx.Deck{Backend: "fake", Slides: []*pptx.Slide{{Number: 1}}}, nil
}

func (s fakeShow) Export(_ context.Context, slide, width int) ([]byte, error) {
	s.f.exports.Add(1)
	return []byte{byte(slide), byte(width)}, nil
}

func (s fakeShow) Close() { s.f.closes.Add(1) }

func deckFixture(t *testing.T, name string) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), name)
	if err := pptxtest.Write(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func readDeck(t *testing.T, s *Store, path string) *pptx.Deck {
	t.Helper()
	var d *pptx.Deck
	if err := s.ReadPresentation(ctx, path, func(deck *pptx.Deck) error { d = deck; return nil }); err != nil {
		t.Fatal(err)
	}
	return d
}

func TestPresentationParsedOncePerVersion(t *testing.T) {
	s := New(Options{})
	defer s.Close()
	path := deckFixture(t, "a.pptx")
	first := readDeck(t, s, path)
	if first.Backend != "ooxml" || len(first.Slides) != 5 {
		t.Fatalf("deck = %s with %d slides", first.Backend, len(first.Slides))
	}
	if again := readDeck(t, s, path); again != first {
		t.Error("an unchanged deck was parsed twice")
	}
	later := time.Now().Add(time.Minute)
	if err := os.Chtimes(path, later, later); err != nil {
		t.Fatal(err)
	}
	if changed := readDeck(t, s, path); changed == first {
		t.Error("a changed deck was served from the cache")
	}
}

func TestPresentationFormats(t *testing.T) {
	s := New(Options{})
	defer s.Close()
	dir := t.TempDir()
	xlsx := fixture(t, dir, "book.xlsx", 1)
	err := s.ReadPresentation(ctx, xlsx, func(*pptx.Deck) error { return nil })
	if err == nil || !strings.Contains(err.Error(), "not a PowerPoint presentation") {
		t.Errorf("xlsx: %v", err)
	}
	ppt := filepath.Join(dir, "old.ppt")
	if err := os.WriteFile(ppt, []byte("binary"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := s.ReadPresentation(ctx, ppt, func(*pptx.Deck) error { return nil }); !errors.Is(err, excel.ErrUnsupported) {
		t.Errorf(".ppt without PowerPoint: %v", err)
	}
	if err := s.RenderSlides(ctx, ppt, []int{1}, 200, nil); !errors.Is(err, excel.ErrUnsupported) {
		t.Errorf("render .ppt without PowerPoint: %v", err)
	}
	var gotPNG []byte
	if err := s.RenderSlides(ctx, deckFixture(t, "a.pptx"), []int{1}, 640, func(_ *pptx.Slide, png []byte) error {
		gotPNG = png
		return nil
	}); err != nil || len(gotPNG) < 200 {
		t.Errorf("pure-Go OOXML render without PowerPoint failed: err=%v bytes=%d", err, len(gotPNG))
	}
}

func TestRenderKeepsOnePowerPointCopy(t *testing.T) {
	fake := &fakePowerPoint{}
	s := New(Options{PowerPoint: fake})
	path := deckFixture(t, "a.pptx")
	var got []string
	render := func(slides ...int) error {
		return s.RenderSlides(ctx, path, slides, 640, func(sl *pptx.Slide, png []byte) error {
			got = append(got, sl.Title)
			return nil
		})
	}
	if err := render(4, 1); err != nil {
		t.Fatal(err)
	}
	if err := render(2); err != nil {
		t.Fatal(err)
	}
	if strings.Join(got, ",") != "Allocation,Quarterly Review,Performance" {
		t.Errorf("rendered %q", got)
	}
	if err := render(1, 6); err == nil || !strings.Contains(err.Error(), "slide 6 does not exist") {
		t.Errorf("missing slide: %v", err)
	}
	if fake.opens.Load() != 1 || fake.exports.Load() != 3 {
		t.Errorf("opens=%d exports=%d, want 1 and 3 (bad slides are refused before exporting)", fake.opens.Load(), fake.exports.Load())
	}
	s.Close()
	if fake.closes.Load() != 1 {
		t.Errorf("closes = %d after Store.Close", fake.closes.Load())
	}
}

func TestLegacyPPTReadThroughPowerPoint(t *testing.T) {
	fake := &fakePowerPoint{}
	s := New(Options{PowerPoint: fake})
	ppt := filepath.Join(t.TempDir(), "old.ppt")
	if err := os.WriteFile(ppt, []byte("binary"), 0o644); err != nil {
		t.Fatal(err)
	}
	if d := readDeck(t, s, ppt); d.Backend != "fake" {
		t.Errorf("backend = %s", d.Backend)
	}
	if err := s.RenderSlides(ctx, ppt, []int{1}, 100, func(*pptx.Slide, []byte) error { return nil }); err != nil {
		t.Fatal(err)
	}
	if fake.opens.Load() != 1 {
		t.Errorf("a .ppt render reopened PowerPoint: opens = %d", fake.opens.Load())
	}
	s.Close()
	if fake.closes.Load() != 1 {
		t.Errorf("closes = %d", fake.closes.Load())
	}
}
