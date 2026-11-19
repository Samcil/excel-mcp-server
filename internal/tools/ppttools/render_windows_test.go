//go:build windows

package ppttools_test

import (
	"bytes"
	"context"
	"encoding/base64"
	"image/png"
	"path/filepath"
	"strings"
	"testing"

	ole "github.com/go-ole/go-ole"
	"github.com/go-ole/go-ole/oleutil"
	"office-mcp/internal/pptx/pptcom"
	"office-mcp/internal/pptx/pptxtest"
	"office-mcp/internal/sta"
	"office-mcp/internal/store"
)

type powerPoint struct{ app *pptcom.App }

func (p powerPoint) Open(ctx context.Context, path string) (store.Slideshow, error) {
	pres, err := p.app.Open(ctx, path)
	if err != nil {
		return nil, err
	}
	return pres, nil
}

func withPowerPoint(t *testing.T) store.Options {
	t.Helper()
	if !pptcom.Registered() {
		t.Skip("PowerPoint is not registered (HKCR\\PowerPoint.Application)")
	}
	pptxtest.LockPowerPoint(t)
	w, err := sta.New()
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(w.Close) // registered first, so it runs after the store closes
	return store.Options{PowerPoint: powerPoint{pptcom.New(w, 0)}}
}

func TestRender(t *testing.T) {
	c := newClient(t, withPowerPoint(t))
	path := fixture(t)
	res := call(t, c, "pptx_render", map[string]any{"path": path, "slides": []int{4, 3}, "width": 800})
	if res.IsError {
		t.Fatal(text(res))
	}
	imgs := images(res)
	if len(imgs) != 2 {
		t.Fatalf("images = %d", len(imgs))
	}
	for _, img := range imgs {
		data, _ := base64.StdEncoding.DecodeString(img.Data)
		cfg, err := png.DecodeConfig(bytes.NewReader(data))
		if err != nil || img.MIMEType != "image/png" || cfg.Width != 800 || cfg.Height != 450 {
			t.Errorf("image: %s %dx%d %v", img.MIMEType, cfg.Width, cfg.Height, err)
		}
	}
	mustContain(t, text(res), "Slide 4: Allocation", "Slide 3: Appendix (hidden)")
	if i, j := strings.Index(text(res), "Slide 4"), strings.Index(text(res), "Slide 3"); i > j {
		t.Error("images should follow the requested order")
	}

	res = call(t, c, "pptx_render", map[string]any{"path": path, "slides": []int{9}})
	if !res.IsError || !strings.Contains(text(res), "slide 9 does not exist") {
		t.Errorf("missing slide: %q", text(res))
	}
	res = call(t, c, "pptx_render", map[string]any{"path": path, "width": 50})
	if !res.IsError {
		t.Error("width 50 should be refused")
	}
}

// TestReadLegacyPPT reads a binary .ppt through the store and tools.
func TestReadLegacyPPT(t *testing.T) {
	opts := withPowerPoint(t)
	src := fixture(t)
	legacy := filepath.Join(t.TempDir(), "legacy.ppt")
	if err := saveAsPPT(src, legacy); err != nil {
		t.Fatal(err)
	}
	c := newClient(t, opts)
	res := call(t, c, "pptx_inspect", map[string]any{"path": legacy})
	if res.IsError {
		t.Fatal(text(res))
	}
	mustContain(t, text(res), "**5 slides**", "read by powerpoint", "| 3 | Appendix | Section Header | section_header | hidden |")
	res = call(t, c, "pptx_find", map[string]any{"path": legacy, "query": "benchmark"})
	mustContain(t, text(res), "speaker notes")
}

// saveAsPPT writes a binary .ppt copy of src through its own PowerPoint
// session, quitting it afterwards unless the user already had one running.
func saveAsPPT(src, dst string) error {
	w, err := sta.New()
	if err != nil {
		return err
	}
	defer w.Close()
	return w.Do(context.Background(), func() error {
		running, activeErr := oleutil.GetActiveObject("PowerPoint.Application")
		if activeErr == nil {
			running.Release()
		}
		unk, err := oleutil.CreateObject("PowerPoint.Application")
		if err != nil {
			return err
		}
		defer unk.Release()
		app, err := unk.QueryInterface(ole.IID_IDispatch)
		if err != nil {
			return err
		}
		defer app.Release()
		if activeErr != nil {
			defer oleutil.CallMethod(app, "Quit")
		}
		list := oleutil.MustGetProperty(app, "Presentations").ToIDispatch()
		defer list.Release()
		pres := oleutil.MustCallMethod(list, "Open", src, -1, 0, 0).ToIDispatch()
		defer pres.Release()
		defer oleutil.CallMethod(pres, "Close")
		const ppSaveAsPresentation = 1
		_, err = oleutil.CallMethod(pres, "SaveCopyAs", dst, ppSaveAsPresentation)
		return err
	})
}
