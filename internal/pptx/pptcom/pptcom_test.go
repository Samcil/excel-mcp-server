//go:build windows

package pptcom

import (
	"bytes"
	"context"
	"image/png"
	"path/filepath"
	"slices"
	"strings"
	"testing"
	"time"
	"unsafe"

	"github.com/go-ole/go-ole/oleutil"
	"golang.org/x/sys/windows"
	"office-mcp/internal/pptx"
	"office-mcp/internal/pptx/pptxtest"
	"office-mcp/internal/sta"
)

var ctx = context.Background()

func newApp(t *testing.T) *App { return newAppIdle(t, 0) }

func newAppIdle(t *testing.T, idle time.Duration) *App {
	t.Helper()
	if !Registered() {
		t.Skip("PowerPoint is not registered (HKCR\\PowerPoint.Application)")
	}
	pptxtest.LockPowerPoint(t)
	w, err := sta.New()
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(w.Close)
	return New(w, idle)
}

func fixture(t *testing.T) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), "fixture.pptx")
	if err := pptxtest.Write(path); err != nil {
		t.Fatal(err)
	}
	return path
}

// powerPointProcesses counts running POWERPNT.EXE processes.
func powerPointProcesses(t *testing.T) int {
	t.Helper()
	snap, err := windows.CreateToolhelp32Snapshot(windows.TH32CS_SNAPPROCESS, 0)
	if err != nil {
		t.Fatal(err)
	}
	defer windows.CloseHandle(snap)
	var e windows.ProcessEntry32
	e.Size = uint32(unsafe.Sizeof(e))
	n := 0
	for err = windows.Process32First(snap, &e); err == nil; err = windows.Process32Next(snap, &e) {
		if strings.EqualFold(windows.UTF16ToString(e.ExeFile[:]), "POWERPNT.EXE") {
			n++
		}
	}
	return n
}

// expectNoOrphan waits for PowerPoint to exit after Quit, which takes a moment.
func expectNoOrphan(t *testing.T, before int) {
	t.Helper()
	deadline := time.Now().Add(20 * time.Second)
	for {
		n := powerPointProcesses(t)
		if n <= before {
			return
		}
		if time.Now().After(deadline) {
			t.Fatalf("POWERPNT.EXE processes: %d before, %d after closing", before, n)
		}
		time.Sleep(250 * time.Millisecond)
	}
}

func TestReadExportAndQuit(t *testing.T) {
	app := newApp(t)
	before := powerPointProcesses(t)
	p, err := app.Open(ctx, fixture(t))
	if err != nil {
		t.Fatal(err)
	}
	closed := false
	defer func() {
		if !closed {
			p.Close()
		}
	}()

	if n, err := p.SlideCount(ctx); err != nil || n != 5 {
		t.Fatalf("SlideCount = %d, %v", n, err)
	}
	img, err := p.Export(ctx, 4, 640)
	if err != nil {
		t.Fatal(err)
	}
	cfg, err := png.DecodeConfig(bytes.NewReader(img))
	if err != nil || cfg.Width != 640 || cfg.Height != 360 {
		t.Fatalf("export: %dx%d %v", cfg.Width, cfg.Height, err)
	}
	if _, err := p.Export(ctx, 9, 640); err == nil {
		t.Error("exporting a missing slide should fail")
	}

	d, err := p.Read(ctx)
	if err != nil {
		t.Fatal(err)
	}
	checkDeck(t, d, false)

	p.Close()
	closed = true
	p.Close() // second close is a no-op
	if _, err := p.Export(ctx, 1, 100); err == nil {
		t.Error("export after close should fail")
	}
	expectNoOrphan(t, before)
}

// checkDeck asserts what PowerPoint's object model reports for the fixture,
// whichever file format it was read from.
// A binary .ppt keeps neither modern threaded comments nor sections, and stores
// a chart as an embedded OLE object, so legacy expects those losses.
func checkDeck(t *testing.T, d *pptx.Deck, legacy bool) {
	t.Helper()
	if d.Backend != "powerpoint" || len(d.Slides) != 5 || d.SlideWidth != 960 || d.SlideHeight != 540 {
		t.Fatalf("deck: backend=%s slides=%d size=%vx%v", d.Backend, len(d.Slides), d.SlideWidth, d.SlideHeight)
	}
	var titles []string
	for _, s := range d.Slides {
		titles = append(titles, s.Title)
	}
	if want := []string{"Quarterly Review", "Performance", "Appendix", "Allocation", ""}; !slices.Equal(titles, want) {
		t.Errorf("titles = %q", titles)
	}
	if legacy {
		if len(d.Sections) != 0 {
			t.Errorf("sections = %+v; a .ppt was not expected to keep them", d.Sections)
		}
	} else if want := []pptx.Section{{Name: "Main", FirstSlide: 1, SlideCount: 2}, {Name: "Back matter", FirstSlide: 3, SlideCount: 3}}; !slices.Equal(d.Sections, want) {
		t.Errorf("sections = %+v", d.Sections)
	}
	if !d.Slides[2].Hidden || d.Slides[1].Hidden {
		t.Error("hidden flags wrong")
	}
	if d.Slides[2].Role() != pptx.RoleSectionHeader || d.Slides[0].Role() != pptx.RoleTitle {
		t.Errorf("roles: %s %s", d.Slides[0].Role(), d.Slides[2].Role())
	}
	if d.Slides[1].Notes != "Mention the benchmark change.\nThen take questions." {
		t.Errorf("notes = %q", d.Slides[1].Notes)
	}
	if c := d.Slides[0].Comments; len(c) != 1 || c[0].Author != "Ann Reviewer" || c[0].Text != "Check the date" {
		t.Errorf("slide 1 comments = %+v", c)
	}
	if n := d.Slides[1].CommentCount(); !legacy && n != 2 {
		t.Errorf("slide 2 comment count = %d, want 2 (comment + reply)", n)
	}
	var table *pptx.Table
	var chart *pptx.Chart
	var pic *pptx.Picture
	var links []pptx.Hyperlink
	for _, s := range d.Slides {
		s.Walk(func(sh *pptx.Shape) {
			if sh.Table != nil {
				table = sh.Table
			}
			if sh.Chart != nil {
				chart = sh.Chart
			}
			if sh.Picture != nil {
				pic = sh.Picture
			}
			links = append(links, sh.Hyperlinks...)
		})
	}
	if table == nil || len(table.Rows) != 3 || !slices.Equal(table.Rows[1], []string{"Growth", "1.2%", "3.4%"}) {
		t.Errorf("table = %+v", table)
	}
	if legacy {
		var embedded []string
		d.Slides[3].Walk(func(sh *pptx.Shape) {
			if sh.Kind == pptx.KindEmbedded {
				embedded = append(embedded, sh.Name+" "+sh.ProgID)
			}
		})
		t.Logf("legacy chart became: %q", embedded)
		if chart != nil || len(embedded) != 1 {
			t.Errorf("legacy chart = %+v, embedded = %q", chart, embedded)
		}
	} else if chart == nil || chart.Type != "column" || chart.Title != "Asset mix" || len(chart.Series) != 2 ||
		chart.Series[0].Name != "Target" || !slices.Equal(chart.Series[0].Categories, []string{"Equity", "Bonds", "Cash"}) {
		t.Errorf("chart = %+v", chart)
	}
	if len(links) != 1 || links[0].Target != "https://example.com/report" {
		t.Errorf("hyperlinks = %+v", links)
	}
	if pic == nil {
		t.Fatal("no picture found")
	}
	data, mime, err := d.Pictures.Picture(ctx, 4, pic)
	if err != nil || mime != "image/png" {
		t.Fatalf("picture: %v", err)
	}
	if _, err := png.DecodeConfig(bytes.NewReader(data)); err != nil {
		t.Errorf("picture is not a PNG: %v", err)
	}
}

// TestLegacyPPT saves the fixture as a binary .ppt and reads it back: the
// path a real legacy deck takes.
func TestLegacyPPT(t *testing.T) {
	app := newApp(t)
	before := powerPointProcesses(t)
	src, err := app.Open(ctx, fixture(t))
	if err != nil {
		t.Fatal(err)
	}
	legacy := filepath.Join(t.TempDir(), "fixture.ppt")
	err = app.worker.Do(ctx, func() error {
		const ppSaveAsPresentation = 1
		_, err := oleutil.CallMethod(src.pres, "SaveCopyAs", legacy, ppSaveAsPresentation) // src is open: not idle-parked
		return err
	})
	src.Close()
	if err != nil {
		t.Fatal(err)
	}
	p, err := app.Open(ctx, legacy)
	if err != nil {
		t.Fatal(err)
	}
	d, err := p.Read(ctx)
	if err != nil {
		p.Close()
		t.Fatal(err)
	}
	checkDeck(t, d, true)
	p.Close()
	expectNoOrphan(t, before)
}

// TestSharedInstance keeps PowerPoint alive while any presentation is open
// and quits it after the last one closes.
func TestSharedInstance(t *testing.T) {
	app := newApp(t)
	before := powerPointProcesses(t)
	a, err := app.Open(ctx, fixture(t))
	if err != nil {
		t.Fatal(err)
	}
	b, err := app.Open(ctx, fixture(t))
	if err != nil {
		a.Close()
		t.Fatal(err)
	}
	a.Close()
	if _, err := b.Export(ctx, 1, 200); err != nil {
		t.Errorf("second presentation unusable after the first closed: %v", err)
	}
	b.Close()
	expectNoOrphan(t, before)
}

// TestIdleParking releases PowerPoint after the idle period, as a guard
// against a killed server leaving it running, and reopens on the next call.
func TestIdleParking(t *testing.T) {
	app := newAppIdle(t, time.Second)
	before := powerPointProcesses(t)
	p, err := app.Open(ctx, fixture(t))
	if err != nil {
		t.Fatal(err)
	}
	defer p.Close()
	if _, err := p.Export(ctx, 1, 200); err != nil {
		t.Fatal(err)
	}
	expectNoOrphan(t, before) // parked: PowerPoint quit while p is still open
	img, err := p.Export(ctx, 2, 200)
	if err != nil {
		t.Fatalf("export after parking: %v", err)
	}
	if cfg, err := png.DecodeConfig(bytes.NewReader(img)); err != nil || cfg.Width != 200 {
		t.Errorf("export after parking: %v", err)
	}
	p.Close()
	expectNoOrphan(t, before)
}
