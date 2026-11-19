package pptx_test

import (
	"bytes"
	"context"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"testing"
	"time"

	"office-mcp/internal/pptx"
	"office-mcp/internal/pptx/pptxtest"
)

func fixtureDeck(t *testing.T) *pptx.Deck {
	t.Helper()
	path := filepath.Join(t.TempDir(), "fixture.pptx")
	if err := pptxtest.Write(path); err != nil {
		t.Fatal(err)
	}
	if out := os.Getenv("OFFICE_MCP_WRITE_FIXTURE"); out != "" {
		_ = pptxtest.Write(out)
	}
	d, err := pptx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	return d
}

func TestDeckProperties(t *testing.T) {
	d := fixtureDeck(t)
	p := d.Properties
	if p.Title != "Fixture Deck" || p.Author != "Test Author" || p.LastModifiedBy != "Test Editor" ||
		p.Company != "Example Ltd" || p.Revision != "3" || p.Modified != "2025-03-31T12:00:00Z" {
		t.Errorf("properties = %+v", p)
	}
	if d.SlideWidth != 960 || d.SlideHeight != 540 || d.Orientation() != "landscape" || d.SizeName() != "16:9" {
		t.Errorf("size = %vx%v %s %s", d.SlideWidth, d.SlideHeight, d.Orientation(), d.SizeName())
	}
	want := []pptx.Section{{Name: "Main", FirstSlide: 1, SlideCount: 2}, {Name: "Back matter", FirstSlide: 3, SlideCount: 3}}
	if !slices.Equal(d.Sections, want) {
		t.Errorf("sections = %+v, want %+v", d.Sections, want)
	}
	if len(d.Slides) != 5 {
		t.Fatalf("slides = %d", len(d.Slides))
	}
}

func TestSlideSummaries(t *testing.T) {
	d := fixtureDeck(t)
	type summary struct {
		title, layout, section string
		role                   pptx.Role
		hidden, notes          bool
		comments               int
	}
	want := []summary{
		{"Quarterly Review", "Title Slide", "Main", pptx.RoleTitle, false, false, 1},
		{"Performance", "Title and Content", "Main", pptx.RoleData, false, true, 2},
		{"Appendix", "Section Header", "Back matter", pptx.RoleSectionHeader, true, false, 0},
		{"Allocation", "Title Only", "Back matter", pptx.RoleData, false, false, 0},
		{"", "Blank", "Back matter", pptx.RoleBlank, false, false, 0},
	}
	for i, s := range d.Slides {
		got := summary{s.Title, s.Layout, s.Section, s.Role(), s.Hidden, s.Notes != "", s.CommentCount()}
		if got != want[i] {
			t.Errorf("slide %d = %+v, want %+v", i+1, got, want[i])
		}
		if s.Number != i+1 {
			t.Errorf("slide %d numbered %d", i+1, s.Number)
		}
	}
	counts := d.Slides[3].KindCounts()
	if counts[pptx.KindChart] != 1 || counts[pptx.KindPicture] != 1 || counts[pptx.KindGroup] != 1 || counts[pptx.KindText] != 2 {
		t.Errorf("slide 4 kinds = %v", counts)
	}
}

func TestReadingOrderAndText(t *testing.T) {
	d := fixtureDeck(t)
	s := d.Slides[1]
	var names []string
	for _, sh := range s.Shapes {
		names = append(names, sh.Name)
	}
	// The title has no position of its own; it inherits the layout's (top of
	// the slide) and must still come first.
	if want := []string{"Title 1", "Content Placeholder 2", "Table 3"}; !slices.Equal(names, want) {
		t.Errorf("order = %v, want %v", names, want)
	}
	if title := s.Shapes[0]; title.Top < 28 || title.Top > 29 {
		t.Errorf("inherited title top = %v pt, want 28.75", title.Top)
	}
	body := s.Shapes[1]
	if body.Text != "Returns rose\n  Equities led the gains" {
		t.Errorf("body text = %q", body.Text)
	}
	if len(body.Hyperlinks) != 1 || body.Hyperlinks[0] != (pptx.Hyperlink{Text: "Equities", Target: "https://example.com/report"}) {
		t.Errorf("hyperlinks = %+v", body.Hyperlinks)
	}
	tbl := s.Shapes[2].Table
	want := [][]string{{"Fund", "Q1", "Q2"}, {"Growth", "1.2%", "3.4%"}, {"Income", "0.5% both quarters", ""}}
	if tbl == nil || !slices.EqualFunc(tbl.Rows, want, slices.Equal) {
		t.Errorf("table = %+v", tbl)
	}
	if s.Notes != "Mention the benchmark change.\nThen take questions." {
		t.Errorf("notes = %q", s.Notes)
	}
}

func TestComments(t *testing.T) {
	d := fixtureDeck(t)
	legacy := d.Slides[0].Comments
	if len(legacy) != 1 || !reflect.DeepEqual(*legacy[0], pptx.Comment{Author: "Ann Reviewer", Initials: "AR", Date: "2025-03-01T10:00:00.000", Text: "Check the date"}) {
		t.Errorf("legacy = %+v", legacy)
	}
	modern := d.Slides[1].Comments
	if len(modern) != 1 {
		t.Fatalf("modern = %+v", modern)
	}
	c := modern[0]
	if c.Author != "Bob Modern" || c.Initials != "BM" || c.Text != "Is the Q2 figure final?" || c.Date != "2025-03-02T09:00:00.000" {
		t.Errorf("modern comment = %+v", c)
	}
	if len(c.Replies) != 1 || c.Replies[0].Author != "Cara Reply" || c.Replies[0].Text != "Agreed, will fix" {
		t.Errorf("replies = %+v", c.Replies)
	}
}

func TestChartPictureAndGroup(t *testing.T) {
	d := fixtureDeck(t)
	s := d.Slides[3]
	var chart *pptx.Chart
	var pic *pptx.Shape
	var grouped string
	s.Walk(func(sh *pptx.Shape) {
		switch {
		case sh.Chart != nil:
			chart = sh.Chart
		case sh.Picture != nil:
			pic = sh
		case sh.Kind == pptx.KindText && !sh.IsTitle():
			grouped = sh.Text
		}
	})
	if chart == nil || chart.Type != "column" || chart.Title != "Asset mix" || len(chart.Series) != 2 {
		t.Fatalf("chart = %+v", chart)
	}
	if got := chart.Series[0]; got.Name != "Target" || !slices.Equal(got.Categories, []string{"Equity", "Bonds", "Cash"}) ||
		!slices.Equal(got.Values, []string{"0.6", "0.30000000000000004", "0.1"}) {
		t.Errorf("series 1 = %+v", got)
	}
	if got := chart.Series[1].Values; !slices.Equal(got, []string{"0.55", "", "0.12"}) {
		t.Errorf("series 2 values (gap expected) = %q", got)
	}
	if pic == nil || pic.AltText != "Company logo" || pic.Picture.Format != "png" {
		t.Fatalf("picture = %+v", pic)
	}
	data, mime, err := d.Pictures.Picture(context.Background(), 4, pic.Picture)
	if err != nil || mime != "image/png" || !bytes.Equal(data, pptxtest.PNG()) {
		t.Errorf("picture data: %d bytes %s %v", len(data), mime, err)
	}
	if grouped != "Source: internal needle data" {
		t.Errorf("grouped text = %q", grouped)
	}
	// The group sits below the picture and to its right of the chart; its
	// child is mapped into slide coordinates.
	var group *pptx.Shape
	for _, sh := range s.Shapes {
		if sh.Kind == pptx.KindGroup {
			group = sh
		}
	}
	if group == nil || group.Children[0].Top != group.Top {
		t.Errorf("group child position not mapped: %+v", group)
	}
}

func TestNotAPresentation(t *testing.T) {
	path := filepath.Join(t.TempDir(), "bad.pptx")
	if err := os.WriteFile(path, []byte("not a zip"), 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := pptx.Open(path)
	if err == nil || !strings.Contains(err.Error(), "not a PowerPoint Open XML file") {
		t.Errorf("err = %v", err)
	}
}

// TestRealDeck runs against a real deck named by OFFICE_MCP_REAL_PPTX, too
// large and confidential to commit as a fixture.
func TestRealDeck(t *testing.T) {
	path := os.Getenv("OFFICE_MCP_REAL_PPTX")
	if path == "" {
		t.Skip("OFFICE_MCP_REAL_PPTX not set")
	}
	start := time.Now()
	d, err := pptx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	t.Logf("parsed %d slides in %v", len(d.Slides), time.Since(start))
	for _, s := range d.Slides {
		t.Logf("%2d %-14s %-40q layout=%q hidden=%v notes=%v comments=%d kinds=%v",
			s.Number, s.Role(), s.Title, s.Layout, s.Hidden, s.Notes != "", s.CommentCount(), s.KindCounts())
	}
}
