// Package pptx is the PowerPoint domain model and its pure-Go reader.
//
// A Deck is everything the read-only tools need from a presentation: document
// properties, slide size, sections, and per slide its shapes (text, tables,
// charts, pictures), speaker notes and reviewer comments. The OOXML reader in
// this package builds a Deck straight from the .pptx zip with no PowerPoint;
// the COM backend in pptcom builds the same Deck from a legacy .ppt.
package pptx

import (
	"context"
	"errors"
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"
)

// ErrNoPicture is returned by a PictureSource that cannot produce a picture's
// bytes, for example a linked (not embedded) image.
var ErrNoPicture = errors.New("picture data is not available")

// Deck is a parsed presentation.
type Deck struct {
	Path    string `json:"path"`
	Backend string `json:"backend"` // "ooxml" or "powerpoint"

	Properties Properties `json:"properties"`
	// SlideWidth and SlideHeight are in points (1/72 inch).
	SlideWidth  float64   `json:"slideWidth"`
	SlideHeight float64   `json:"slideHeight"`
	Sections    []Section `json:"sections,omitempty"`
	Slides      []*Slide  `json:"slides"`

	// Pictures returns a picture's bytes on demand, so a deck is not held in
	// memory twice. Nil when the backend cannot export pictures.
	Pictures PictureSource `json:"-"`
}

// PictureSource loads the bytes of a picture shape.
type PictureSource interface {
	// Picture returns the image data and its MIME type.
	Picture(ctx context.Context, slide int, p *Picture) (data []byte, mime string, err error)
}

// Properties are the document properties (docProps/core.xml and app.xml).
type Properties struct {
	Title          string `json:"title,omitempty"`
	Subject        string `json:"subject,omitempty"`
	Author         string `json:"author,omitempty"`
	LastModifiedBy string `json:"lastModifiedBy,omitempty"`
	Keywords       string `json:"keywords,omitempty"`
	Description    string `json:"description,omitempty"`
	Category       string `json:"category,omitempty"`
	Revision       string `json:"revision,omitempty"`
	Created        string `json:"created,omitempty"`
	Modified       string `json:"modified,omitempty"`
	Company        string `json:"company,omitempty"`
	Template       string `json:"template,omitempty"`
	Application    string `json:"application,omitempty"`
}

// Section is a named run of consecutive slides.
type Section struct {
	Name       string `json:"name"`
	FirstSlide int    `json:"firstSlide"` // 1-based; 0 when the section is empty
	SlideCount int    `json:"slideCount"`
}

// Slide is one slide. Number is its 1-based position in the deck.
type Slide struct {
	Number     int        `json:"number"`
	Title      string     `json:"title,omitempty"`
	Layout     string     `json:"layout,omitempty"`     // layout name, e.g. "Title and Content"
	LayoutType string     `json:"layoutType,omitempty"` // OOXML ST_SlideLayoutType, e.g. "secHead"
	Section    string     `json:"section,omitempty"`
	Hidden     bool       `json:"hidden,omitempty"`
	Shapes     []*Shape   `json:"shapes"` // reading order; groups hold their children
	Notes      string     `json:"notes,omitempty"`
	Comments   []*Comment `json:"comments,omitempty"`
}

// Kind classifies a shape.
type Kind string

const (
	KindText      Kind = "text"      // a shape or placeholder holding text
	KindShape     Kind = "shape"     // a drawn shape with no text
	KindPicture   Kind = "picture"   // an image
	KindTable     Kind = "table"     // a native table
	KindChart     Kind = "chart"     // a native chart
	KindSmartArt  Kind = "smartart"  // a SmartArt diagram
	KindEmbedded  Kind = "embedded"  // an OLE object, e.g. an Excel worksheet
	KindMedia     Kind = "media"     // video or audio
	KindGroup     Kind = "group"     // a group of shapes
	KindConnector Kind = "connector" // a line joining shapes
	KindOther     Kind = "other"     // anything else (ink, 3-D models, ...)
)

// Shape is one object on a slide.
type Shape struct {
	ID   int    `json:"id,omitempty"`
	Name string `json:"name"`
	Kind Kind   `json:"kind"`
	// Placeholder is the placeholder type (title, ctrTitle, body, subTitle,
	// dt, ftr, sldNum, ...), or "" for a free shape.
	Placeholder string `json:"placeholder,omitempty"`
	AltText     string `json:"altText,omitempty"`
	// Text is the shape's text, one line per paragraph; nested list levels are
	// indented by two spaces.
	Text       string      `json:"text,omitempty"`
	Hyperlinks []Hyperlink `json:"hyperlinks,omitempty"`
	Table      *Table      `json:"table,omitempty"`
	Chart      *Chart      `json:"chart,omitempty"`
	Picture    *Picture    `json:"picture,omitempty"`
	ProgID     string      `json:"progId,omitempty"` // embedded object's application
	Children   []*Shape    `json:"children,omitempty"`

	// Position and size in points; used for reading order.
	Left   float64 `json:"left"`
	Top    float64 `json:"top"`
	Width  float64 `json:"width"`
	Height float64 `json:"height"`
}

// Hyperlink is a link on a run of text or on a whole shape.
type Hyperlink struct {
	Text   string `json:"text,omitempty"` // linked text; "" for a shape-level link
	Target string `json:"target"`         // URL, file, or "slide N"
}

// Table is a native table. Cells covered by a merge are "".
type Table struct {
	Rows [][]string `json:"rows"`
}

// Chart is a native chart with the data cached in the deck.
type Chart struct {
	Type   string   `json:"type"`
	Title  string   `json:"title,omitempty"`
	Series []Series `json:"series,omitempty"`
}

// Series is one chart series. Values are the cached text of each point ("" for
// a gap), so number formats and blanks survive unchanged.
type Series struct {
	Name       string   `json:"name,omitempty"`
	Categories []string `json:"categories,omitempty"`
	Values     []string `json:"values,omitempty"`
}

// Picture identifies an image's data.
type Picture struct {
	// Part is the package part holding the image (OOXML), e.g.
	// "ppt/media/image3.png"; "" when the image is linked or the deck came
	// from PowerPoint.
	Part string `json:"part,omitempty"`
	// Format is the image file type, e.g. "png", "jpeg", "emf".
	Format string `json:"format,omitempty"`
	// Linked is the external location of a linked (not embedded) image.
	Linked string `json:"linked,omitempty"`
	// Handle locates the shape for a backend that exports pictures itself
	// (pptcom: the shape's index path, e.g. "3" or "2/1" inside a group).
	Handle string `json:"-"`
}

// Comment is a reviewer comment. Modern threaded comments carry replies.
type Comment struct {
	Author   string     `json:"author,omitempty"`
	Initials string     `json:"initials,omitempty"`
	Date     string     `json:"date,omitempty"`
	Text     string     `json:"text"`
	Resolved bool       `json:"resolved,omitempty"`
	Replies  []*Comment `json:"replies,omitempty"`
}

// Slide returns slide n (1-based).
func (d *Deck) Slide(n int) (*Slide, error) {
	if n < 1 || n > len(d.Slides) {
		return nil, fmt.Errorf("slide %d does not exist; the deck has %d slide(s), numbered from 1", n, len(d.Slides))
	}
	return d.Slides[n-1], nil
}

// Orientation is "landscape", "portrait" or "square".
func (d *Deck) Orientation() string {
	switch {
	case d.SlideWidth > d.SlideHeight:
		return "landscape"
	case d.SlideWidth < d.SlideHeight:
		return "portrait"
	}
	return "square"
}

// SizeName names a common slide size ("16:9", "4:3", "A4", ...), or "".
func (d *Deck) SizeName() string {
	if d.SlideHeight == 0 {
		return ""
	}
	w, h := math.Max(d.SlideWidth, d.SlideHeight), math.Min(d.SlideWidth, d.SlideHeight)
	r := w / h
	near := func(x float64) bool { return math.Abs(r-x) < 0.01 }
	switch {
	case near(16.0 / 9):
		return "16:9"
	case near(16.0 / 10):
		return "16:10"
	case near(4.0 / 3):
		return "4:3"
	case near(297.0 / 210):
		return "A4"
	}
	return ""
}

// Walk calls fn for every shape on the slide, groups before their children.
func (s *Slide) Walk(fn func(*Shape)) { walk(s.Shapes, fn) }

func walk(shapes []*Shape, fn func(*Shape)) {
	for _, sh := range shapes {
		fn(sh)
		walk(sh.Children, fn)
	}
}

// KindCounts counts the slide's shapes by kind, including grouped shapes.
func (s *Slide) KindCounts() map[Kind]int {
	m := map[Kind]int{}
	s.Walk(func(sh *Shape) { m[sh.Kind]++ })
	return m
}

// CommentCount counts comments including replies.
func (s *Slide) CommentCount() int {
	n := 0
	var count func([]*Comment)
	count = func(cs []*Comment) {
		for _, c := range cs {
			n++
			count(c.Replies)
		}
	}
	count(s.Comments)
	return n
}

// TextLength is the number of characters of text on the slide, tables included.
func (s *Slide) TextLength() int {
	n := 0
	s.Walk(func(sh *Shape) {
		n += len([]rune(sh.Text))
		if sh.Table != nil {
			for _, row := range sh.Table.Rows {
				for _, c := range row {
					n += len([]rune(c))
				}
			}
		}
	})
	return n
}

// Role is what a slide is for, judged from its layout and content.
type Role string

const (
	RoleTitle         Role = "title"
	RoleSectionHeader Role = "section_header"
	RoleContent       Role = "content"
	RoleData          Role = "data"
	RoleImageHeavy    Role = "image_heavy"
	RoleBlank         Role = "blank"
)

// Role classifies the slide. Layout type wins when it is explicit; otherwise
// the layout name and then the content decide.
func (s *Slide) Role() Role {
	layout := strings.ToLower(s.Layout)
	switch {
	case s.LayoutType == "title" || strings.Contains(layout, "title slide"):
		return RoleTitle
	case s.LayoutType == "secHead" || strings.Contains(layout, "section header") ||
		strings.Contains(layout, "section heading") || strings.Contains(layout, "divider"):
		return RoleSectionHeader
	}
	counts := s.KindCounts()
	text := s.TextLength()
	excelObject := false
	s.Walk(func(sh *Shape) {
		if sh.Kind == KindEmbedded && strings.HasPrefix(sh.ProgID, "Excel.") {
			excelObject = true
		}
	})
	switch {
	case counts[KindTable] > 0 || counts[KindChart] > 0 || excelObject:
		return RoleData
	case text == 0 && counts[KindPicture] == 0 && counts[KindSmartArt] == 0 && counts[KindMedia] == 0 && counts[KindEmbedded] == 0:
		return RoleBlank
	case counts[KindPicture]+counts[KindMedia] > 0 && text < 100:
		return RoleImageHeavy
	}
	// A slide holding only a title-type placeholder is a divider even when its
	// layout name says nothing.
	onlyTitle := true
	s.Walk(func(sh *Shape) {
		if sh.Kind == KindText && !isTitle(sh.Placeholder) && !isFooter(sh.Placeholder) {
			onlyTitle = false
		}
	})
	if onlyTitle && s.Title != "" && counts[KindPicture] == 0 {
		return RoleSectionHeader
	}
	return RoleContent
}

func isTitle(ph string) bool  { return ph == "title" || ph == "ctrTitle" }
func isFooter(ph string) bool { return ph == "dt" || ph == "ftr" || ph == "sldNum" || ph == "hdr" }

// IsTitle reports whether a shape is the slide's title placeholder.
func (sh *Shape) IsTitle() bool { return isTitle(sh.Placeholder) }

// IsFooter reports whether a shape is a date, footer or slide-number placeholder.
func (sh *Shape) IsFooter() bool { return isFooter(sh.Placeholder) }

// SortReadingOrder orders shapes as a reader would meet them: titles first,
// then top to bottom in rows (shapes whose tops are within rowTolerance points
// read left to right), then footers. Group children are ordered the same way.
func SortReadingOrder(shapes []*Shape, rowTolerance float64) {
	for _, sh := range shapes {
		if len(sh.Children) > 0 {
			SortReadingOrder(sh.Children, rowTolerance)
		}
	}
	rank := func(sh *Shape) int {
		switch {
		case sh.IsTitle():
			return 0
		case sh.IsFooter():
			return 2
		}
		return 1
	}
	slices.SortStableFunc(shapes, func(a, b *Shape) int {
		if ra, rb := rank(a), rank(b); ra != rb {
			return ra - rb
		}
		return cmpFloat(a.Top, b.Top)
	})
	// Within each band of similar tops, read left to right.
	for i := 0; i < len(shapes); {
		j := i + 1
		for j < len(shapes) && rank(shapes[j]) == rank(shapes[i]) && shapes[j].Top-shapes[i].Top <= rowTolerance {
			j++
		}
		slices.SortStableFunc(shapes[i:j], func(a, b *Shape) int { return cmpFloat(a.Left, b.Left) })
		i = j
	}
}

func cmpFloat(a, b float64) int {
	switch {
	case a < b:
		return -1
	case a > b:
		return 1
	}
	return 0
}

// TitleOf returns the text of the first title placeholder among shapes. A
// slide whose title was pasted as a plain text box keeps PowerPoint's
// "Title N" shape name, so that is the fallback.
func TitleOf(shapes []*Shape) string {
	var title, named string
	walk(shapes, func(sh *Shape) {
		text := strings.Join(strings.Fields(sh.Text), " ")
		switch {
		case title == "" && sh.IsTitle():
			title = text
		case named == "" && sh.Kind == KindText && sh.Placeholder == "" && isTitleName(sh.Name):
			named = text
		}
	})
	if title == "" {
		title = named
	}
	return title
}

func isTitleName(name string) bool {
	head, num, ok := strings.Cut(name, " ")
	if !ok || !strings.EqualFold(head, "Title") {
		return false
	}
	_, err := strconv.Atoi(num)
	return err == nil
}
