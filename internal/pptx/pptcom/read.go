//go:build windows

package pptcom

import (
	"context"
	"fmt"
	"strconv"
	"strings"

	ole "github.com/go-ole/go-ole"
	"github.com/go-ole/go-ole/oleutil"
	"office-mcp/internal/pptx"
)

// Read builds the deck model through PowerPoint. It is the reader for legacy
// .ppt files; .pptx decks are read without PowerPoint by pptx.Open. A binary
// deck exposes its content only through the object model, so this walks every
// shape over COM.
func (p *Presentation) Read(ctx context.Context) (*pptx.Deck, error) {
	var d *pptx.Deck
	err := p.use(ctx, func(pres *ole.IDispatch) error {
		var err error
		d, err = p.readDeck(pres)
		return err
	})
	if err != nil {
		return nil, err
	}
	return d, nil
}

func (p *Presentation) readDeck(pres *ole.IDispatch) (*pptx.Deck, error) {
	s := &scope{}
	defer s.release()
	d := &pptx.Deck{Path: p.path, Backend: "powerpoint", Pictures: pictures{p}}
	if setup, err := s.obj(pres, "PageSetup"); err == nil {
		d.SlideWidth, d.SlideHeight = number(setup, "SlideWidth"), number(setup, "SlideHeight")
	}
	d.Properties = properties(pres)

	var sectionNames []string
	if sp, err := s.obj(pres, "SectionProperties"); err == nil {
		for i := 1; i <= count(sp, ""); i++ {
			sec := pptx.Section{
				Name:       format(methodValue(sp, "Name", i)),
				FirstSlide: int(toFloatOr0(methodValue(sp, "FirstSlide", i))),
				SlideCount: int(toFloatOr0(methodValue(sp, "SlidesCount", i))),
			}
			if sec.SlideCount == 0 || sec.FirstSlide < 1 {
				sec.FirstSlide = 0
			}
			d.Sections = append(d.Sections, sec)
			sectionNames = append(sectionNames, sec.Name)
		}
	}
	slides, err := s.obj(pres, "Slides")
	if err != nil {
		return nil, err
	}
	tolerance := d.SlideHeight * 0.03
	for i := 1; i <= count(slides, ""); i++ {
		sl, err := readSlide(slides, i, sectionNames)
		if err != nil {
			return nil, fmt.Errorf("slide %d: %w", i, err)
		}
		pptx.SortReadingOrder(sl.Shapes, tolerance)
		sl.Title = pptx.TitleOf(sl.Shapes)
		d.Slides = append(d.Slides, sl)
	}
	return d, nil
}

func properties(pres *ole.IDispatch) pptx.Properties {
	s := &scope{}
	defer s.release()
	props, err := s.obj(pres, "BuiltInDocumentProperties")
	if err != nil {
		return pptx.Properties{}
	}
	get := func(name string) string {
		item, err := s.obj(props, "Item", name)
		if err != nil {
			return ""
		}
		return strings.TrimSpace(text(item, "Value"))
	}
	return pptx.Properties{
		Title: get("Title"), Subject: get("Subject"), Author: get("Author"), LastModifiedBy: get("Last Author"),
		Keywords: get("Keywords"), Description: get("Comments"), Category: get("Category"),
		Revision: get("Revision Number"), Created: get("Creation Date"), Modified: get("Last Save Time"),
		Company: get("Company"), Template: get("Template"), Application: get("Application Name"),
	}
}

func readSlide(slides *ole.IDispatch, i int, sectionNames []string) (*pptx.Slide, error) {
	s := &scope{}
	defer s.release()
	sl, err := s.call(slides, "Item", i)
	if err != nil {
		return nil, err
	}
	out := &pptx.Slide{Number: i, LayoutType: layoutType(integer(sl, "Layout"))}
	if tr, err := s.obj(sl, "SlideShowTransition"); err == nil {
		out.Hidden = truth(tr, "Hidden")
	}
	if cl, err := s.obj(sl, "CustomLayout"); err == nil {
		out.Layout = text(cl, "Name")
	}
	if si := integer(sl, "sectionIndex"); si >= 1 && si <= len(sectionNames) {
		out.Section = sectionNames[si-1]
	}
	shapes, err := s.obj(sl, "Shapes")
	if err != nil {
		return nil, err
	}
	for j := 1; j <= count(shapes, ""); j++ {
		sh, err := s.call(shapes, "Item", j)
		if err != nil {
			return nil, err
		}
		out.Shapes = append(out.Shapes, readShape(sh, strconv.Itoa(j)))
	}
	out.Notes = notes(sl)
	out.Comments = comments(sl)
	attachHyperlinks(sl, out)
	return out, nil
}

// readShape reads one shape; handle is its index path for picture export.
func readShape(sh *ole.IDispatch, handle string) *pptx.Shape {
	s := &scope{}
	defer s.release()
	out := &pptx.Shape{
		ID: integer(sh, "Id"), Name: text(sh, "Name"), AltText: strings.TrimSpace(text(sh, "AlternativeText")),
		Left: number(sh, "Left"), Top: number(sh, "Top"), Width: number(sh, "Width"), Height: number(sh, "Height"),
		Kind: pptx.KindShape,
	}
	typ := integer(sh, "Type")
	contained := 0
	if typ == msoPlaceholder {
		if pf, err := s.obj(sh, "PlaceholderFormat"); err == nil {
			out.Placeholder = placeholderType(integer(pf, "Type"))
			contained = integer(pf, "ContainedType")
		}
	}
	switch {
	case truth(sh, "HasTable"):
		out.Kind = pptx.KindTable
		out.Table = table(sh)
	case truth(sh, "HasChart"):
		out.Kind = pptx.KindChart
		out.Chart = chart(sh)
	case truth(sh, "HasSmartArt"):
		out.Kind = pptx.KindSmartArt
	case typ == msoGroup:
		out.Kind = pptx.KindGroup
		if items, err := s.obj(sh, "GroupItems"); err == nil {
			for k := 1; k <= count(items, ""); k++ {
				if child, err := s.call(items, "Item", k); err == nil {
					out.Children = append(out.Children, readShape(child, handle+"/"+strconv.Itoa(k)))
				}
			}
		}
	case typ == msoPicture || typ == msoLinkedPicture || contained == msoPicture || contained == msoLinkedPicture:
		out.Kind = pptx.KindPicture
		out.Picture = &pptx.Picture{Format: "png", Handle: handle}
	case typ == msoEmbeddedOLEObject || typ == msoLinkedOLEObject:
		out.Kind = pptx.KindEmbedded
		if of, err := s.obj(sh, "OLEFormat"); err == nil {
			out.ProgID = text(of, "ProgID")
		}
	case typ == msoMedia:
		out.Kind = pptx.KindMedia
	case typ == msoLine || truth(sh, "Connector"):
		out.Kind = pptx.KindConnector
	}
	if out.Kind == pptx.KindShape || out.Kind == pptx.KindSmartArt {
		out.Text = shapeText(sh)
		if out.Text != "" && out.Kind == pptx.KindShape {
			out.Kind = pptx.KindText
		}
	}
	return out
}

func shapeText(sh *ole.IDispatch) string {
	if !truth(sh, "HasTextFrame") {
		return ""
	}
	s := &scope{}
	defer s.release()
	tf, err := s.obj(sh, "TextFrame")
	if err != nil || !truth(tf, "HasText") {
		return ""
	}
	tr, err := s.obj(tf, "TextRange")
	if err != nil {
		return ""
	}
	return cleanText(text(tr, "Text"))
}

// cleanText turns PowerPoint's paragraph (\r) and line (\v) breaks into
// newlines and drops empty lines.
func cleanText(t string) string {
	t = strings.NewReplacer("\r\n", "\n", "\r", "\n", "\v", "\n").Replace(t)
	var lines []string
	for _, l := range strings.Split(t, "\n") {
		if strings.TrimSpace(l) != "" {
			lines = append(lines, strings.TrimRight(l, " \t"))
		}
	}
	return strings.Join(lines, "\n")
}

func table(sh *ole.IDispatch) *pptx.Table {
	s := &scope{}
	defer s.release()
	tbl, err := s.obj(sh, "Table")
	if err != nil {
		return nil
	}
	rows, cols := count(tbl, "Rows"), count(tbl, "Columns")
	t := &pptx.Table{}
	for r := 1; r <= rows; r++ {
		row := make([]string, cols)
		for c := 1; c <= cols; c++ {
			row[c-1] = cellText(tbl, r, c)
		}
		t.Rows = append(t.Rows, row)
	}
	return t
}

func cellText(tbl *ole.IDispatch, r, c int) string {
	s := &scope{}
	defer s.release()
	cell, err := s.call(tbl, "Cell", r, c)
	if err != nil {
		return ""
	}
	sh, err := s.obj(cell, "Shape")
	if err != nil {
		return ""
	}
	return shapeText(sh)
}

func chart(sh *ole.IDispatch) *pptx.Chart {
	s := &scope{}
	defer s.release()
	ch, err := s.obj(sh, "Chart")
	if err != nil {
		return &pptx.Chart{Type: "unknown"}
	}
	out := &pptx.Chart{Type: chartTypeName(integer(ch, "ChartType"))}
	if truth(ch, "HasTitle") {
		if t, err := s.obj(ch, "ChartTitle"); err == nil {
			out.Title = cleanText(text(t, "Text"))
		}
	}
	coll, err := s.call(ch, "SeriesCollection")
	if err != nil {
		return out
	}
	for k := 1; k <= count(coll, ""); k++ {
		ser, err := s.call(coll, "Item", k)
		if err != nil {
			continue
		}
		out.Series = append(out.Series, pptx.Series{
			Name:       text(ser, "Name"),
			Categories: strings1(value(ser, "XValues")),
			Values:     strings1(value(ser, "Values")),
		})
	}
	return out
}

func strings1(v any) []string {
	arr, ok := v.([]any)
	if !ok {
		return nil
	}
	out := make([]string, len(arr))
	for i, x := range arr {
		out[i] = format(x)
	}
	return out
}

func notes(sl *ole.IDispatch) string {
	if !truth(sl, "HasNotesPage") {
		return ""
	}
	s := &scope{}
	defer s.release()
	page, err := s.obj(sl, "NotesPage")
	if err != nil {
		return ""
	}
	shapes, err := s.obj(page, "Shapes")
	if err != nil {
		return ""
	}
	phs, err := s.obj(shapes, "Placeholders")
	if err != nil {
		return ""
	}
	var parts []string
	for k := 1; k <= count(phs, ""); k++ {
		ph, err := s.call(phs, "Item", k)
		if err != nil {
			continue
		}
		pf, err := s.obj(ph, "PlaceholderFormat")
		if err != nil || integer(pf, "Type") != ppPlaceholderBody {
			continue
		}
		if t := shapeText(ph); t != "" {
			parts = append(parts, t)
		}
	}
	return strings.Join(parts, "\n")
}

func comments(sl *ole.IDispatch) []*pptx.Comment {
	s := &scope{}
	defer s.release()
	cs, err := s.obj(sl, "Comments")
	if err != nil {
		return nil
	}
	var out []*pptx.Comment
	for k := 1; k <= count(cs, ""); k++ {
		c, err := s.call(cs, "Item", k)
		if err != nil {
			continue
		}
		cm := comment(c)
		if replies, err := s.obj(c, "Replies"); err == nil {
			for r := 1; r <= count(replies, ""); r++ {
				if rc, err := s.call(replies, "Item", r); err == nil {
					cm.Replies = append(cm.Replies, comment(rc))
				}
			}
		}
		out = append(out, cm)
	}
	return out
}

func comment(c *ole.IDispatch) *pptx.Comment {
	return &pptx.Comment{
		Author: text(c, "Author"), Initials: text(c, "AuthorInitials"),
		Date: text(c, "DateTime"), Text: strings.TrimSpace(text(c, "Text")),
	}
}

// attachHyperlinks reads the slide's Hyperlinks collection once and files
// each link under the shape whose text shows it.
func attachHyperlinks(sl *ole.IDispatch, out *pptx.Slide) {
	s := &scope{}
	defer s.release()
	links, err := s.obj(sl, "Hyperlinks")
	if err != nil {
		return
	}
	for k := 1; k <= count(links, ""); k++ {
		h, err := s.call(links, "Item", k)
		if err != nil {
			continue
		}
		target := text(h, "Address")
		if sub := text(h, "SubAddress"); sub != "" {
			if target != "" {
				target += "#"
			}
			target += sub
		}
		if target == "" {
			continue
		}
		shown := strings.TrimSpace(text(h, "TextToDisplay"))
		var owner *pptx.Shape
		out.Walk(func(sh *pptx.Shape) {
			if owner == nil && shown != "" && strings.Contains(sh.Text, shown) {
				owner = sh
			}
		})
		if owner != nil {
			owner.Hyperlinks = append(owner.Hyperlinks, pptx.Hyperlink{Text: shown, Target: target})
		}
	}
}

// pictures exports picture shapes as PNG through PowerPoint.
type pictures struct{ p *Presentation }

func (ps pictures) Picture(ctx context.Context, slide int, pic *pptx.Picture) ([]byte, string, error) {
	if pic == nil || pic.Handle == "" {
		return nil, "", pptx.ErrNoPicture
	}
	var png []byte
	err := ps.p.use(ctx, func(pres *ole.IDispatch) error {
		s := &scope{}
		defer s.release()
		slides, err := s.obj(pres, "Slides")
		if err != nil {
			return err
		}
		sl, err := s.call(slides, "Item", slide)
		if err != nil {
			return err
		}
		shapes, err := s.obj(sl, "Shapes")
		if err != nil {
			return err
		}
		var sh *ole.IDispatch
		for i, part := range strings.Split(pic.Handle, "/") {
			idx, err := strconv.Atoi(part)
			if err != nil {
				return fmt.Errorf("bad picture handle %q", pic.Handle)
			}
			if i > 0 {
				if shapes, err = s.obj(sh, "GroupItems"); err != nil {
					return err
				}
			}
			if sh, err = s.call(shapes, "Item", idx); err != nil {
				return err
			}
		}
		png, err = exportToFile(func(file string) error {
			_, err := oleutil.CallMethod(sh, "Export", file, ppShapeFormatPNG)
			return err
		})
		return err
	})
	if err != nil {
		return nil, "", err
	}
	return png, "image/png", nil
}

// Office constants used above.
const (
	msoGroup             = 6
	msoEmbeddedOLEObject = 7
	msoLine              = 9
	msoLinkedOLEObject   = 10
	msoLinkedPicture     = 11
	msoPicture           = 13
	msoPlaceholder       = 14
	msoMedia             = 16

	ppPlaceholderBody = 2
	ppShapeFormatPNG  = 2
)

// placeholderType maps PpPlaceholderType to the OOXML name the pptx package
// uses, so titles and footers are recognised the same way for both backends.
func placeholderType(t int) string {
	switch t {
	case 1:
		return "title"
	case 2:
		return "body"
	case 3:
		return "ctrTitle"
	case 4:
		return "subTitle"
	case 7:
		return "obj"
	case 8:
		return "chart"
	case 12:
		return "tbl"
	case 13:
		return "sldNum"
	case 14:
		return "hdr"
	case 15:
		return "ftr"
	case 16:
		return "dt"
	case 18:
		return "pic"
	}
	return "obj"
}

// layoutType maps PpSlideLayout to the OOXML layout type for the cases the
// slide roles depend on.
func layoutType(l int) string {
	switch l {
	case 1:
		return "title"
	case 11:
		return "titleOnly"
	case 12:
		return "blank"
	case 33:
		return "secHead"
	case 2, 16:
		return "obj"
	}
	return ""
}

// chartTypeName names common XlChartType values in the words the OOXML
// reader uses.
func chartTypeName(t int) string {
	names := map[int]string{
		51: "column", 52: "stacked column", 53: "100% stacked column",
		54: "3-D column", 55: "3-D stacked column", 56: "3-D 100% stacked column",
		57: "bar", 58: "stacked bar", 59: "100% stacked bar",
		4: "line", 63: "stacked line", 64: "100% stacked line", 65: "line", 66: "stacked line", 67: "100% stacked line",
		5: "pie", -4102: "3-D pie", 69: "pie", 68: "pie of pie", 71: "bar of pie",
		-4120: "doughnut", 80: "doughnut", 1: "area", 76: "stacked area", 77: "100% stacked area",
		-4169: "scatter", 72: "scatter with lines", 73: "scatter with lines", 74: "scatter with lines", 75: "scatter with lines",
		15: "bubble", 87: "3-D bubble", -4151: "radar", 81: "radar", 82: "radar",
		88: "stock", 89: "stock", 90: "stock", 91: "stock", 83: "surface", 84: "surface",
	}
	if n, ok := names[t]; ok {
		return n
	}
	return fmt.Sprintf("chart type %d", t)
}
