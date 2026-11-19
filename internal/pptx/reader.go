package pptx

import (
	"fmt"
	"path/filepath"
	"strconv"
	"strings"

	"office-mcp/internal/ooxml"
)

const emuPerPoint = 12700

// Open reads a .pptx/.pptm/.ppsx/.potx file (sharing it with PowerPoint or a
// sync client that holds it open) and parses the whole deck.
func Open(path string) (*Deck, error) {
	data, err := ooxml.ReadFileShared(path)
	if err != nil {
		return nil, err
	}
	return FromBytes(path, data)
}

// FromBytes parses a deck already read into memory. data must not change
// afterwards: pictures are served from it.
func FromBytes(path string, data []byte) (*Deck, error) {
	pkg, err := openOPC(data)
	if err != nil {
		return nil, fmt.Errorf("%s is not a PowerPoint Open XML file: %w", filepath.Base(path), err)
	}
	r := &reader{pkg: pkg, layouts: map[string]*layoutInfo{}, masters: map[string]*layoutInfo{}}
	d, err := r.deck(path)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", filepath.Base(path), err)
	}
	return d, nil
}

type reader struct {
	pkg     *opc
	main    string         // e.g. "ppt/presentation.xml"
	slideOf map[string]int // slide part -> 1-based number, for in-deck links

	legacyAuthors map[string]author
	modernAuthors map[string]author
	layouts       map[string]*layoutInfo
	masters       map[string]*layoutInfo
}

type author struct{ name, initials string }

// layoutInfo is what a slide inherits from its layout or master: a name and
// where its placeholders sit.
type layoutInfo struct {
	name, typ string
	master    string
	places    map[string]rect // "idx:N" or "type:T" -> position
}

type rect struct{ x, y, w, h float64 } // points

func (r *reader) deck(path string) (*Deck, error) {
	main, ok := r.pkg.relOfType("", relOfficeDocument)
	r.main = main.Target
	if !ok || !r.pkg.has(r.main) {
		r.main = "ppt/presentation.xml"
	}
	pres, err := r.pkg.xml(r.main)
	if err != nil {
		return nil, err
	}
	rels, err := r.pkg.relsOf(r.main)
	if err != nil {
		return nil, err
	}
	d := &Deck{Path: path, Backend: "ooxml", Pictures: zipPictures{r.pkg}}
	if sz := pres.child("sldSz"); sz != nil {
		d.SlideWidth = emu(sz.attr("cx"))
		d.SlideHeight = emu(sz.attr("cy"))
	}
	d.Properties = r.properties()
	r.legacyAuthors, r.modernAuthors = r.authors(rels)

	type slideRef struct {
		id   string
		part string
	}
	var refs []slideRef
	for _, s := range pres.path("sldIdLst").children("sldId") {
		rl, ok := rels[s.relAttr("id")]
		if !ok || rl.Type != relSlide {
			continue
		}
		refs = append(refs, slideRef{s.attr("id"), rl.Target})
	}
	r.slideOf = make(map[string]int, len(refs))
	numberOfID := make(map[string]int, len(refs))
	for i, ref := range refs {
		r.slideOf[ref.part] = i + 1
		numberOfID[ref.id] = i + 1
	}

	d.Sections = sections(pres, numberOfID)
	sectionOf := map[int]string{}
	for _, s := range d.Sections {
		for n := s.FirstSlide; n > 0 && n < s.FirstSlide+s.SlideCount; n++ {
			sectionOf[n] = s.Name
		}
	}
	tolerance := d.SlideHeight * 0.03
	for i, ref := range refs {
		s, err := r.slide(ref.part, i+1, tolerance)
		if err != nil {
			return nil, fmt.Errorf("slide %d: %w", i+1, err)
		}
		s.Section = sectionOf[i+1]
		d.Slides = append(d.Slides, s)
	}
	return d, nil
}

// sections reads p14:sectionLst from the presentation's extension list.
// Sections are contiguous in PowerPoint, so each is a first slide and a count.
func sections(pres *node, numberOfID map[string]int) []Section {
	var out []Section
	for _, ext := range pres.path("extLst").children("ext") {
		lst := ext.child("sectionLst")
		if lst == nil {
			continue
		}
		for _, sec := range lst.children("section") {
			s := Section{Name: sec.attr("name")}
			for _, id := range sec.path("sldIdLst").children("sldId") {
				n := numberOfID[id.attr("id")]
				if n == 0 {
					continue
				}
				if s.FirstSlide == 0 || n < s.FirstSlide {
					s.FirstSlide = n
				}
				s.SlideCount++
			}
			out = append(out, s)
		}
	}
	return out
}

func (r *reader) properties() Properties {
	var p Properties
	core, ok := r.pkg.relOfType("", relCoreProps)
	if !ok {
		core.Target = "docProps/core.xml"
	}
	if doc, err := r.pkg.xml(core.Target); err == nil {
		p.Title = doc.value("title")
		p.Subject = doc.value("subject")
		p.Author = doc.value("creator")
		p.LastModifiedBy = doc.value("lastModifiedBy")
		p.Keywords = doc.value("keywords")
		p.Description = doc.value("description")
		p.Category = doc.value("category")
		p.Revision = doc.value("revision")
		p.Created = doc.value("created")
		p.Modified = doc.value("modified")
	}
	app, ok := r.pkg.relOfType("", relExtendedProps)
	if !ok {
		app.Target = "docProps/app.xml"
	}
	if doc, err := r.pkg.xml(app.Target); err == nil {
		p.Company = doc.value("Company")
		p.Template = doc.value("Template")
		p.Application = doc.value("Application")
	}
	return p
}

func (r *reader) authors(presRels map[string]rel) (legacy, modern map[string]author) {
	legacy, modern = map[string]author{}, map[string]author{}
	for _, rl := range presRels {
		switch rl.Type {
		case relCommentAuthors:
			if doc, err := r.pkg.xml(rl.Target); err == nil {
				for _, a := range doc.children("cmAuthor") {
					legacy[a.attr("id")] = author{a.attr("name"), a.attr("initials")}
				}
			}
		case relModernAuthors:
			if doc, err := r.pkg.xml(rl.Target); err == nil {
				for _, a := range doc.children("author") {
					modern[a.attr("id")] = author{a.attr("name"), a.attr("initials")}
				}
			}
		}
	}
	return legacy, modern
}

func (r *reader) slide(part string, number int, tolerance float64) (*Slide, error) {
	doc, err := r.pkg.xml(part)
	if err != nil {
		return nil, err
	}
	rels, err := r.pkg.relsOf(part)
	if err != nil {
		return nil, err
	}
	s := &Slide{Number: number, Hidden: doc.attr("show") == "0" || doc.attr("show") == "false"}
	var layout *layoutInfo
	for _, rl := range rels {
		switch rl.Type {
		case relSlideLayout:
			layout = r.layout(rl.Target)
			s.Layout, s.LayoutType = layout.name, layout.typ
		case relNotesSlide:
			s.Notes = r.notes(rl.Target)
		case relComments:
			s.Comments = append(s.Comments, r.legacyComments(rl.Target)...)
		case relModernComments:
			s.Comments = append(s.Comments, r.modernComments(rl.Target)...)
		}
	}
	sc := &shapeCtx{r: r, part: part, rels: rels, layout: layout}
	s.Shapes = sc.tree(doc.path("cSld", "spTree"), identity)
	SortReadingOrder(s.Shapes, tolerance)
	s.Title = TitleOf(s.Shapes)
	return s, nil
}

func (r *reader) layout(part string) *layoutInfo {
	if l, ok := r.layouts[part]; ok {
		return l
	}
	l := &layoutInfo{places: map[string]rect{}}
	r.layouts[part] = l
	doc, err := r.pkg.xml(part)
	if err != nil {
		return l
	}
	l.name = doc.path("cSld").attr("name")
	l.typ = doc.attr("type")
	if m, ok := r.pkg.relOfType(part, relSlideMaster); ok {
		l.master = m.Target
	}
	collectPlaces(doc.path("cSld", "spTree"), l.places)
	return l
}

func (r *reader) master(part string) *layoutInfo {
	if m, ok := r.masters[part]; ok {
		return m
	}
	m := &layoutInfo{places: map[string]rect{}}
	r.masters[part] = m
	if doc, err := r.pkg.xml(part); err == nil {
		collectPlaces(doc.path("cSld", "spTree"), m.places)
	}
	return m
}

// collectPlaces records where each placeholder of a layout or master sits.
func collectPlaces(tree *node, places map[string]rect) {
	if tree == nil {
		return
	}
	for _, k := range tree.Kids {
		ph := k.find("nvPr").child("ph")
		if ph == nil {
			continue
		}
		xf := k.path("spPr", "xfrm")
		if xf == nil {
			continue
		}
		rc := xfrmRect(xf)
		if idx := ph.attr("idx"); idx != "" {
			places["idx:"+idx] = rc
		}
		typ := placeholderType(ph)
		if _, ok := places["type:"+typ]; !ok {
			places["type:"+typ] = rc
		}
		if g := genericType(typ); g != typ {
			if _, ok := places["type:"+g]; !ok {
				places["type:"+g] = rc
			}
		}
	}
}

func placeholderType(ph *node) string {
	if t := ph.attr("type"); t != "" {
		return t
	}
	return "obj"
}

// genericType maps a placeholder type to the master placeholder it inherits from.
func genericType(t string) string {
	switch t {
	case "ctrTitle":
		return "title"
	case "subTitle", "obj", "body":
		return "body"
	}
	return t
}

// inherited finds a placeholder's position on the layout, then the master.
func (r *reader) inherited(layout *layoutInfo, ph *node) (rect, bool) {
	if layout == nil {
		return rect{}, false
	}
	typ := placeholderType(ph)
	if idx := ph.attr("idx"); idx != "" {
		if rc, ok := layout.places["idx:"+idx]; ok {
			return rc, true
		}
	}
	if rc, ok := layout.places["type:"+typ]; ok {
		return rc, true
	}
	if layout.master != "" {
		m := r.master(layout.master)
		if rc, ok := m.places["type:"+genericType(typ)]; ok {
			return rc, true
		}
	}
	return rect{}, false
}

func (r *reader) notes(part string) string {
	doc, err := r.pkg.xml(part)
	if err != nil {
		return ""
	}
	var parts []string
	for _, sp := range doc.path("cSld", "spTree").findAll("sp") {
		ph := sp.find("nvPr").child("ph")
		if ph == nil || ph.attr("type") != "body" {
			continue
		}
		if t, _ := textOf(sp.child("txBody"), nil); t != "" {
			parts = append(parts, t)
		}
	}
	return strings.Join(parts, "\n")
}

func (r *reader) legacyComments(part string) []*Comment {
	doc, err := r.pkg.xml(part)
	if err != nil {
		return nil
	}
	var out []*Comment
	for _, cm := range doc.children("cm") {
		a := r.legacyAuthors[cm.attr("authorId")]
		out = append(out, &Comment{
			Author: a.name, Initials: a.initials, Date: cm.attr("dt"),
			Text: strings.TrimSpace(cm.child("text").text()),
		})
	}
	return out
}

func (r *reader) modernComments(part string) []*Comment {
	doc, err := r.pkg.xml(part)
	if err != nil {
		return nil
	}
	mk := func(n *node) *Comment {
		a := r.modernAuthors[n.attr("authorId")]
		text, _ := textOf(n.child("txBody"), nil)
		status := n.attr("status")
		return &Comment{
			Author: a.name, Initials: a.initials, Date: n.attr("created"), Text: text,
			Resolved: status == "resolved" || status == "closed",
		}
	}
	var out []*Comment
	for _, cm := range doc.children("cm") {
		c := mk(cm)
		for _, rp := range cm.path("replyLst").children("reply") {
			c.Replies = append(c.Replies, mk(rp))
		}
		out = append(out, c)
	}
	return out
}

// shapeCtx carries what shape parsing needs from the slide.
type shapeCtx struct {
	r      *reader
	part   string
	rels   map[string]rel
	layout *layoutInfo
}

// transform maps a group's child coordinates to slide coordinates.
type transform func(rect) rect

func identity(rc rect) rect { return rc }

func (c *shapeCtx) tree(tree *node, tf transform) []*Shape {
	if tree == nil {
		return nil
	}
	var out []*Shape
	for _, k := range tree.Kids {
		if sh := c.shape(k, tf); sh != nil {
			out = append(out, sh)
		}
	}
	return out
}

func (c *shapeCtx) shape(n *node, tf transform) *Shape {
	var sh *Shape
	switch n.Local {
	case "sp":
		sh = c.textShape(n)
	case "pic":
		sh = c.picture(n)
	case "graphicFrame":
		sh = c.graphicFrame(n)
	case "grpSp":
		sh = c.group(n, tf)
	case "cxnSp":
		sh = &Shape{Kind: KindConnector}
	case "contentPart":
		sh = &Shape{Kind: KindOther, Name: "Ink"}
	default:
		return nil
	}
	if cnv := n.find("cNvPr"); cnv != nil {
		sh.ID, _ = strconv.Atoi(cnv.attr("id"))
		if sh.Name == "" || cnv.attr("name") != "" {
			sh.Name = cnv.attr("name")
		}
		sh.AltText = strings.TrimSpace(firstNonEmpty(cnv.attr("descr"), cnv.attr("title")))
		if link := c.link(cnv.child("hlinkClick")); link != "" {
			sh.Hyperlinks = append([]Hyperlink{{Target: link}}, sh.Hyperlinks...)
		}
	}
	if n.Local != "grpSp" {
		rc, ok := c.position(n)
		if ok {
			rc = tf(rc)
		}
		sh.Left, sh.Top, sh.Width, sh.Height = rc.x, rc.y, rc.w, rc.h
	}
	return sh
}

// position reads a shape's own xfrm, falling back to its placeholder's.
func (c *shapeCtx) position(n *node) (rect, bool) {
	xf := n.path("spPr", "xfrm")
	if xf == nil {
		xf = n.child("xfrm") // graphicFrame
	}
	if xf != nil && xf.child("off") != nil {
		return xfrmRect(xf), true
	}
	if ph := n.find("nvPr").child("ph"); ph != nil {
		return c.r.inherited(c.layout, ph)
	}
	return rect{}, false
}

func xfrmRect(xf *node) rect {
	off, ext := xf.child("off"), xf.child("ext")
	return rect{emu(off.attr("x")), emu(off.attr("y")), emu(ext.attr("cx")), emu(ext.attr("cy"))}
}

func (c *shapeCtx) textShape(n *node) *Shape {
	sh := &Shape{Kind: KindShape}
	if ph := n.find("nvPr").child("ph"); ph != nil {
		sh.Placeholder = placeholderType(ph)
	}
	sh.Text, sh.Hyperlinks = textOf(n.child("txBody"), c.link)
	if sh.Text != "" {
		sh.Kind = KindText
	}
	return sh
}

func (c *shapeCtx) picture(n *node) *Shape {
	sh := &Shape{Kind: KindPicture}
	if nv := n.find("nvPr"); nv != nil && (nv.child("videoFile") != nil || nv.child("audioFile") != nil ||
		nv.find("media") != nil || nv.child("quickTimeFile") != nil) {
		sh.Kind = KindMedia
	}
	if ph := n.find("nvPr").child("ph"); ph != nil {
		sh.Placeholder = placeholderType(ph)
	}
	if blip := n.path("blipFill", "blip"); blip != nil {
		sh.Picture = c.blip(blip)
	}
	return sh
}

func (c *shapeCtx) blip(blip *node) *Picture {
	if id := blip.relAttr("embed"); id != "" {
		if rl, ok := c.rels[id]; ok && !rl.External {
			return &Picture{Part: rl.Target, Format: formatOf(rl.Target)}
		}
	}
	if id := blip.relAttr("link"); id != "" {
		if rl, ok := c.rels[id]; ok {
			return &Picture{Linked: rl.Target, Format: formatOf(rl.Target)}
		}
	}
	return nil
}

const (
	uriTable   = "http://schemas.openxmlformats.org/drawingml/2006/table"
	uriChart   = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	uriChartEx = "http://schemas.microsoft.com/office/drawing/2014/chartex"
	uriDiagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
	uriOLE     = "http://schemas.openxmlformats.org/presentationml/2006/ole"
)

func (c *shapeCtx) graphicFrame(n *node) *Shape {
	data := n.path("graphic", "graphicData")
	sh := &Shape{Kind: KindOther}
	switch data.attr("uri") {
	case uriTable:
		sh.Kind = KindTable
		sh.Table = c.table(data.child("tbl"))
	case uriChart:
		sh.Kind = KindChart
		sh.Chart = c.chart(data.child("chart"))
	case uriChartEx:
		sh.Kind = KindChart
		sh.Chart = &Chart{Type: "chartex (data not read)"}
	case uriDiagram:
		sh.Kind = KindSmartArt
		sh.Text = c.smartArtText(data.child("relIds"))
	case uriOLE:
		sh.Kind = KindEmbedded
		if ole := data.find("oleObj"); ole != nil {
			sh.ProgID = ole.attr("progId")
			if sh.ProgID == "" {
				sh.ProgID = ole.attr("name")
			}
		}
	}
	return sh
}

func (c *shapeCtx) chart(ref *node) *Chart {
	rl, ok := c.rels[ref.relAttr("id")]
	if !ok {
		return &Chart{Type: "unknown (chart part missing)"}
	}
	doc, err := c.r.pkg.xml(rl.Target)
	if err != nil {
		return &Chart{Type: "unknown (" + err.Error() + ")"}
	}
	return parseChart(doc)
}

func (c *shapeCtx) table(tbl *node) *Table {
	t := &Table{}
	for _, tr := range tbl.children("tr") {
		var row []string
		for _, tc := range tr.children("tc") {
			if tc.attr("hMerge") == "1" || tc.attr("vMerge") == "1" ||
				tc.attr("hMerge") == "true" || tc.attr("vMerge") == "true" {
				row = append(row, "")
				continue
			}
			text, _ := textOf(tc.child("txBody"), nil)
			row = append(row, text)
		}
		t.Rows = append(t.Rows, row)
	}
	return t
}

// smartArtText reads the node text of a SmartArt diagram's data part.
func (c *shapeCtx) smartArtText(relIDs *node) string {
	rl, ok := c.rels[relIDs.relAttr("dm")]
	if !ok {
		return ""
	}
	doc, err := c.r.pkg.xml(rl.Target)
	if err != nil {
		return ""
	}
	var lines []string
	for _, pt := range doc.path("ptLst").children("pt") {
		if typ := pt.attr("type"); typ != "" && typ != "node" {
			continue
		}
		if t, _ := textOf(pt.child("t"), nil); t != "" {
			lines = append(lines, t)
		}
	}
	return strings.Join(lines, "\n")
}

func (c *shapeCtx) group(n *node, tf transform) *Shape {
	sh := &Shape{Kind: KindGroup}
	xf := n.path("grpSpPr", "xfrm")
	inner := tf
	if xf != nil && xf.child("off") != nil {
		outer := tf(xfrmRect(xf))
		sh.Left, sh.Top, sh.Width, sh.Height = outer.x, outer.y, outer.w, outer.h
		chOff, chExt := xf.child("chOff"), xf.child("chExt")
		cx, cy := emu(chOff.attr("x")), emu(chOff.attr("y"))
		cw, ch := emu(chExt.attr("cx")), emu(chExt.attr("cy"))
		sx, sy := 1.0, 1.0
		if cw > 0 {
			sx = outer.w / cw
		}
		if ch > 0 {
			sy = outer.h / ch
		}
		inner = func(rc rect) rect {
			return rect{outer.x + (rc.x-cx)*sx, outer.y + (rc.y-cy)*sy, rc.w * sx, rc.h * sy}
		}
	}
	sh.Children = c.tree(n, inner)
	return sh
}

// link resolves an a:hlinkClick to a URL, file, or slide reference.
func (c *shapeCtx) link(h *node) string {
	if h == nil {
		return ""
	}
	if id := h.relAttr("id"); id != "" {
		if rl, ok := c.rels[id]; ok {
			if rl.External {
				return rl.Target
			}
			if n := c.r.slideOf[rl.Target]; n > 0 {
				return fmt.Sprintf("slide %d", n)
			}
			return rl.Target
		}
	}
	action := h.attr("action")
	if j, ok := strings.CutPrefix(action, "ppaction://hlinkshowjump?jump="); ok {
		return j + " slide"
	}
	return ""
}

// textOf extracts a text body's paragraphs, one per line, indenting nested
// list levels relative to the shallowest one (a box whose text all sits at
// level 3 is not indented). link, when non-nil, resolves run hyperlinks.
func textOf(body *node, link func(*node) string) (string, []Hyperlink) {
	if body == nil {
		return "", nil
	}
	type para struct {
		lvl  int
		text string
	}
	var paras []para
	minLvl := -1
	var links []Hyperlink
	for _, p := range body.children("p") {
		var b strings.Builder
		for _, k := range p.Kids {
			switch k.Local {
			case "r", "fld":
				t := k.child("t").text()
				b.WriteString(t)
				if link != nil {
					if target := link(k.path("rPr", "hlinkClick")); target != "" && strings.TrimSpace(t) != "" {
						if n := len(links); n > 0 && links[n-1].Target == target {
							links[n-1].Text += t
						} else {
							links = append(links, Hyperlink{Text: t, Target: target})
						}
					}
				}
			case "br":
				b.WriteString("\n")
			}
		}
		line := strings.TrimRight(b.String(), " \t ")
		if strings.TrimSpace(line) == "" {
			continue
		}
		lvl, _ := strconv.Atoi(p.path("pPr").attr("lvl"))
		if minLvl < 0 || lvl < minLvl {
			minLvl = lvl
		}
		// A line break inside a paragraph keeps the paragraph's indent.
		paras = append(paras, para{lvl, line})
	}
	lines := make([]string, 0, len(paras))
	for _, p := range paras {
		indent := strings.Repeat("  ", p.lvl-minLvl)
		lines = append(lines, indent+strings.ReplaceAll(p.text, "\n", "\n"+indent))
	}
	for i := range links {
		links[i].Text = strings.TrimSpace(links[i].Text)
	}
	return strings.Join(lines, "\n"), links
}

func emu(s string) float64 {
	v, _ := strconv.ParseFloat(s, 64)
	return v / emuPerPoint
}

func firstNonEmpty(ss ...string) string {
	for _, s := range ss {
		if strings.TrimSpace(s) != "" {
			return s
		}
	}
	return ""
}
