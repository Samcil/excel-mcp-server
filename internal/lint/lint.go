// Package lint validates finished Office files the way a careful reviewer
// would: first that the package is structurally sound (every part typed,
// every relationship resolved, every reference defined), then that it is
// visually sound (nothing off the slide, no text overflowing its box, no
// text sitting on other content). The visual checks measure text with the
// real font files, so they hold up against a renderer.
package lint

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"path/filepath"
	"regexp"
	"sort"
	"strconv"
	"strings"

	"office-mcp/internal/dna"
)

// Issue is one finding.
type Issue struct {
	Level   string `json:"level"` // error | warn
	Code    string `json:"code"`
	Message string `json:"message"`
}

// Report is the result of validating one file.
type Report struct {
	Path     string         `json:"path"`
	Kind     string         `json:"kind"`
	Parts    int            `json:"parts"`
	Errors   int            `json:"errors"`
	Warnings int            `json:"warnings"`
	Issues   []Issue        `json:"issues,omitempty"`
	Stats    map[string]int `json:"stats,omitempty"`
}

func (r *Report) add(level, code, format string, args ...any) {
	if level == "error" {
		r.Errors++
	} else {
		r.Warnings++
	}
	r.Issues = append(r.Issues, Issue{Level: level, Code: code, Message: fmt.Sprintf(format, args...)})
}

var reToken = regexp.MustCompile(`\{\{\s*[A-Za-z0-9_.\-]+\s*\}\}`)

// File validates one .pptx/.potx, .docx/.dotx or .xlsx/.xltx.
func File(file string) (*Report, error) {
	pk, err := dna.OpenPkg(file)
	if err != nil {
		return nil, err
	}
	ext := strings.ToLower(filepath.Ext(file))
	rep := &Report{Path: file, Parts: len(pk.Names), Stats: map[string]int{}}
	template := false
	switch ext {
	case ".potx", ".dotx", ".xltx":
		template = true
	}
	opc(pk, rep, ext)
	switch ext {
	case ".pptx", ".potx":
		rep.Kind = "deck"
		deck(pk, rep, file, template)
	case ".docx", ".dotx":
		rep.Kind = "document"
		document(pk, rep, template)
	case ".xlsx", ".xltx", ".xlsm":
		rep.Kind = "workbook"
		workbook(pk, rep)
	default:
		rep.Kind = "package"
	}
	return rep, nil
}

// ---- package structure ----

var mainTypes = map[string]string{
	".pptx": "presentationml.presentation.main+xml", ".potx": "presentationml.template.main+xml",
	".docx": "wordprocessingml.document.main+xml", ".dotx": "wordprocessingml.template.main+xml",
	".xlsx": "spreadsheetml.sheet.main+xml", ".xltx": "spreadsheetml.template.main+xml",
}

func opc(pk *dna.Pkg, rep *Report, ext string) {
	ct := pk.XML("[Content_Types].xml")
	if ct == nil {
		rep.add("error", "opc.content-types", "[Content_Types].xml is missing")
		return
	}
	defaults, overrides := map[string]string{}, map[string]string{}
	for _, d := range ct.All("Default") {
		defaults[strings.ToLower(d.A("Extension"))] = d.A("ContentType")
	}
	for _, o := range ct.All("Override") {
		name := strings.TrimPrefix(o.A("PartName"), "/")
		if _, dup := overrides[name]; dup {
			rep.add("error", "opc.duplicate-override", "%s is typed twice", name)
		}
		overrides[name] = o.A("ContentType")
		if _, ok := pk.Parts[name]; !ok {
			rep.add("error", "opc.override-missing-part", "content type declared for %s, which is not in the package", name)
		}
	}
	if want := mainTypes[ext]; want != "" {
		found := false
		for _, v := range overrides {
			if strings.HasSuffix(v, want) {
				found = true
			}
		}
		if !found {
			rep.add("error", "opc.main-type", "a %s file must declare a main part of type …%s", ext, want)
		}
	}
	for _, name := range pk.Names {
		if name == "[Content_Types].xml" || strings.HasSuffix(name, "/") {
			continue
		}
		e := strings.ToLower(strings.TrimPrefix(path.Ext(name), "."))
		if _, ok := overrides[name]; !ok {
			if _, ok := defaults[e]; !ok {
				rep.add("error", "opc.untyped-part", "%s has no content type", name)
			}
		}
		if e != "xml" && e != "rels" {
			continue
		}
		// Well-formedness: read every token.
		dec := xml.NewDecoder(bytes.NewReader(pk.Parts[name]))
		for {
			if _, err := dec.Token(); err == io.EOF {
				break
			} else if err != nil {
				rep.add("error", "xml.malformed", "%s: %v", name, err)
				break
			}
		}
		rep.Stats["xmlParts"]++
		if e == "rels" {
			continue
		}
		// Every r:id used in the part must be a relationship of the part.
		rels := pk.Rels(name)
		seen := map[string]bool{}
		var walk func(n *dna.Node)
		walk = func(n *dna.Node) {
			for k, v := range n.Attr {
				if strings.HasPrefix(k, "r:") && v != "" && !seen[v] {
					seen[v] = true
					if _, ok := rels[v]; !ok {
						rep.add("error", "opc.dangling-rid", "%s uses %s=%q but has no such relationship", name, k, v)
					}
				}
			}
			for _, kid := range n.Kids {
				walk(kid)
			}
		}
		if n := pk.XML(name); n != nil {
			walk(n)
		}
	}
	for _, name := range pk.Names {
		if !strings.HasSuffix(name, ".rels") {
			continue
		}
		dir := path.Dir(path.Dir(name)) + "/"
		if dir == "./" {
			dir = ""
		}
		src := dir + strings.TrimSuffix(path.Base(name), ".rels")
		if src != "" && name != "_rels/.rels" {
			if _, ok := pk.Parts[src]; !ok {
				rep.add("error", "opc.orphan-rels", "%s describes %s, which is not in the package", name, src)
			}
		}
		ids := map[string]bool{}
		for _, r := range pk.XML(name).All("Relationship") {
			id := r.A("Id")
			if ids[id] {
				rep.add("error", "opc.duplicate-rid", "%s declares %s twice", name, id)
			}
			ids[id] = true
			rep.Stats["relationships"]++
			if r.A("TargetMode") == "External" {
				continue
			}
			target := r.A("Target")
			if strings.HasPrefix(target, "/") {
				target = strings.TrimPrefix(target, "/")
			} else {
				target = path.Clean(dir + target)
			}
			if _, ok := pk.Parts[target]; !ok {
				rep.add("error", "opc.broken-relationship", "%s: %s points to %s, which is not in the package", name, id, target)
			}
		}
	}
}

// ---- decks ----

type rect struct{ x, y, w, h float64 } // inches

func (a rect) overlap(b rect) (float64, float64) {
	w := min(a.x+a.w, b.x+b.w) - max(a.x, b.x)
	h := min(a.y+a.h, b.y+b.h) - max(a.y, b.y)
	return w, h
}

type item struct {
	name string
	box  rect
	ink  rect
	text bool
	back bool // large enough to be a backdrop
}

const emuIn = 914400.0

func deck(pk *dna.Pkg, rep *Report, file string, template bool) {
	pres := pk.XML("ppt/presentation.xml")
	if pres == nil {
		rep.add("error", "deck.no-presentation", "ppt/presentation.xml is missing")
		return
	}
	audit, _, err := dna.AuditDeck(file, "")
	if err != nil {
		rep.add("error", "deck.unreadable", "%v", err)
		return
	}
	slideW, slideH := float64(audit.SlideW)/emuIn, float64(audit.SlideH)/emuIn
	layouts := map[string]*dna.LayoutProfile{}
	for mi := range audit.Masters {
		for li := range audit.Masters[mi].Layouts {
			l := &audit.Masters[mi].Layouts[li]
			layouts[l.Part] = l
		}
	}
	rep.Stats["layouts"] = len(layouts)
	prels := pk.Rels("ppt/presentation.xml")
	ids := map[string]bool{}
	for n, s := range pres.Child("sldIdLst").All("sldId") {
		if ids[s.A("id")] {
			rep.add("error", "deck.duplicate-slide-id", "slide id %s is used twice", s.A("id"))
		}
		ids[s.A("id")] = true
		rel, ok := prels[s.A("r:id")]
		if !ok || pk.Parts[rel.Target] == nil {
			continue // already reported as a dangling id
		}
		rep.Stats["slides"]++
		slide(pk, rep, n+1, rel.Target, layouts, slideW, slideH, template)
	}
	if rep.Stats["slides"] == 0 && !template {
		rep.add("warn", "deck.empty", "the presentation has no slides")
	}
}

func inches(s string) float64 { v, _ := strconv.ParseFloat(s, 64); return v / emuIn }

func slide(pk *dna.Pkg, rep *Report, no int, part string, layouts map[string]*dna.LayoutProfile, slideW, slideH float64, template bool) {
	root := pk.XML(part)
	layoutPart := pk.RelOfType(part, "slideLayout")
	layout := layouts[layoutPart]
	if layout == nil {
		rep.add("error", "deck.slide-without-layout", "slide %d has no slide layout", no)
	}
	layoutXML := pk.XML(layoutPart)
	// The layout's placeholders, for inherited geometry, type and spacing.
	slot := func(typ, idx string) (*dna.Slot, *dna.Node) {
		if layout == nil {
			return nil, nil
		}
		var node *dna.Node
		for _, sp := range layoutXML.Find("sp") {
			if ph := sp.First("ph"); ph != nil && ph.A("idx") == idx && (idx != "" || ph.A("type") == typ) {
				node = sp
				break
			}
		}
		for pass := 0; pass < 2; pass++ {
			for i := range layout.Slots {
				s := &layout.Slots[i]
				if pass == 0 && s.Idx == idx && idx != "" || pass == 1 && idx == "" && s.PhType == typ {
					return s, node
				}
			}
		}
		return nil, node
	}
	where := fmt.Sprintf("slide %d", no)
	if layout != nil {
		where += " (" + layout.Name + ")"
	}
	seenID := map[string]bool{}
	var items []item
	tree := root.First("spTree")
	if tree == nil {
		return
	}
	for _, sp := range tree.Kids {
		switch sp.Name {
		case "sp", "pic", "graphicFrame", "cxnSp", "grpSp":
		default:
			continue
		}
		rep.Stats["shapes"]++
		nv := sp.First("cNvPr")
		name := nv.A("name")
		if id := nv.A("id"); seenID[id] {
			rep.add("error", "deck.duplicate-shape-id", "%s: shape id %s is used twice (%s)", where, id, name)
		} else {
			seenID[id] = true
		}
		var sl *dna.Slot
		var lnode *dna.Node
		if ph := sp.First("ph"); ph != nil && sp.Name != "grpSp" {
			sl, lnode = slot(ph.A("type"), ph.A("idx"))
		}
		var box rect
		has := false
		if x := sp.First("xfrm"); x != nil && x.Child("ext") != nil {
			box = rect{inches(x.Child("off").A("x")), inches(x.Child("off").A("y")), inches(x.Child("ext").A("cx")), inches(x.Child("ext").A("cy"))}
			has = true
		} else if sl != nil && sl.Box.W > 0 {
			box = rect{float64(sl.Box.X) / emuIn, float64(sl.Box.Y) / emuIn, float64(sl.Box.W) / emuIn, float64(sl.Box.H) / emuIn}
			has = true
		}
		if !has {
			continue
		}
		const tol = 0.011
		if box.x < -tol || box.y < -tol || box.x+box.w > slideW+tol || box.y+box.h > slideH+tol {
			rep.add("error", "geom.off-slide", "%s: %q runs off the slide (%.2f, %.2f, %.2f × %.2f in)", where, name, box.x, box.y, box.w, box.h)
		}
		it := item{name: name, box: box, ink: box, back: box.w*box.h >= 0.5*slideW*slideH}
		switch sp.Name {
		case "sp":
			tx := sp.Child("txBody")
			if tx == nil || strings.TrimSpace(tx.TextOf("t")) == "" {
				continue // furniture: panels, rules, dots
			}
			rep.Stats["textShapes"]++
			need, widest, bp := textExtent(tx, sl, lnode, box)
			it.text = true
			if reToken.MatchString(tx.TextOf("t")) && !template {
				rep.add("warn", "text.unfilled-token", "%s: %q still shows %s", where, name, reToken.FindString(tx.TextOf("t")))
			}
			for _, m := range bp.missing {
				rep.add("warn", "text.missing-glyph", "%s: %q sets %s, which has no such glyph; a renderer will swap in another face mid-line", where, name, m)
			}
			// The bottom inset is breathing room, not ink: text that only eats
			// into it is still inside its box, as in templates that set a
			// one-line heading in a bar exactly one line tall.
			const breathing = 0.05
			if !bp.autofit && bp.wrap && need-breathing > box.h*1.02 {
				rep.add("warn", "text.overflow", "%s: %q needs %.2f in of height and has %.2f in", where, name, need, box.h)
			}
			ink := rect{box.x, box.y, min(widest, box.w), max(need-breathing, 0)}
			if !bp.wrap {
				ink.w = widest
				if ink.x+ink.w > slideW+tol && bp.align != "r" {
					rep.add("warn", "text.overflow", "%s: %q is %.2f in wide on one line and runs off the slide", where, name, widest)
				}
			}
			switch bp.align {
			case "r":
				ink.x = box.x + box.w - ink.w
			case "ctr":
				ink.x = box.x + (box.w-ink.w)/2
			}
			switch bp.anchor {
			case "ctr":
				ink.y = box.y + (box.h-need)/2
			case "b":
				ink.y = box.y + box.h - need
			}
			it.ink = ink
		case "graphicFrame":
			if tbl := sp.First("tbl"); tbl != nil {
				rep.Stats["tables"]++
				h := tableHeight(tbl)
				it.ink.h = h
				if box.y+h > slideH+tol {
					rep.add("error", "table.off-slide", "%s: table %q is %.2f in tall once its rows wrap and runs off the slide", where, name, h)
				}
			} else if sp.First("chart") != nil {
				rep.Stats["charts"]++
			}
		case "pic":
			rep.Stats["pictures"]++
		case "cxnSp":
			continue
		}
		items = append(items, it)
	}
	for i := 0; i < len(items); i++ {
		for j := i + 1; j < len(items); j++ {
			a, b := items[i], items[j]
			if !a.text && !b.text || a.back || b.back {
				continue
			}
			w, h := a.ink.overlap(b.ink)
			if w > 0.03 && h > 0.03 && w*h > 0.03*min(a.ink.w*a.ink.h, b.ink.w*b.ink.h) {
				rep.add("warn", "geom.overlap", "%s: %q and %q overlap by %.2f × %.2f in", where, a.name, b.name, w, h)
			}
		}
	}
}

type bodyProps struct {
	wrap, autofit bool
	anchor, align string
	missing       []string // "₵ in Georgia": glyphs the named face cannot draw
}

func insetOf(bp *dna.Node, name string, def float64) (float64, bool) {
	if bp != nil && bp.Has(name) {
		return inches(bp.A(name)), true
	}
	return def, false
}

// textExtent lays the text out the way a renderer would: resolve each
// paragraph's size, face and line spacing through the layout, wrap by
// measured word widths, and add the insets. It returns the height needed
// and the widest line, in inches.
func textExtent(tx *dna.Node, sl *dna.Slot, lnode *dna.Node, box rect) (need, widest float64, out bodyProps) {
	base := dna.TextProps{SizePt: 18}
	lnSpc := 1.0
	var lbp, lvl *dna.Node
	if sl != nil {
		base = sl.Text
		if base.SizePt == 0 {
			base.SizePt = 18
		}
	}
	if lnode != nil {
		lbp = lnode.First("bodyPr")
		lvl = lnode.First("lvl1pPr")
		if v := lvl.Child("lnSpc", "spcPct").A("val"); v != "" {
			f, _ := strconv.ParseFloat(v, 64)
			lnSpc = f / 100000
		}
	}
	bp := tx.Child("bodyPr")
	pick := func(name string, def float64) float64 {
		if v, ok := insetOf(bp, name, def); ok {
			return v
		}
		v, _ := insetOf(lbp, name, def)
		return v
	}
	l, t, r, b := pick("lIns", 0.1), pick("tIns", 0.05), pick("rIns", 0.1), pick("bIns", 0.05)
	attr := func(name, def string) string {
		if bp != nil && bp.Has(name) {
			return bp.A(name)
		}
		if lbp != nil && lbp.Has(name) {
			return lbp.A(name)
		}
		return def
	}
	out = bodyProps{wrap: attr("wrap", "square") != "none", anchor: attr("anchor", "t"), align: base.Align}
	if out.anchor == "" {
		out.anchor = "t"
	}
	for _, n := range []*dna.Node{bp, lbp} {
		if n != nil && (n.Child("normAutofit") != nil || n.Child("spAutoFit") != nil) {
			out.autofit = true
			break
		}
		if n != nil && n.Child("noAutofit") != nil {
			break
		}
	}
	avail := box.w - l - r
	need = t + b
	for _, p := range tx.All("p") {
		size, face, bold, italic, caps, track := base.SizePt, base.Font, base.Bold, base.Italic, base.Caps == "all", base.Tracking
		spc := lnSpc
		if ppr := p.Child("pPr"); ppr != nil {
			if v := ppr.Child("lnSpc", "spcPct").A("val"); v != "" {
				f, _ := strconv.ParseFloat(v, 64)
				spc = f / 100000
			}
			if a := ppr.A("algn"); a != "" {
				out.align = a
			}
		}
		var words []word
		lineSize := 0.0
		runs := append(p.All("r"), p.All("fld")...)
		for _, run := range runs {
			rs, rf, rb, ri, rc, rt := size, face, bold, italic, caps, track
			if rp := run.Child("rPr"); rp != nil {
				if v := rp.A("sz"); v != "" {
					f, _ := strconv.ParseFloat(v, 64)
					rs = f / 100
				}
				if rp.Has("b") {
					rb = rp.A("b") == "1"
				}
				if rp.Has("i") {
					ri = rp.A("i") == "1"
				}
				if rp.Has("cap") {
					rc = rp.A("cap") == "all"
				}
				if v := rp.A("spc"); v != "" {
					f, _ := strconv.ParseFloat(v, 64)
					rt = f / 100
				}
				if f := rp.Child("latin").A("typeface"); f != "" && !strings.HasPrefix(f, "+") {
					rf = f
				}
			}
			lineSize = max(lineSize, rs)
			txt := run.TextOf("t")
			for _, ch := range txt {
				if ch > 0x7f && !dna.GlyphCovered(rf, rb, ri, ch) {
					if m := fmt.Sprintf("%c in %s", ch, rf); !strings.Contains(strings.Join(out.missing, "|"), m) {
						out.missing = append(out.missing, m)
					}
				}
			}
			if rc {
				txt = strings.ToUpper(txt)
			}
			words = append(words, splitWords(txt, rf, rs, rb, ri, rt)...)
		}
		if lineSize == 0 {
			lineSize = size
			if e := p.Child("endParaRPr"); e != nil && e.A("sz") != "" {
				f, _ := strconv.ParseFloat(e.A("sz"), 64)
				lineSize = f / 100
			}
		}
		lines, wmax := 1, 0.0
		cur := 0.0
		for _, w := range words {
			if out.wrap && cur > 0 && cur+w.w > avail+0.005 {
				wmax = max(wmax, cur-w.lead)
				lines++
				cur = w.w - w.lead
				continue
			}
			cur += w.w
		}
		wmax = max(wmax, cur)
		widest = max(widest, wmax+l+r)
		need += float64(lines) * lineSize * 1.2 * spc / 72
	}
	return need, widest, out
}

// tableHeight estimates a table's rendered height: each row is as tall as
// its tallest cell once the text wraps to the column width.
func tableHeight(tbl *dna.Node) float64 {
	var cols []float64
	for _, c := range tbl.Child("tblGrid").All("gridCol") {
		cols = append(cols, inches(c.A("w")))
	}
	total := 0.0
	for _, tr := range tbl.All("tr") {
		rowH := inches(tr.A("h"))
		for ci, tc := range tr.All("tc") {
			if ci >= len(cols) {
				break
			}
			pr := tc.Child("tcPr")
			l, _ := insetOf(pr, "marL", 0.1)
			r, _ := insetOf(pr, "marR", 0.1)
			t, _ := insetOf(pr, "marT", 0.05)
			b, _ := insetOf(pr, "marB", 0.05)
			if tx := tc.Child("txBody"); tx != nil {
				need, _, _ := textExtent(tx, nil, nil, rect{w: cols[ci] - l - r + 0.2})
				rowH = max(rowH, need-0.1+t+b)
			}
		}
		total += rowH
	}
	return total
}

// ---- documents ----

func document(pk *dna.Pkg, rep *Report, template bool) {
	doc, styles := pk.XML("word/document.xml"), pk.XML("word/styles.xml")
	if doc == nil {
		rep.add("error", "doc.no-document", "word/document.xml is missing")
		return
	}
	known := map[string]string{}
	for _, s := range styles.All("style") {
		known[s.A("styleId")] = s.A("type")
	}
	for _, s := range styles.All("style") {
		for _, ref := range []string{"basedOn", "next", "link"} {
			if v := s.Child(ref).A("val"); v != "" && known[v] == "" {
				rep.add("error", "doc.style-ref", "style %s names %s %q, which is not defined", s.A("styleId"), ref, v)
			}
		}
	}
	rep.Stats["styles"] = len(known)
	nums := map[string]bool{}
	abstract := map[string]bool{}
	if n := pk.XML("word/numbering.xml"); n != nil {
		for _, a := range n.All("abstractNum") {
			abstract[a.A("abstractNumId")] = true
		}
		for _, x := range n.All("num") {
			nums[x.A("numId")] = true
			if v := x.Child("abstractNumId").A("val"); !abstract[v] {
				rep.add("error", "doc.numbering-ref", "list %s uses abstract list %s, which is not defined", x.A("numId"), v)
			}
		}
	}
	check := func(part string, root *dna.Node) {
		missing := map[string]bool{}
		for tag, typ := range map[string]string{"pStyle": "paragraph", "rStyle": "character", "tblStyle": "table"} {
			for _, n := range root.Find(tag) {
				v := n.A("val")
				if known[v] != typ && !missing[tag+v] {
					missing[tag+v] = true
					rep.add("error", "doc.undefined-style", "%s uses %s style %q, which the style sheet does not define", part, typ, v)
				}
			}
		}
		for _, n := range root.Find("numId") {
			if v := n.A("val"); v != "0" && v != "" && !nums[v] && !missing["num"+v] {
				missing["num"+v] = true
				rep.add("error", "doc.undefined-list", "%s uses list %s, which numbering.xml does not define", part, v)
			}
		}
	}
	check("document", doc)
	check("styles", styles)
	body := doc.Child("body")
	rep.Stats["paragraphs"] = len(body.Find("p"))
	rep.Stats["tables"] = len(body.Find("tbl"))
	rep.Stats["pictures"] = len(body.Find("blip"))
	if len(body.Find("sectPr")) == 0 {
		rep.add("error", "doc.no-section", "the document has no section properties (page size and margins)")
	}
	for _, tbl := range body.Find("tbl") {
		grid := len(tbl.Child("tblGrid").All("gridCol"))
		for ri, tr := range tbl.All("tr") {
			cells := 0
			for _, tc := range tr.All("tc") {
				span := 1
				if v := tc.Child("tcPr", "gridSpan").A("val"); v != "" {
					span, _ = strconv.Atoi(v)
				}
				cells += span
				if len(tc.All("p")) == 0 {
					rep.add("error", "doc.empty-cell", "a table cell has no paragraph; Word reports such files as corrupt")
				}
			}
			if grid > 0 && cells != grid {
				rep.add("error", "doc.table-grid", "table row %d has %d cells against a grid of %d", ri+1, cells, grid)
			}
		}
	}
	ids := map[string]bool{}
	for _, d := range doc.Find("docPr") {
		if ids[d.A("id")] {
			rep.add("error", "doc.duplicate-drawing-id", "drawing id %s is used twice", d.A("id"))
		}
		ids[d.A("id")] = true
	}
	if !template {
		for _, name := range pk.Names {
			if name == "word/document.xml" || strings.HasPrefix(name, "word/header") || strings.HasPrefix(name, "word/footer") {
				if m := reToken.FindString(pk.XML(name).TextOf("t")); m != "" {
					rep.add("warn", "text.unfilled-token", "%s still shows %s", name, m)
				}
			}
		}
	}
}

// ---- workbooks ----

func workbook(pk *dna.Pkg, rep *Report) {
	wb := pk.XML("xl/workbook.xml")
	if wb == nil {
		rep.add("error", "book.no-workbook", "xl/workbook.xml is missing")
		return
	}
	st := pk.XML("xl/styles.xml")
	count := func(parent string) int { return len(st.Child(parent).Kids) }
	fonts, fills, borders, xfs := count("fonts"), count("fills"), count("borders"), count("cellXfs")
	numFmt := map[string]bool{}
	for _, n := range st.Child("numFmts").All("numFmt") {
		numFmt[n.A("numFmtId")] = true
	}
	for _, group := range []string{"cellStyleXfs", "cellXfs"} {
		for i, xf := range st.Child(group).All("xf") {
			bad := func(attr string, limit int) {
				if v, _ := strconv.Atoi(xf.A(attr)); xf.A(attr) != "" && v >= limit {
					rep.add("error", "book.style-ref", "%s[%d] uses %s=%d, but only %d are defined", group, i, attr, v, limit)
				}
			}
			bad("fontId", fonts)
			bad("fillId", fills)
			bad("borderId", borders)
			if v, _ := strconv.Atoi(xf.A("numFmtId")); v >= 164 && !numFmt[xf.A("numFmtId")] {
				rep.add("error", "book.style-ref", "%s[%d] uses number format %d, which is not defined", group, i, v)
			}
			if group == "cellXfs" && xf.A("xfId") != "" {
				bad("xfId", count("cellStyleXfs"))
			}
		}
	}
	for _, cs := range st.Child("cellStyles").All("cellStyle") {
		if v, _ := strconv.Atoi(cs.A("xfId")); v >= count("cellStyleXfs") {
			rep.add("error", "book.style-ref", "cell style %q points past the end of cellStyleXfs", cs.A("name"))
		}
	}
	rep.Stats["cellStyles"] = len(st.Child("cellStyles").Kids)
	strCount := 0
	if sst := pk.XML("xl/sharedStrings.xml"); sst != nil {
		strCount = len(sst.All("si"))
	}
	rels := pk.Rels("xl/workbook.xml")
	names := map[string]bool{}
	for _, sh := range wb.Child("sheets").All("sheet") {
		name := sh.A("name")
		if names[strings.ToLower(name)] {
			rep.add("error", "book.duplicate-sheet", "two sheets are called %q", name)
		}
		names[strings.ToLower(name)] = true
		if len(name) > 31 {
			rep.add("error", "book.sheet-name", "sheet name %q is longer than 31 characters", name)
		}
		rel, ok := rels[sh.A("r:id")]
		if !ok {
			continue
		}
		rep.Stats["sheets"]++
		data := pk.Parts[rel.Target]
		if bytes.Contains(data, []byte("<chartsheet")) {
			continue
		}
		// Streaming scan: sheets can be large.
		dec := xml.NewDecoder(bytes.NewReader(data))
		var ref, typ string
		inV, inF := false, false
		badStyle, badStr := 0, 0
		var errCells []string
		for {
			tok, err := dec.Token()
			if err != nil {
				break
			}
			switch t := tok.(type) {
			case xml.StartElement:
				switch t.Name.Local {
				case "c":
					ref, typ = "", ""
					for _, a := range t.Attr {
						switch a.Name.Local {
						case "r":
							ref = a.Value
						case "t":
							typ = a.Value
						case "s":
							if v, _ := strconv.Atoi(a.Value); v >= xfs {
								badStyle++
							}
						}
					}
					rep.Stats["cells"]++
				case "v":
					inV = true
				case "f":
					inF = true
					rep.Stats["formulas"]++
				}
			case xml.EndElement:
				switch t.Name.Local {
				case "v":
					inV = false
				case "f":
					inF = false
				}
			case xml.CharData:
				if inV && typ == "s" {
					if v, err := strconv.Atoi(strings.TrimSpace(string(t))); err != nil || v >= strCount {
						badStr++
					}
				}
				if inV && typ == "e" && len(errCells) < 6 {
					errCells = append(errCells, ref+" "+string(t))
				}
				if inF && bytes.Contains(t, []byte("#REF!")) {
					rep.add("error", "book.broken-reference", "%s!%s: the formula contains #REF!", name, ref)
				}
			}
		}
		if badStyle > 0 {
			rep.add("error", "book.cell-style", "%s: %d cells use a style index past the end of cellXfs", name, badStyle)
		}
		if badStr > 0 {
			rep.add("error", "book.shared-string", "%s: %d cells point past the end of the shared strings", name, badStr)
		}
		if len(errCells) > 0 {
			rep.add("error", "book.error-value", "%s: cells hold error values: %s", name, strings.Join(errCells, ", "))
		}
	}
	for _, dn := range wb.Child("definedNames").All("definedName") {
		ref := dn.Text
		if strings.Contains(ref, "#REF!") {
			rep.add("error", "book.broken-name", "defined name %s refers to #REF!", dn.A("name"))
			continue
		}
		for _, m := range regexp.MustCompile(`(?:'([^']+)'|([A-Za-z0-9_\.]+))!`).FindAllStringSubmatch(ref, -1) {
			sheet := m[1] + m[2]
			if !names[strings.ToLower(sheet)] {
				rep.add("error", "book.broken-name", "defined name %s refers to sheet %q, which does not exist", dn.A("name"), sheet)
			}
		}
	}
	rep.Stats["charts"] = len(pk.WithPrefix("xl/charts/chart", ".xml"))
	keys := make([]string, 0, len(rep.Stats))
	for k := range rep.Stats {
		keys = append(keys, k)
	}
	sort.Strings(keys)
}
