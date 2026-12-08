package dna

import (
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"image"
	_ "image/gif"
	_ "image/jpeg"
	_ "image/png"
	"math"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"sort"
	"strconv"
	"strings"
)

var reToken = regexp.MustCompile(`\{\{\s*[A-Za-z0-9_.\-#/ ]+?\s*\}\}`)

type rawShape struct {
	el               *Node
	kind             string // sp | pic | cxnSp | grpSp | graphicFrame
	name, descr      string
	phType, phIdx    string
	isPh, hasXfrm    bool
	x, y, w, h       int64
	fill, line, text string
	media            string
}

func atoi64(s string) int64 { v, _ := strconv.ParseInt(s, 10, 64); return v }

func (d *DeckAudit) box(x, y, w, h int64) Box {
	fw, fh := float64(max(d.SlideW, 1)), float64(max(d.SlideH, 1))
	return Box{X: x, Y: y, W: w, H: h,
		FX: round(float64(x)/fw, 4), FY: round(float64(y)/fh, 4), FW: round(float64(w)/fw, 4), FH: round(float64(h)/fh, 4)}
}

// shapesOf flattens a shape tree one level deep (groups are reported whole).
func shapesOf(pk *Pkg, part string, th Theme, clrMap map[string]string) []rawShape {
	tree := pk.XML(part).First("spTree")
	rels := pk.Rels(part)
	var out []rawShape
	for _, el := range tree.Kids {
		var s rawShape
		s.el, s.kind = el, el.Name
		var nv, xfrm *Node
		switch el.Name {
		case "sp":
			nv, xfrm = el.Child("nvSpPr"), el.Child("spPr", "xfrm")
		case "pic":
			nv, xfrm = el.Child("nvPicPr"), el.Child("spPr", "xfrm")
			if id := el.First("blip").A("r:embed"); id != "" {
				s.media = rels[id].Target
			}
		case "cxnSp":
			nv, xfrm = el.Child("nvCxnSpPr"), el.Child("spPr", "xfrm")
		case "grpSp":
			nv, xfrm = el.Child("nvGrpSpPr"), el.Child("grpSpPr", "xfrm")
		case "graphicFrame":
			nv, xfrm = el.Child("nvGraphicFramePr"), el.Child("xfrm")
		default:
			continue
		}
		s.name, s.descr = nv.Child("cNvPr").A("name"), nv.Child("cNvPr").A("descr")
		if ph := nv.Child("nvPr", "ph"); ph != nil {
			s.isPh, s.phType, s.phIdx = true, ph.A("type"), ph.A("idx")
			if s.phType == "" {
				s.phType = "body" // an untyped placeholder is a content body
			}
		}
		if xfrm != nil {
			s.hasXfrm = true
			s.x, s.y = atoi64(xfrm.Child("off").A("x")), atoi64(xfrm.Child("off").A("y"))
			s.w, s.h = atoi64(xfrm.Child("ext").A("cx")), atoi64(xfrm.Child("ext").A("cy"))
		}
		if sp := el.Child("spPr"); sp != nil {
			s.fill = th.colorOf(sp.Child("solidFill"), clrMap)
			s.line = th.colorOf(sp.Child("ln", "solidFill"), clrMap)
		}
		var paras []string
		for _, p := range el.Child("txBody").All("p") {
			if t := strings.TrimSpace(p.TextOf("t")); t != "" {
				paras = append(paras, t)
			}
		}
		s.text = strings.Join(paras, " / ")
		out = append(out, s)
	}
	return out
}

// overlay applies a paragraph-level properties node (lvlNpPr or pPr) and its
// default run properties onto tp.
func overlay(th Theme, clrMap map[string]string, lvl *Node, tp *TextProps) {
	if lvl == nil {
		return
	}
	if a := lvl.A("algn"); a != "" {
		tp.Align = a
	}
	overlayRun(th, clrMap, lvl.Child("defRPr"), tp)
}

func overlayRun(th Theme, clrMap map[string]string, r *Node, tp *TextProps) {
	if r == nil {
		return
	}
	if v := r.A("sz"); v != "" {
		tp.SizePt = float64(atoi64(v)) / 100
	}
	if v := r.A("b"); v != "" {
		tp.Bold = v == "1" || v == "true"
	}
	if v := r.A("i"); v != "" {
		tp.Italic = v == "1" || v == "true"
	}
	if v := r.A("cap"); v != "" && v != "none" {
		tp.Caps = v
	}
	if v := r.A("spc"); v != "" {
		tp.Tracking = float64(atoi64(v)) / 100
	}
	if f := r.Child("latin").A("typeface"); f != "" {
		tp.Font = th.Font(f)
	}
	if c := th.colorOf(r.Child("solidFill"), clrMap); c != "" {
		tp.Color = c
	}
}

func styleFamily(phType string) string {
	switch phType {
	case "title", "ctrTitle":
		return "titleStyle"
	case "body", "subTitle", "obj", "pic", "chart", "tbl", "dgm", "media", "clipArt":
		return "bodyStyle"
	}
	return "otherStyle"
}

func matchMasterPh(master []rawShape, s rawShape) *rawShape {
	want := s.phType
	switch want {
	case "ctrTitle":
		want = "title"
	case "subTitle", "obj", "pic", "chart", "tbl", "dgm", "media", "clipArt":
		want = "body"
	}
	for i := range master {
		if master[i].isPh && master[i].phType == want {
			return &master[i]
		}
	}
	return nil
}

// AuditDeck reads a .pptx/.potx and resolves its masters, layouts, slots,
// furniture, logos, grid and real usage. When exportDir is non-empty, logo
// candidates are written to exportDir/logos.
func AuditDeck(file, exportDir string) (*DeckAudit, []Diagnostic, error) {
	pk, err := OpenPkg(file)
	if err != nil {
		return nil, nil, err
	}
	base := filepath.Base(file)
	d := &DeckAudit{Path: file, Kind: "pptx"}
	var diags []Diagnostic
	diag := func(level, code, format string, args ...any) {
		diags = append(diags, Diagnostic{Level: level, Code: code, Message: fmt.Sprintf(format, args...), Source: base})
	}
	const presPart = "ppt/presentation.xml"
	pres := pk.XML(presPart)
	if pres == nil {
		return nil, nil, fmt.Errorf("%s has no ppt/presentation.xml", base)
	}
	d.SlideW, d.SlideH = atoi64(pres.Child("sldSz").A("cx")), atoi64(pres.Child("sldSz").A("cy"))
	if d.SlideW == 0 || d.SlideH == 0 {
		d.SlideW, d.SlideH = 9144000, 6858000
		diag("warn", "deck.no-slide-size", "presentation.xml declares no slide size; assuming 4:3")
	}
	switch r := float64(d.SlideW) / float64(d.SlideH); {
	case math.Abs(r-16.0/9) < 0.02:
		d.Aspect = "16:9"
	case math.Abs(r-4.0/3) < 0.02:
		d.Aspect = "4:3"
	case math.Abs(r-16.0/10) < 0.02:
		d.Aspect = "16:10"
	default:
		d.Aspect = fmt.Sprintf("%.2f:1", r)
	}
	for _, ef := range pres.Find("embeddedFont") {
		d.EmbeddedFont = append(d.EmbeddedFont, ef.Child("font").A("typeface"))
	}
	presRels := pk.Rels(presPart)

	colors, fonts, sizes := counter{}, counter{}, counter{}
	tokens := map[string]bool{}
	type picUse struct {
		where []string
		score float64
		named bool
	}
	pics := map[string]*picUse{}
	notePic := func(s rawShape, where string, weight float64) {
		if s.media == "" {
			return
		}
		u := pics[s.media]
		if u == nil {
			u = &picUse{}
			pics[s.media] = u
		}
		b := d.box(s.x, s.y, s.w, s.h)
		corner := ""
		if b.FY < 0.18 {
			corner = "top"
		} else if b.FY+b.FH > 0.82 {
			corner = "bottom"
		}
		if b.FX < 0.2 {
			corner += "-left"
		} else if b.FX+b.FW > 0.8 {
			corner += "-right"
		}
		corner = strings.TrimPrefix(corner, "-")
		area := b.FW * b.FH
		sc := weight
		if area < 0.08 {
			sc += 0.3
		}
		if strings.Contains(corner, "-") {
			sc += 0.2
		}
		low := strings.ToLower(s.name + " " + s.descr)
		if strings.Contains(low, "logo") || strings.Contains(low, "brand") || strings.Contains(low, "mark") {
			sc += 0.3
			u.named = true
		}
		u.score = math.Max(u.score, sc)
		u.where = append(u.where, fmt.Sprintf("%s %s %.1f%% x %.1f%% of slide", where, strings.TrimSpace(corner), b.FW*100, b.FH*100))
	}
	scanUse := func(root *Node, th Theme, clrMap map[string]string) {
		for _, sf := range root.Find("solidFill") {
			colors.add(th.colorOf(sf, clrMap), 1)
		}
		for _, name := range []string{"rPr", "defRPr", "endParaRPr"} {
			for _, r := range root.Find(name) {
				if f := r.Child("latin").A("typeface"); f != "" {
					fonts.add(th.Font(f), 1)
				}
				if name != "endParaRPr" {
					if v := r.A("sz"); v != "" {
						sizes.add(strconv.FormatFloat(float64(atoi64(v))/100, 'f', -1, 64), 1)
					}
				}
			}
		}
		for _, p := range root.Find("p") {
			for _, tk := range reToken.FindAllString(p.TextOf("t"), -1) {
				tokens[tk] = true
			}
		}
	}

	layoutUse := map[string]int{}
	var slideParts []string
	for _, id := range pres.Child("sldIdLst").All("sldId") {
		if r, ok := presRels[id.A("r:id")]; ok {
			slideParts = append(slideParts, r.Target)
			layoutUse[pk.RelOfType(r.Target, "slideLayout")]++
		}
	}
	d.Slides = len(slideParts)

	for _, mid := range pres.Child("sldMasterIdLst").All("sldMasterId") {
		mPart := presRels[mid.A("r:id")].Target
		mx := pk.XML(mPart)
		if mx == nil {
			diag("error", "deck.master-missing", "master relationship %s does not resolve to a part", mid.A("r:id"))
			continue
		}
		thPart := pk.RelOfType(mPart, "theme")
		th := parseTheme(pk.XML(thPart), thPart)
		clrMap := map[string]string{}
		for k, v := range mx.Child("clrMap").Attr {
			clrMap[k] = v
		}
		mp := MasterProfile{Part: mPart, Theme: th}
		mp.Background = backgroundOf(mx, th, clrMap)
		tx := mx.Child("txStyles")
		overlay(th, clrMap, tx.Child("titleStyle", "lvl1pPr"), &mp.Title)
		for i := 1; i <= 5; i++ {
			lvl := tx.Child("bodyStyle", fmt.Sprintf("lvl%dpPr", i))
			if lvl == nil {
				break
			}
			var tp TextProps
			overlay(th, clrMap, lvl, &tp)
			mp.Body = append(mp.Body, tp)
		}
		scanUse(mx, th, clrMap)
		mShapes := shapesOf(pk, mPart, th, clrMap)
		resolve := func(s rawShape, layout bool) (TextProps, Box, bool) {
			var tp TextProps
			overlay(th, clrMap, tx.Child(styleFamily(s.phType), "lvl1pPr"), &tp)
			inherited := false
			x, y, w, h := s.x, s.y, s.w, s.h
			if layout {
				if m := matchMasterPh(mShapes, s); m != nil {
					overlay(th, clrMap, m.el.Child("txBody", "lstStyle", "lvl1pPr"), &tp)
					if a := m.el.Child("txBody", "bodyPr").A("anchor"); a != "" {
						tp.Anchor = a
					}
					if !s.hasXfrm {
						inherited, x, y, w, h = true, m.x, m.y, m.w, m.h
					}
				}
			}
			body := s.el.Child("txBody")
			overlay(th, clrMap, body.Child("lstStyle", "lvl1pPr"), &tp)
			if a := body.Child("bodyPr").A("anchor"); a != "" {
				tp.Anchor = a
			}
			if p := body.Child("p"); p != nil {
				if a := p.Child("pPr").A("algn"); a != "" {
					tp.Align = a
				}
				overlayRun(th, clrMap, p.Child("r", "rPr"), &tp)
			}
			if tp.Font == "" {
				if styleFamily(s.phType) == "titleStyle" {
					tp.Font = th.MajorFont
				} else {
					tp.Font = th.MinorFont
				}
			}
			return tp, d.box(x, y, w, h), inherited
		}
		for _, s := range mShapes {
			if s.isPh {
				tp, b, _ := resolve(s, false)
				mp.Slots = append(mp.Slots, Slot{Name: baseSlotName(s.phType), PhType: s.phType, Idx: s.phIdx, ShapeName: s.name, Box: b, Text: tp, Prompt: clip(s.text, 60), Confidence: 0.95})
			} else if s.hasXfrm {
				mp.Furniture = append(mp.Furniture, furnitureOf(d, s))
				notePic(s, "master", 0.35)
			}
		}
		mRels := pk.Rels(mPart)
		names := map[string]int{}
		for _, lid := range mx.Child("sldLayoutIdLst").All("sldLayoutId") {
			lPart := mRels[lid.A("r:id")].Target
			lx := pk.XML(lPart)
			if lx == nil {
				diag("error", "deck.layout-missing", "layout relationship %s of %s does not resolve", lid.A("r:id"), path.Base(mPart))
				continue
			}
			lp := LayoutProfile{Name: lx.Child("cSld").A("name"), Part: lPart, Type: lx.A("type"), UsedBy: layoutUse[lPart]}
			if lp.Name == "" {
				diag("warn", "deck.layout-unnamed", "%s has no name; authors cannot tell it apart in New Slide", path.Base(lPart))
			}
			names[lp.Name]++
			scanUse(lx, th, clrMap)
			lShapes := shapesOf(pk, lPart, th, clrMap)
			lp.Background = backgroundOf(lx, th, clrMap)
			for _, s := range lShapes {
				if s.isPh {
					tp, b, inh := resolve(s, true)
					sl := Slot{PhType: s.phType, Idx: s.phIdx, ShapeName: s.name, Box: b, Inherited: inh, Text: tp, Prompt: clip(s.text, 60)}
					if b.FX < -0.001 || b.FY < -0.001 || b.FX+b.FW > 1.001 || b.FY+b.FH > 1.001 {
						diag("error", "deck.slot-off-slide", "layout %q placeholder %q extends beyond the slide", lp.Name, s.name)
					}
					lp.Slots = append(lp.Slots, sl)
					continue
				}
				if !s.hasXfrm {
					continue
				}
				f := furnitureOf(d, s)
				if lp.Background == "" && f.Kind == "rect" && f.Fill != "" && f.Box.FW >= 0.97 && f.Box.FH >= 0.97 {
					lp.Background = f.Fill // a full-bleed panel is the background in practice
				}
				lp.Furniture = append(lp.Furniture, f)
				notePic(s, "layout "+strconv.Quote(lp.Name), 0.2)
			}
			if lp.Background == "" {
				lp.Background = mp.Background
			}
			if c, ok := ParseHex(lp.Background); ok {
				lp.Dark = c.Lum() < 0.2
			}
			nameSlots(&lp)
			lp.Role, lp.RoleConfidence, lp.RoleWhy = layoutRole(lp)
			mp.Layouts = append(mp.Layouts, lp)
		}
		for n, c := range names {
			if c > 1 && n != "" {
				diag("warn", "deck.layout-duplicate-name", "%d layouts share the name %q", c, n)
			}
		}
		d.Masters = append(d.Masters, mp)
	}
	if len(d.Masters) == 0 {
		diag("error", "deck.no-master", "no slide master could be resolved")
		return d, diags, nil
	}
	if len(d.Masters) > 1 {
		diag("info", "deck.multi-master", "%d slide masters; the first is treated as the brand master", len(d.Masters))
	}
	th0 := d.Masters[0].Theme
	var allText strings.Builder
	inPh, total := 0, 0
	for i, sp := range slideParts {
		sx := pk.XML(sp)
		if sx == nil {
			continue
		}
		scanUse(sx, th0, nil)
		for _, s := range shapesOf(pk, sp, th0, nil) {
			n := len([]rune(s.text))
			total += n
			if s.isPh {
				inPh += n
			}
			if s.text != "" {
				allText.WriteString(s.text + "\n")
			}
			if s.kind == "graphicFrame" {
				switch uri := s.el.First("graphicData").A("uri"); {
				case strings.HasSuffix(uri, "/chart"):
					d.Charts++
				case strings.HasSuffix(uri, "/table"):
					d.Tables++
				}
			}
			if s.kind == "pic" && !s.isPh {
				notePic(s, fmt.Sprintf("slide %d", i+1), 0)
			}
		}
	}
	d.Text = allText.String()
	if total > 0 {
		d.InSlotShare = round(float64(inPh)/float64(total), 3)
		if d.InSlotShare < 0.5 {
			diag("warn", "deck.freeform-text", "only %.0f%% of slide text sits in layout placeholders; the rest is hand-placed text boxes that a template cannot restyle", d.InSlotShare*100)
		}
	}
	d.ColorUse, d.FontUse, d.SizeUse = colors.ranked(16), fonts.ranked(10), sizes.ranked(12)
	for t := range tokens {
		d.Tokens = append(d.Tokens, t)
	}
	sort.Strings(d.Tokens)
	d.Grid = inferGrid(d)

	// Logos: rank picture media that behaves like a mark.
	medias := make([]string, 0, len(pics))
	for m := range pics {
		medias = append(medias, m)
	}
	sort.Strings(medias)
	for _, m := range medias {
		u := pics[m]
		onSlides := 0
		for _, w := range u.where {
			if strings.HasPrefix(w, "slide ") {
				onSlides++
			}
		}
		score := u.score
		if d.Slides >= 3 && onSlides*2 >= d.Slides {
			score += 0.3
		}
		if len(u.where) > onSlides && len(u.where) >= 2 {
			score += 0.1
		}
		if score < 0.5 {
			continue
		}
		lg := Logo{Source: base, Media: m, Format: strings.TrimPrefix(strings.ToLower(path.Ext(m)), "."),
			Placements: dedupe(u.where, 6), Score: round(math.Min(score, 0.99), 2)}
		why := []string{"small picture"}
		if len(u.where) > onSlides {
			why = append(why, "lives on the master or a layout")
		}
		if u.named {
			why = append(why, "shape is named as a logo")
		}
		lg.Why = strings.Join(why, "; ")
		data := pk.Parts[m]
		sum := sha256.Sum256(data)
		lg.SHA256 = hex.EncodeToString(sum[:])
		if cfg, _, err := image.DecodeConfig(bytes.NewReader(data)); err == nil {
			lg.WidthPx, lg.HeightPx = cfg.Width, cfg.Height
		}
		if exportDir != "" && len(data) > 0 {
			out := filepath.Join(exportDir, "logos", strings.TrimSuffix(base, filepath.Ext(base))+"_"+path.Base(m))
			if os.MkdirAll(filepath.Dir(out), 0o755) == nil && os.WriteFile(out, data, 0o644) == nil {
				lg.Exported = out
			}
		}
		d.Logos = append(d.Logos, lg)
	}
	sort.SliceStable(d.Logos, func(i, j int) bool { return d.Logos[i].Score > d.Logos[j].Score })
	if len(d.Logos) == 0 {
		diag("info", "deck.no-logo", "no logo-like picture on the master or layouts; the brand mark is not part of this template")
	}

	// Theme hygiene.
	if len(d.FontUse) > 0 {
		top := d.FontUse[0]
		if top.Share > 0.5 && !strings.EqualFold(top.Value, th0.MajorFont) && !strings.EqualFold(top.Value, th0.MinorFont) {
			diag("warn", "deck.theme-fonts-bypassed", "%.0f%% of explicit font settings name %q, but the theme font scheme is %q / %q: fonts are applied by hand rather than through the theme",
				top.Share*100, top.Value, th0.MajorFont, th0.MinorFont)
		}
	}
	themeSet := []RGB{}
	for _, slot := range ThemeSlots {
		if c, ok := ParseHex(th0.Colors[slot]); ok {
			themeSet = append(themeSet, c)
		}
	}
	var off []string
	for _, u := range d.ColorUse {
		c, ok := ParseHex(u.Value)
		if !ok || c.Chroma() < 0.12 {
			continue // neutrals are tints of ink and paper
		}
		near := false
		for _, t := range themeSet {
			h1, _, _ := c.HSL()
			h2, s2, _ := t.HSL()
			if Dist(c, t) < 24 || (s2 > 0.12 && math.Abs(h1-h2) < 12) {
				near = true
				break
			}
		}
		if !near {
			off = append(off, fmt.Sprintf("%s (%dx)", u.Value, u.Count))
		}
	}
	if len(off) > 0 {
		diag("info", "deck.off-theme-colors", "colours used that are not a theme colour or a tint of one: %s", strings.Join(off[:min(len(off), 5)], ", "))
	}
	for _, u := range d.FontUse {
		if !FontInstalled(u.Value) && !contains(d.EmbeddedFont, u.Value) {
			diag("warn", "font.not-installed", "font %q is used %d times but is neither installed nor embedded; Office will substitute it", u.Value, u.Count)
		}
	}
	unused := 0
	for _, l := range d.Masters[0].Layouts {
		if l.UsedBy == 0 {
			unused++
		}
	}
	if d.Slides > 0 && unused > 0 {
		diag("info", "deck.unused-layouts", "%d of %d layouts are not used by any slide", unused, len(d.Masters[0].Layouts))
	}
	return d, diags, nil
}

func backgroundOf(n *Node, th Theme, clrMap map[string]string) string {
	bg := n.Child("cSld", "bg")
	if c := th.colorOf(bg.Child("bgPr", "solidFill"), clrMap); c != "" {
		return c
	}
	return th.colorOf(bg.Child("bgRef"), clrMap)
}

func furnitureOf(d *DeckAudit, s rawShape) Furniture {
	f := Furniture{Name: s.name, Box: d.box(s.x, s.y, s.w, s.h), Fill: s.fill, Line: s.line, Text: clip(s.text, 60), Media: s.media}
	switch s.kind {
	case "pic":
		f.Kind = "picture"
	case "cxnSp":
		f.Kind = "line"
	case "grpSp":
		f.Kind = "group"
	case "sp":
		geom := s.el.Child("spPr", "prstGeom").A("prst")
		switch {
		case geom == "line" || (s.h == 0 || s.w == 0) && s.line != "":
			f.Kind = "line"
		case s.text != "" && s.fill == "":
			f.Kind = "text"
		case geom == "rect" || geom == "roundRect" || geom == "":
			f.Kind = "rect"
		default:
			f.Kind = geom
		}
	default:
		f.Kind = "other"
	}
	return f
}

func baseSlotName(phType string) string {
	switch phType {
	case "title", "ctrTitle":
		return "title"
	case "subTitle":
		return "subtitle"
	case "dt":
		return "date"
	case "ftr":
		return "footer"
	case "sldNum":
		return "slideNumber"
	case "pic":
		return "picture"
	case "tbl":
		return "table"
	case "body", "obj":
		return "body"
	}
	return phType
}

var slotKeywords = []struct{ key, slot string }{
	{"kicker", "kicker"}, {"eyebrow", "kicker"}, {"overline", "kicker"}, {"label", "label"},
	{"quote", "quote"}, {"attribution", "attribution"}, {"byline", "attribution"}, {"source", "source"},
	{"caption", "caption"}, {"takeaway", "takeaway"}, {"lead", "lead"}, {"meta", "meta"},
	{"kpi", "kpi"}, {"metric", "kpi"}, {"stat", "kpi"}, {"number", "kpi"}, {"value", "kpi"},
	{"agenda", "agenda"}, {"note", "note"},
}

// nameSlots assigns each placeholder a semantic slot name with a confidence,
// using the placeholder type first, then the author's shape name, then
// geometry and typography relative to the title.
func nameSlots(lp *LayoutProfile) {
	var title *Slot
	for i := range lp.Slots {
		if lp.Slots[i].PhType == "title" || lp.Slots[i].PhType == "ctrTitle" {
			title = &lp.Slots[i]
			break
		}
	}
	var bodies []*Slot
	for i := range lp.Slots {
		s := &lp.Slots[i]
		switch s.PhType {
		case "body", "obj":
			bodies = append(bodies, s)
		default:
			s.Name, s.Confidence, s.Why = baseSlotName(s.PhType), 0.97, "placeholder type "+s.PhType
		}
	}
	for _, s := range bodies {
		low := strings.ToLower(s.ShapeName + " ")
		for _, kw := range slotKeywords {
			if strings.Contains(low, kw.key) {
				s.Name, s.Confidence, s.Why = kw.slot, 0.9, "shape name contains \""+kw.key+"\""
				break
			}
		}
		if s.Name != "" {
			continue
		}
		small := s.Text.SizePt > 0 && s.Text.SizePt <= 12
		switch {
		case title != nil && small && s.Box.FY < title.Box.FY && s.Box.FH < 0.08:
			s.Name, s.Confidence, s.Why = "kicker", 0.75, "small text set above the title"
		case small && s.Box.FY > 0.84:
			s.Name, s.Confidence, s.Why = "source", 0.6, "small text in the bottom band"
		case s.Text.Italic && s.Text.SizePt >= 20:
			s.Name, s.Confidence, s.Why = "quote", 0.65, "large italic text"
		case s.Text.SizePt >= 40 && s.Box.FW < 0.3:
			s.Name, s.Confidence, s.Why = "kpi", 0.6, "very large text in a narrow box"
		default:
			s.Name, s.Confidence, s.Why = "body", 0.85, "body placeholder"
		}
	}
	// Disambiguate repeated names by reading order (top-to-bottom, left-to-right).
	groups := map[string][]*Slot{}
	for i := range lp.Slots {
		groups[lp.Slots[i].Name] = append(groups[lp.Slots[i].Name], &lp.Slots[i])
	}
	for name, g := range groups {
		if len(g) < 2 {
			continue
		}
		sort.SliceStable(g, func(i, j int) bool {
			if math.Abs(g[i].Box.FY-g[j].Box.FY) > 0.04 {
				return g[i].Box.FY < g[j].Box.FY
			}
			return g[i].Box.FX < g[j].Box.FX
		})
		sameRow := math.Abs(g[0].Box.FY-g[len(g)-1].Box.FY) <= 0.04 && math.Abs(g[0].Box.FX-g[len(g)-1].Box.FX) > 0.1
		for i, s := range g {
			switch {
			case name == "body" && len(g) == 2 && sameRow:
				s.Name = []string{"body.left", "body.right"}[i]
				s.Why += "; two bodies side by side"
			default:
				s.Name = fmt.Sprintf("%s.%d", name, i+1)
			}
		}
	}
}

var roleKeywords = []struct{ key, role string }{
	{"cover", "cover"}, {"title slide", "cover"}, {"closing", "closing"}, {"thank", "closing"}, {"end", "closing"},
	{"section", "section"}, {"divider", "section"}, {"chapter", "section"}, {"agenda", "agenda"}, {"contents", "agenda"},
	{"quote", "quote"}, {"statement", "statement"}, {"big idea", "statement"}, {"kpi", "kpi"}, {"metric", "kpi"}, {"number", "kpi"},
	{"comparison", "comparison"}, {"two", "two-column"}, {"2", "two-column"}, {"split", "two-column"}, {"column", "two-column"},
	{"chart", "chart"}, {"table", "table"}, {"picture", "picture"}, {"photo", "picture"}, {"image", "picture"},
	{"blank", "blank"}, {"title only", "title-only"}, {"canvas", "title-only"}, {"content", "content"}, {"text", "content"},
}

var typeRoles = map[string]string{
	"title": "cover", "secHead": "section", "obj": "content", "tx": "content", "twoObj": "two-column",
	"twoTxTwoObj": "comparison", "titleOnly": "title-only", "blank": "blank", "picTx": "picture", "objTx": "content",
}

// layoutRole decides what a layout is for. The author's name wins when it is
// explicit; otherwise the declared type; otherwise the shape of the slots.
func layoutRole(lp LayoutProfile) (string, float64, string) {
	// Match whole words: "agenda" must not match "end".
	low := " " + strings.Join(strings.FieldsFunc(strings.ToLower(lp.Name), func(r rune) bool {
		return !(r >= 'a' && r <= 'z' || r >= '0' && r <= '9')
	}), " ") + " "
	for _, kw := range roleKeywords {
		if strings.Contains(low, " "+kw.key+" ") {
			return kw.role, 0.9, "layout name contains \"" + kw.key + "\""
		}
	}
	if r, ok := typeRoles[lp.Type]; ok {
		return r, 0.8, "declared layout type " + lp.Type
	}
	count := map[string]int{}
	var title *Slot
	for i, s := range lp.Slots {
		k := s.Name
		if j := strings.IndexByte(k, '.'); j > 0 {
			k = k[:j]
		}
		count[k]++
		if k == "title" {
			title = &lp.Slots[i]
		}
	}
	switch {
	case count["chart"] > 0:
		return "chart", 0.7, "has a chart placeholder"
	case count["table"] > 0:
		return "table", 0.7, "has a table placeholder"
	case count["picture"] > 0:
		return "picture", 0.65, "has a picture placeholder"
	case count["kpi"] >= 2:
		return "kpi", 0.65, "several large-number slots"
	case count["quote"] > 0:
		return "quote", 0.65, "has a quote slot"
	case count["body"] >= 2:
		return "two-column", 0.65, "two or more body slots"
	case title != nil && count["body"] == 0 && count["subtitle"] > 0:
		return "cover", 0.6, "title and subtitle only"
	case title != nil && count["body"] == 0:
		if title.Text.SizePt >= 40 {
			return "statement", 0.55, "one large title and nothing else"
		}
		return "title-only", 0.6, "title with an open canvas"
	case title == nil && len(lp.Slots) == 0:
		return "blank", 0.7, "no placeholders"
	}
	return "content", 0.55, "title and one body"
}

// inferGrid reads the margins and column edges that the layouts agree on.
func inferGrid(d *DeckAudit) Grid {
	var boxes []Box
	for _, m := range d.Masters {
		for _, l := range m.Layouts {
			for _, s := range l.Slots {
				switch s.PhType {
				case "dt", "ftr", "sldNum":
				default:
					boxes = append(boxes, s.Box)
				}
			}
		}
	}
	g := Grid{}
	if len(boxes) == 0 {
		return g
	}
	lefts := counter{}
	l, r, t, b := 1.0, 0.0, 1.0, 0.0
	for _, bx := range boxes {
		lefts.add(strconv.FormatFloat(round(bx.FX, 2), 'f', 2, 64), 1)
		l, t = math.Min(l, bx.FX), math.Min(t, bx.FY)
		r, b = math.Max(r, bx.FX+bx.FW), math.Max(b, bx.FY+bx.FH)
	}
	ranked := lefts.ranked(0)
	// The margin is the left edge most layouts share, not the single smallest.
	margin, _ := strconv.ParseFloat(ranked[0].Value, 64)
	g.MarginLeft, g.MarginRight = margin, round(1-r, 3)
	g.MarginTop, g.MarginBottom = round(t, 3), round(1-b, 3)
	for _, u := range ranked {
		v, _ := strconv.ParseFloat(u.Value, 64)
		g.ColumnEdges = append(g.ColumnEdges, v)
	}
	sort.Float64s(g.ColumnEdges)
	g.Confidence = round(ranked[0].Share, 2)
	// Gutter: the gap between horizontally adjacent slots on the same row.
	var gaps []float64
	maxCols := 1
	for i, a := range boxes {
		row := 1
		for j, c := range boxes {
			if i == j || math.Abs(a.FY-c.FY) > 0.03 || math.Abs(a.FH-c.FH) > 0.2 {
				continue
			}
			if gap := c.FX - (a.FX + a.FW); gap > 0.004 && gap < 0.12 {
				gaps = append(gaps, gap)
			}
			if c.FX > a.FX {
				row++
			}
		}
		maxCols = max(maxCols, row)
	}
	g.Columns = min(maxCols, 12)
	if len(gaps) > 0 {
		sort.Float64s(gaps)
		g.Gutter = round(gaps[len(gaps)/2], 3)
	}
	return g
}

func clip(s string, n int) string {
	r := []rune(strings.TrimSpace(s))
	if len(r) <= n {
		return string(r)
	}
	return string(r[:n-1]) + "…"
}

func dedupe(in []string, limit int) []string {
	seen := map[string]bool{}
	var out []string
	for _, s := range in {
		if !seen[s] {
			seen[s] = true
			out = append(out, s)
		}
	}
	if limit > 0 && len(out) > limit {
		out = out[:limit]
	}
	return out
}

func contains(list []string, v string) bool {
	for _, s := range list {
		if strings.EqualFold(s, v) {
			return true
		}
	}
	return false
}
