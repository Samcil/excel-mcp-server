package dna

import (
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"image"
	"math"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"unicode"
)

type wStyle struct {
	id, name, typ, basedOn string
	custom, isDefault      bool
	el                     *Node
}

var wThemeColor = map[string]string{
	"text1": "dk1", "dark1": "dk1", "background1": "lt1", "light1": "lt1",
	"text2": "dk2", "dark2": "dk2", "background2": "lt2", "light2": "lt2",
	"accent1": "accent1", "accent2": "accent2", "accent3": "accent3", "accent4": "accent4",
	"accent5": "accent5", "accent6": "accent6", "hyperlink": "hlink", "followedHyperlink": "folHlink",
}

func wOn(n *Node) bool {
	if n == nil {
		return false
	}
	v := n.A("val")
	return v != "0" && v != "false" && v != "none"
}

func twips(s string) float64 { v, _ := strconv.ParseFloat(s, 64); return v / 20 }

// wColor resolves a w:color / w:shd style colour element.
func wColor(th Theme, n *Node, attr string) string {
	if n == nil {
		return ""
	}
	if tc := n.A("themeColor"); tc != "" && attr == "val" {
		if c, ok := ParseHex(th.Colors[wThemeColor[tc]]); ok {
			return c.Hex()
		}
	}
	if c, ok := ParseHex(n.A(attr)); ok && n.A(attr) != "auto" {
		return c.Hex()
	}
	return ""
}

func wFont(th Theme, rf *Node) string {
	if rf == nil {
		return ""
	}
	if f := rf.A("ascii"); f != "" {
		return f
	}
	switch t := rf.A("asciiTheme"); {
	case strings.HasPrefix(t, "major"):
		return th.MajorFont
	case strings.HasPrefix(t, "minor"):
		return th.MinorFont
	}
	return ""
}

func overlayW(th Theme, pPr, rPr *Node, sp *StyleProfile) {
	if rPr != nil {
		if f := wFont(th, rPr.Child("rFonts")); f != "" {
			sp.Text.Font = f
		}
		if sz := rPr.Child("sz"); sz != nil {
			v, _ := strconv.ParseFloat(sz.A("val"), 64)
			sp.Text.SizePt = v / 2
		}
		if b := rPr.Child("b"); b != nil {
			sp.Text.Bold = wOn(b)
		}
		if i := rPr.Child("i"); i != nil {
			sp.Text.Italic = wOn(i)
		}
		if wOn(rPr.Child("caps")) {
			sp.Text.Caps = "all"
		} else if wOn(rPr.Child("smallCaps")) {
			sp.Text.Caps = "small"
		}
		if c := wColor(th, rPr.Child("color"), "val"); c != "" {
			sp.Text.Color = c
		}
		if s := rPr.Child("spacing"); s != nil {
			sp.Text.Tracking = twips(s.A("val"))
		}
	}
	if pPr == nil {
		return
	}
	if s := pPr.Child("spacing"); s != nil {
		if s.Has("before") {
			sp.SpaceBefore = twips(s.A("before"))
		}
		if s.Has("after") {
			sp.SpaceAfter = twips(s.A("after"))
		}
		if s.Has("line") {
			sp.LineRule = s.A("lineRule")
			if sp.LineRule == "" || sp.LineRule == "auto" {
				v, _ := strconv.ParseFloat(s.A("line"), 64)
				sp.LineHeight, sp.LineRule = round(v/240, 2), "multiple"
			} else {
				sp.LineHeight = twips(s.A("line"))
			}
		}
	}
	if ind := pPr.Child("ind"); ind != nil {
		l := ind.A("left")
		if l == "" {
			l = ind.A("start")
		}
		sp.IndentLeft = twips(l)
	}
	if jc := pPr.Child("jc").A("val"); jc != "" {
		sp.Text.Align = jc
	}
	if kn := pPr.Child("keepNext"); kn != nil {
		sp.KeepNext = wOn(kn)
	}
	if ol := pPr.Child("outlineLvl"); ol != nil {
		v, _ := strconv.Atoi(ol.A("val"))
		if v < 9 {
			sp.Outline = v + 1
		}
	}
	if bd := pPr.Child("pBdr"); bd != nil {
		for _, side := range []string{"bottom", "top", "left"} {
			if e := bd.Child(side); e != nil && e.A("val") != "nil" && e.A("val") != "none" {
				w, _ := strconv.ParseFloat(e.A("sz"), 64)
				sp.Border = strings.TrimSpace(fmt.Sprintf("%s %.2gpt %s", side, w/8, wColor(th, e, "color")))
				break
			}
		}
	}
	if c := wColor(th, pPr.Child("shd"), "fill"); c != "" {
		sp.Shade = c
	}
}

var styleRoles = []struct{ key, role string }{
	{"title", "title"}, {"subtitle", "subtitle"}, {"kicker", "kicker"}, {"eyebrow", "kicker"}, {"overline", "kicker"},
	{"quote", "quote"}, {"pull", "quote"}, {"callout", "callout"}, {"caption", "caption"}, {"source", "caption"},
	{"lead", "lead"}, {"intro", "lead"}, {"standfirst", "lead"}, {"meta", "meta"}, {"byline", "meta"},
	{"toc", "toc"}, {"header", "header"}, {"footer", "footer"}, {"list", "list"}, {"bullet", "list"},
	{"table", "table"}, {"figure", "figure"}, {"kpi", "kpi"}, {"metric", "kpi"}, {"note", "note"},
	{"body", "body"}, {"normal", "body"},
}

func styleRole(sp StyleProfile) (string, float64) {
	low := strings.ToLower(sp.Name + " " + sp.ID)
	if sp.Outline > 0 || strings.Contains(low, "heading") {
		lvl := sp.Outline
		if lvl == 0 {
			for _, r := range low {
				if unicode.IsDigit(r) {
					lvl = int(r - '0')
					break
				}
			}
		}
		if lvl > 0 {
			return fmt.Sprintf("heading%d", lvl), 0.95
		}
	}
	if strings.Contains(low, "subtitle") {
		return "subtitle", 0.95
	}
	for _, kw := range styleRoles {
		if strings.Contains(low, kw.key) {
			return kw.role, 0.85
		}
	}
	return "", 0
}

var (
	reMergeField = regexp.MustCompile(`(?i)\b(MERGEFIELD|DOCPROPERTY|DOCVARIABLE)\s+"?([^"\\\s]+)`)
	reFieldKind  = regexp.MustCompile(`^\s*([A-Z]+)`)
)

// AuditDoc reads a .docx/.dotx: page geometry, theme, every style resolved
// through its basedOn chain, table typography, headers and footers, fill
// slots, and a measured voice profile.
func AuditDoc(file, exportDir string) (*DocAudit, []Diagnostic, error) {
	pk, err := OpenPkg(file)
	if err != nil {
		return nil, nil, err
	}
	base := filepath.Base(file)
	const docPart = "word/document.xml"
	doc := pk.XML(docPart)
	if doc == nil {
		return nil, nil, fmt.Errorf("%s has no word/document.xml", base)
	}
	d := &DocAudit{Path: file, Kind: "docx"}
	var diags []Diagnostic
	diag := func(level, code, format string, args ...any) {
		diags = append(diags, Diagnostic{Level: level, Code: code, Message: fmt.Sprintf(format, args...), Source: base})
	}
	docRels := pk.Rels(docPart)
	thPart := pk.RelOfType(docPart, "theme")
	th := parseTheme(pk.XML(thPart), thPart)
	d.Theme = th

	// Styles.
	stylesX := pk.XML("word/styles.xml")
	styles := map[string]*wStyle{}
	var order []string
	defaultPara := ""
	for _, s := range stylesX.All("style") {
		ws := &wStyle{id: s.A("styleId"), typ: s.A("type"), name: s.Child("name").A("val"), basedOn: s.Child("basedOn").A("val"),
			custom: s.A("customStyle") == "1", isDefault: s.A("default") == "1", el: s}
		styles[ws.id] = ws
		order = append(order, ws.id)
		if ws.typ == "paragraph" && ws.isDefault {
			defaultPara = ws.id
		}
	}
	resolve := func(id string) StyleProfile {
		var chain []*wStyle
		for cur, guard := styles[id], 0; cur != nil && guard < 20; cur, guard = styles[cur.basedOn], guard+1 {
			chain = append(chain, cur)
		}
		ws := styles[id]
		sp := StyleProfile{ID: id}
		if ws != nil {
			sp.Name, sp.Type, sp.BasedOn, sp.Custom = ws.name, ws.typ, ws.basedOn, ws.custom
		}
		dd := stylesX.Child("docDefaults")
		overlayW(th, dd.Child("pPrDefault", "pPr"), dd.Child("rPrDefault", "rPr"), &sp)
		for i := len(chain) - 1; i >= 0; i-- {
			overlayW(th, chain[i].el.Child("pPr"), chain[i].el.Child("rPr"), &sp)
		}
		if sp.Text.Font == "" {
			sp.Text.Font = th.MinorFont
		}
		if sp.Text.SizePt == 0 {
			sp.Text.SizePt = 10
		}
		return sp
	}

	// Body scan.
	body := doc.Child("body")
	uses := counter{}
	colors, fonts := counter{}, counter{}
	tokens, controls, fields, marks := map[string]bool{}, map[string]bool{}, map[string]bool{}, map[string]bool{}
	directChars, totalChars, emptyParas, fakeHeads := 0, 0, 0, 0
	var text strings.Builder
	scanPara := func(p *Node) {
		d.Paragraphs++
		id := p.Child("pPr", "pStyle").A("val")
		if id == "" {
			id = defaultPara
		}
		uses.add(id, 1)
		pt := strings.TrimSpace(p.TextOf("t"))
		if pt == "" {
			emptyParas++
		}
		for _, tk := range reToken.FindAllString(pt, -1) {
			tokens[tk] = true
		}
		allBold := pt != ""
		for _, r := range p.Find("r") {
			n := len([]rune(r.TextOf("t")))
			totalChars += n
			rp := r.Child("rPr")
			if rp.Child("rFonts") != nil || rp.Child("sz") != nil || rp.Child("color") != nil {
				directChars += n
			}
			fonts.add(wFont(th, rp.Child("rFonts")), n)
			colors.add(wColor(th, rp.Child("color"), "val"), n)
			if n > 0 && !wOn(rp.Child("b")) {
				allBold = false
			}
		}
		role, _ := styleRole(resolve(id))
		if strings.HasPrefix(role, "heading") || role == "title" {
			d.headingSample = append(d.headingSample, pt)
		} else if allBold && len(strings.Fields(pt)) <= 9 && role == "body" {
			fakeHeads++
		}
		if pt != "" {
			text.WriteString(pt + "\n")
		}
	}
	tableUse := map[string]*TableProfile{}
	for _, tbl := range body.Find("tbl") {
		tp := profileTable(th, tbl)
		key := tp.Style + "|" + tp.HeaderFill + "|" + tp.RuleColor
		if cur, ok := tableUse[key]; ok {
			cur.Uses++
		} else {
			tp.Uses = 1
			tableUse[key] = &tp
		}
	}
	for _, p := range body.Find("p") {
		scanPara(p)
	}
	for _, sh := range body.Find("shd") {
		colors.add(wColor(th, sh, "fill"), 1)
	}
	for _, sdt := range doc.Find("sdtPr") {
		name := sdt.Child("alias").A("val")
		if name == "" {
			name = sdt.Child("tag").A("val")
		}
		if name != "" {
			controls[name] = true
		}
	}
	for _, bm := range doc.Find("bookmarkStart") {
		if n := bm.A("name"); n != "" && !strings.HasPrefix(n, "_") {
			marks[n] = true
		}
	}
	scanFields := func(root *Node, into map[string]bool) {
		var instr []string
		for _, f := range root.Find("fldSimple") {
			instr = append(instr, f.A("instr"))
		}
		for _, f := range root.Find("instrText") {
			instr = append(instr, f.Text)
		}
		for _, in := range instr {
			if m := reMergeField.FindStringSubmatch(in); m != nil {
				into[strings.ToUpper(m[1])+" "+m[2]] = true
			} else if m := reFieldKind.FindStringSubmatch(in); m != nil {
				into[m[1]] = true
			}
		}
	}
	scanFields(doc, fields)

	// Section geometry: the last sectPr of the body governs the document.
	if sect := body.Child("sectPr"); sect != nil {
		pg, mar := sect.Child("pgSz"), sect.Child("pgMar")
		ps := PageSetup{WidthPt: twips(pg.A("w")), HeightPt: twips(pg.A("h")), Orientation: "portrait", Columns: 1,
			MarginTop: twips(mar.A("top")), MarginBottom: twips(mar.A("bottom")), MarginLeft: twips(mar.A("left")), MarginRight: twips(mar.A("right")),
			TitlePage: sect.Child("titlePg") != nil}
		if ps.WidthPt > ps.HeightPt {
			ps.Orientation = "landscape"
		}
		short, long := math.Min(ps.WidthPt, ps.HeightPt), math.Max(ps.WidthPt, ps.HeightPt)
		switch {
		case math.Abs(short-595.3) < 2 && math.Abs(long-841.9) < 2:
			ps.Paper = "A4"
		case math.Abs(short-612) < 2 && math.Abs(long-792) < 2:
			ps.Paper = "Letter"
		default:
			ps.Paper = fmt.Sprintf("%.0f x %.0f pt", ps.WidthPt, ps.HeightPt)
		}
		if n, _ := strconv.Atoi(sect.Child("cols").A("num")); n > 1 {
			ps.Columns = n
		}
		ps.TextWidthPt = round(ps.WidthPt-ps.MarginLeft-ps.MarginRight, 1)
		d.Page = ps
	} else {
		diag("warn", "doc.no-section", "document has no section properties; page size and margins are Word defaults")
	}

	// Style profiles: every style in use, plus the structural built-ins.
	keep := map[string]bool{}
	for id := range uses {
		keep[id] = true
	}
	for _, id := range order {
		ws := styles[id]
		if ws.typ != "paragraph" {
			continue
		}
		sp := resolve(id)
		if r, _ := styleRole(sp); r != "" || ws.custom {
			keep[id] = true
		}
	}
	bodySize := 11.0
	for _, id := range order {
		if !keep[id] || styles[id] == nil || styles[id].typ != "paragraph" {
			continue
		}
		sp := resolve(id)
		sp.Uses = uses[id]
		sp.Role, sp.RoleConf = styleRole(sp)
		if id == defaultPara {
			sp.Role, sp.RoleConf = "body", 0.97
			bodySize = sp.Text.SizePt
		}
		d.Styles = append(d.Styles, sp)
	}
	if d.Page.TextWidthPt > 0 {
		// An average Latin character is about 0.5 em wide.
		d.Page.Measure = int(d.Page.TextWidthPt / float64(d.Page.Columns) / (bodySize * 0.5))
		if d.Page.Measure > 95 {
			diag("warn", "doc.long-measure", "body lines run to about %d characters; 60 to 80 reads best. Widen the margins or use a narrower text column", d.Page.Measure)
		}
	}

	// Table styles declared in styles.xml (even if unused) and tables present.
	for _, id := range order {
		ws := styles[id]
		if ws.typ != "table" || ws.isDefault {
			continue
		}
		tp := TableProfile{Style: ws.name}
		tp.OuterBorders, tp.VerticalRule, tp.RuleColor = tableBorders(th, ws.el.Child("tblPr", "tblBorders"))
		for _, cond := range ws.el.All("tblStylePr") {
			switch cond.A("type") {
			case "firstRow":
				tp.HeaderFill = wColor(th, cond.Child("tcPr", "shd"), "fill")
				tp.HeaderInk = wColor(th, cond.Child("rPr", "color"), "val")
				tp.HeaderBold = wOn(cond.Child("rPr", "b"))
			case "band1Horz", "band2Horz":
				if c := wColor(th, cond.Child("tcPr", "shd"), "fill"); c != "" {
					tp.Banding, tp.BandFill = true, c
				}
			}
		}
		for _, u := range tableUse {
			if u.Style == ws.id || u.Style == ws.name {
				tp.Uses += u.Uses
			}
		}
		d.Tables = append(d.Tables, tp)
	}
	keys := make([]string, 0, len(tableUse))
	for k := range tableUse {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	for _, k := range keys {
		u := *tableUse[k]
		if u.Style != "" {
			if ws := styles[u.Style]; ws != nil {
				u.Style = ws.name
			}
		}
		u.Style = strings.TrimSpace("direct formatting " + u.Style)
		d.Tables = append(d.Tables, u)
	}

	// Headers and footers.
	hasPageField := false
	ids := make([]string, 0, len(docRels))
	for id := range docRels {
		ids = append(ids, id)
	}
	sort.Strings(ids)
	for _, id := range ids {
		r := docRels[id]
		if r.Type != "header" && r.Type != "footer" {
			continue
		}
		hx := pk.XML(r.Target)
		if hx == nil {
			continue
		}
		f := Furnishing{Part: r.Target, Kind: r.Type}
		var parts []string
		for _, p := range hx.Find("p") {
			pt := strings.TrimSpace(p.TextOf("t"))
			if pt != "" {
				parts = append(parts, pt)
			}
			for _, tk := range reToken.FindAllString(pt, -1) {
				tokens[tk] = true
			}
		}
		f.Text = clip(strings.Join(parts, " | "), 160)
		fs := map[string]bool{}
		scanFields(hx, fs)
		for k := range fs {
			f.Fields = append(f.Fields, k)
			if k == "PAGE" {
				hasPageField = true
			}
		}
		sort.Strings(f.Fields)
		hRels := pk.Rels(r.Target)
		for _, bl := range hx.Find("blip") {
			if m := hRels[bl.A("r:embed")].Target; m != "" {
				f.Media = append(f.Media, m)
				d.Logos = append(d.Logos, exportLogo(pk, base, m, r.Type, 0.85, "picture in the "+r.Type, exportDir))
			}
		}
		if f.Text != "" || len(f.Fields) > 0 || len(f.Media) > 0 {
			d.Furnishings = append(d.Furnishings, f)
		}
	}
	// A small picture near the top of the body is usually the mark on a cover.
	for i, dr := range body.Find("drawing") {
		if i > 2 {
			break
		}
		low := strings.ToLower(dr.First("docPr").A("name") + " " + dr.First("docPr").A("descr"))
		ext := dr.First("extent")
		small := atoi64(ext.A("cx")) < 2400000 && atoi64(ext.A("cy")) < 1200000
		if m := docRels[dr.First("blip").A("r:embed")].Target; m != "" && (strings.Contains(low, "logo") || strings.Contains(low, "mark") || (i == 0 && small)) {
			d.Logos = append(d.Logos, exportLogo(pk, base, m, "cover", 0.7, "small picture at the head of the document", exportDir))
		}
	}
	d.Logos = mergeLogos(d.Logos)

	// Font table.
	for _, f := range pk.XML("word/fontTable.xml").All("font") {
		d.Fonts = append(d.Fonts, DocFont{Name: f.A("name"), AltName: f.Child("altName").A("val"), Family: f.Child("family").A("val"),
			Pitch: f.Child("pitch").A("val"), Panose: f.Child("panose1").A("val"),
			Embedded: f.Child("embedRegular") != nil || f.Child("embedBold") != nil})
	}
	glyphs := counter{}
	for _, lvl := range pk.XML("word/numbering.xml").Find("lvl") {
		if lvl.Child("numFmt").A("val") == "bullet" && lvl.A("ilvl") == "0" {
			glyphs.add(lvl.Child("lvlText").A("val"), 1)
		}
	}
	for _, u := range glyphs.ranked(3) {
		d.ListGlyphs = append(d.ListGlyphs, u.Value)
	}

	d.ColorUse, d.FontUse = colors.ranked(10), fonts.ranked(8)
	d.Tokens, d.Controls, d.Fields, d.Bookmarks = keysOf(tokens), keysOf(controls), keysOf(fields), keysOf(marks)
	if totalChars > 0 {
		d.DirectShare = round(float64(directChars)/float64(totalChars), 3)
	}
	d.Text = text.String()
	d.Voice = measureVoice(d.Text, d.headingSample)

	// Diagnostics.
	if d.DirectShare > 0.3 {
		diag("warn", "doc.direct-formatting", "%.0f%% of text overrides font, size or colour by hand instead of using a style; restyling the template will not reach it", d.DirectShare*100)
	}
	if fakeHeads >= 3 {
		diag("warn", "doc.fake-headings", "%d short all-bold body paragraphs look like headings typed by hand; they are invisible to the outline, TOC and screen readers", fakeHeads)
	}
	if d.Paragraphs > 20 && emptyParas*100/d.Paragraphs >= 15 {
		diag("warn", "doc.empty-paragraph-spacing", "%d of %d paragraphs are empty; vertical rhythm is made with blank lines rather than spacing in the styles", emptyParas, d.Paragraphs)
	}
	if len(d.Furnishings) == 0 {
		diag("info", "doc.no-furnishings", "no header or footer content")
	} else if !hasPageField {
		diag("info", "doc.no-page-number", "headers and footers carry no PAGE field")
	}
	for _, sp := range d.Styles {
		if sp.Uses > 0 && sp.Text.Font != "" && !FontInstalled(sp.Text.Font) {
			alt := ""
			for _, f := range d.Fonts {
				if strings.EqualFold(f.Name, sp.Text.Font) && (f.AltName != "" || f.Embedded) {
					alt = f.AltName
					if f.Embedded {
						alt = "embedded"
					}
				}
			}
			if alt == "" {
				diag("warn", "font.not-installed", "style %q uses %q, which is not installed, not embedded and has no altName fallback in the font table", sp.Name, sp.Text.Font)
			}
		}
	}
	if len(d.Logos) == 0 {
		diag("info", "doc.no-logo", "no logo in the header, footer or cover")
	}
	return d, diags, nil
}

func tableBorders(th Theme, b *Node) (outer, vertical bool, rule string) {
	if b == nil {
		return false, false, ""
	}
	on := func(side string) bool {
		e := b.Child(side)
		if e == nil || e.A("val") == "nil" || e.A("val") == "none" {
			return false
		}
		if rule == "" {
			rule = wColor(th, e, "color")
		}
		return true
	}
	h := on("insideH")
	top, bottom := on("top"), on("bottom")
	left, right := on("left"), on("right")
	vertical = on("insideV")
	_ = h
	return top && bottom && left && right, vertical, rule
}

func profileTable(th Theme, tbl *Node) TableProfile {
	tp := TableProfile{Style: tbl.Child("tblPr", "tblStyle").A("val")}
	tp.OuterBorders, tp.VerticalRule, tp.RuleColor = tableBorders(th, tbl.Child("tblPr", "tblBorders"))
	rows := tbl.All("tr")
	if len(rows) == 0 {
		return tp
	}
	if tc := rows[0].Child("tc"); tc != nil {
		tp.HeaderFill = wColor(th, tc.Child("tcPr", "shd"), "fill")
		if r := tc.First("r"); r != nil {
			tp.HeaderInk = wColor(th, r.Child("rPr", "color"), "val")
			tp.HeaderBold = wOn(r.Child("rPr", "b"))
		}
		if tp.RuleColor == "" {
			if e := tc.Child("tcPr", "tcBorders", "bottom"); e != nil {
				tp.RuleColor = wColor(th, e, "color")
			}
		}
	}
	fills := map[string]int{}
	numeric, right := 0, 0
	for i, row := range rows {
		if i == 0 {
			continue
		}
		for _, tc := range row.All("tc") {
			if i <= 4 {
				fills[wColor(th, tc.Child("tcPr", "shd"), "fill")]++
			}
			t := strings.TrimSpace(tc.TextOf("t"))
			if looksNumeric(t) {
				numeric++
				if jc := tc.First("jc").A("val"); jc == "right" || jc == "end" {
					right++
				}
			}
		}
	}
	if len(fills) >= 2 {
		tp.Banding = true
		for f := range fills {
			if f != "" && f != "#FFFFFF" {
				tp.BandFill = f
			}
		}
	}
	tp.NumericRight = numeric > 0 && right*10 >= numeric*8
	return tp
}

func looksNumeric(s string) bool {
	if s == "" {
		return false
	}
	digits := 0
	for _, r := range s {
		switch {
		case unicode.IsDigit(r):
			digits++
		case unicode.IsLetter(r) && !strings.ContainsRune("xkKmMbB", r) && r != '₵' && !(r == 'G' || r == 'H'):
			return false
		}
	}
	return digits > 0
}

func exportLogo(pk *Pkg, base, media, where string, score float64, why, exportDir string) Logo {
	data := pk.Parts[media]
	sum := sha256.Sum256(data)
	lg := Logo{Source: base, Media: media, Format: strings.TrimPrefix(strings.ToLower(path.Ext(media)), "."),
		SHA256: hex.EncodeToString(sum[:]), Placements: []string{where}, Score: score, Why: why}
	if cfg, _, err := image.DecodeConfig(bytes.NewReader(data)); err == nil {
		lg.WidthPx, lg.HeightPx = cfg.Width, cfg.Height
	}
	if exportDir != "" && len(data) > 0 {
		out := filepath.Join(exportDir, "logos", strings.TrimSuffix(base, filepath.Ext(base))+"_"+path.Base(media))
		if os.MkdirAll(filepath.Dir(out), 0o755) == nil && os.WriteFile(out, data, 0o644) == nil {
			lg.Exported = out
		}
	}
	return lg
}

// mergeLogos folds duplicate media (same bytes) into one logo.
func mergeLogos(in []Logo) []Logo {
	by := map[string]int{}
	var out []Logo
	for _, l := range in {
		if i, ok := by[l.SHA256]; ok && l.SHA256 != "" {
			out[i].Placements = dedupe(append(out[i].Placements, l.Placements...), 8)
			out[i].Score = math.Min(0.99, math.Max(out[i].Score, l.Score)+0.05)
			continue
		}
		by[l.SHA256] = len(out)
		out = append(out, l)
	}
	sort.SliceStable(out, func(i, j int) bool { return out[i].Score > out[j].Score })
	return out
}

func keysOf(m map[string]bool) []string {
	out := make([]string, 0, len(m))
	for k := range m {
		out = append(out, k)
	}
	sort.Strings(out)
	return out
}

var (
	reSentence    = regexp.MustCompile(`[^.!?\n]+[.!?]+|[^.!?\n]+$`)
	reContraction = regexp.MustCompile(`(?i)\b[a-z]+['’](s|t|re|ll|ve|d|m)\b`)
	reCurrency    = regexp.MustCompile(`GH₵|GHS|₦|KSh|£|€|\$|₹|R\d`)
	reWordYou     = regexp.MustCompile(`(?i)\b(you|your|yours)\b`)
	reWordWe      = regexp.MustCompile(`(?i)\b(we|our|ours|us)\b`)
)

// measureVoice profiles prose: sentence length, person, questions,
// contractions, currency and heading case. It measures; it does not guess.
func measureVoice(text string, headings []string) Voice {
	v := Voice{}
	questions := 0
	for _, line := range strings.Split(text, "\n") {
		for _, s := range reSentence.FindAllString(line, -1) {
			s = strings.TrimSpace(s)
			w := len(strings.Fields(s))
			if w < 2 {
				continue
			}
			v.Sentences++
			v.Words += w
			if strings.HasSuffix(s, "?") {
				questions++
			}
			if v.SampleSentence == "" && w >= 6 && w <= 16 {
				v.SampleSentence = s
			}
		}
	}
	if v.Sentences == 0 {
		return v
	}
	v.AvgSentence = round(float64(v.Words)/float64(v.Sentences), 1)
	v.QuestionShare = round(float64(questions)/float64(v.Sentences), 3)
	v.Contractions = round(float64(len(reContraction.FindAllString(text, -1)))*100/float64(v.Words), 2)
	you, we := len(reWordYou.FindAllString(text, -1)), len(reWordWe.FindAllString(text, -1))
	switch {
	case you >= 3 && you >= we:
		v.Person = "second (you)"
	case we >= 3:
		v.Person = "first plural (we)"
	default:
		v.Person = "third"
	}
	cur := counter{}
	for _, c := range reCurrency.FindAllString(text, -1) {
		cur.add(c, 1)
	}
	if r := cur.ranked(1); len(r) > 0 {
		v.Currency = strings.TrimRight(r[0].Value, "0123456789")
	}
	cases := counter{}
	for _, h := range headings {
		words := strings.Fields(h)
		if len(words) < 2 {
			continue
		}
		caps := 0
		for _, w := range words[1:] {
			if r := []rune(w); unicode.IsUpper(r[0]) {
				caps++
			}
		}
		switch {
		case h == strings.ToUpper(h):
			cases.add("upper", 1)
		case caps*10 >= (len(words)-1)*6:
			cases.add("title", 1)
		default:
			cases.add("sentence", 1)
		}
	}
	if r := cases.ranked(2); len(r) > 0 {
		v.HeadingCase = r[0].Value
		if len(r) > 1 && r[1].Share > 0.35 {
			v.HeadingCase = "mixed (" + r[0].Value + " / " + r[1].Value + ")"
		}
	}
	if v.AvgSentence <= 14 {
		v.Traits = append(v.Traits, "short declarative sentences")
	} else if v.AvgSentence >= 22 {
		v.Traits = append(v.Traits, "long, formal sentences")
	}
	if v.QuestionShare >= 0.06 {
		v.Traits = append(v.Traits, "asks the reader direct questions")
	}
	if strings.HasPrefix(v.Person, "second") {
		v.Traits = append(v.Traits, "speaks to the reader as \"you\"")
	}
	if v.Contractions >= 0.8 {
		v.Traits = append(v.Traits, "conversational contractions")
	}
	if v.HeadingCase == "sentence" {
		v.Traits = append(v.Traits, "sentence-case headings")
	}
	return v
}
