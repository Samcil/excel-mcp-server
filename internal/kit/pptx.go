package kit

import (
	"archive/zip"
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"sort"
	"strings"
)

// The slide is 13.333 x 7.5 in. Everything is placed on a 12-column grid
// with 0.75 in margins and 0.2 in gutters; layouts are written in inches and
// converted to EMU at the last moment.
const (
	slideW, slideH = 13.333, 7.5
	marginX        = 0.75
	gutter         = 0.2
	colW           = (slideW - 2*marginX - 11*gutter) / 12
	footerY        = 6.86
)

func emu(in float64) int64 { return int64(in*914400 + 0.5) }

// cx is the left edge of grid column i (0-based); cw the width of n columns.
func cx(i int) float64 { return marginX + float64(i)*(colW+gutter) }
func cw(n int) float64 { return float64(n)*colW + float64(n-1)*gutter }

// ts is a text setting. Font is a role (display, body, serif, mono).
type ts struct {
	font         string
	size         float64
	bold, italic bool
	color        string
	caps         bool
	spc          int // hundredths of a point
	align        string
	lnSpc        int // percent
}

// el is one element of a layout: a placeholder (ph != "") or furniture.
type el struct {
	kind       string // ph | rect | line | dot | pic | text
	name       string
	ph         string // placeholder type
	idx        int
	x, y, w, h float64
	style      ts
	text       string // prompt for placeholders, content for text furniture
	fill       string
	lineW      float64 // pt
	img        string  // key into the image set
	anchor     string
}

type layoutDef struct {
	name, typ  string
	bg         string
	hideMaster bool
	els        []el
}

func (s ts) rpr(t Tokens, tag string) string {
	face := map[string]string{"display": t.Display, "body": t.Body, "serif": t.Serif, "mono": t.Mono}[s.font]
	if face == "" {
		face = t.Body
	}
	attrs := fmt.Sprintf(` sz="%d" b="%d" i="%d"`, int(s.size*100+0.5), b2i(s.bold), b2i(s.italic))
	if s.caps {
		attrs += ` cap="all"`
	}
	if s.spc != 0 {
		attrs += fmt.Sprintf(` spc="%d"`, s.spc)
	}
	return "<a:" + tag + attrs + `><a:solidFill><a:srgbClr val="` + s.color + `"/></a:solidFill><a:latin typeface="` + esc(face) + `"/></a:` + tag + ">"
}

func b2i(b bool) int {
	if b {
		return 1
	}
	return 0
}

func (s ts) lvl(t Tokens) string {
	algn := s.align
	if algn == "" {
		algn = "l"
	}
	ln := s.lnSpc
	if ln == 0 {
		ln = 100
	}
	return fmt.Sprintf(`<a:lvl1pPr marL="0" indent="0" algn="%s"><a:lnSpc><a:spcPct val="%d"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/>%s</a:lvl1pPr>`,
		algn, ln*1000, s.rpr(t, "defRPr"))
}

func xfrm(e el) string {
	return fmt.Sprintf(`<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>`, emu(e.x), emu(e.y), emu(e.w), emu(e.h))
}

// shapeXML renders one element. rel maps image keys to relationship ids.
func shapeXML(t Tokens, e el, id int, rel map[string]string) string {
	switch e.kind {
	case "ph":
		anchor := e.anchor
		if anchor == "" {
			anchor = "t"
		}
		phAttr := fmt.Sprintf(`type="%s"`, e.ph)
		if e.idx > 0 {
			phAttr += fmt.Sprintf(` idx="%d"`, e.idx)
		}
		var prompt string
		switch e.ph {
		case "sldNum":
			prompt = `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-GB"/><a:t>‹#›</a:t></a:fld>`
		default:
			prompt = `<a:r><a:rPr lang="en-GB"/><a:t>` + esc(e.text) + `</a:t></a:r>`
		}
		return fmt.Sprintf(`<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph %s/></p:nvPr></p:nvSpPr>`+
			`<p:spPr>%s</p:spPr><p:txBody><a:bodyPr vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="%s"><a:noAutofit/></a:bodyPr>`+
			`<a:lstStyle>%s</a:lstStyle><a:p>%s</a:p></p:txBody></p:sp>`, id, esc(e.name), phAttr, xfrm(e), anchor, e.style.lvl(t), prompt)
	case "rect", "dot":
		geom := "rect"
		if e.kind == "dot" {
			geom = "ellipse"
		}
		return fmt.Sprintf(`<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>%s<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>`+
			`<a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`, id, esc(e.name), xfrm(e), geom, e.fill)
	case "line":
		w := e.lineW
		if w == 0 {
			w = 0.75
		}
		return fmt.Sprintf(`<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="%d" name="%s"/><p:cNvCxnSpPr/><p:nvPr userDrawn="1"/></p:nvCxnSpPr><p:spPr>%s<a:prstGeom prst="line"><a:avLst/></a:prstGeom>`+
			`<a:ln w="%d" cap="flat"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`, id, esc(e.name), xfrm(e), int(w*12700), e.fill)
	case "pic":
		return fmt.Sprintf(`<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s" descr="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr userDrawn="1"/></p:nvPicPr>`+
			`<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`,
			id, esc(e.name), esc(t.Name+" logo"), rel[e.img], xfrm(e))
	case "text":
		algn := e.style.align
		if algn == "" {
			algn = "l"
		}
		return fmt.Sprintf(`<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>`+
			`<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="b"><a:noAutofit/></a:bodyPr><a:lstStyle/>`+
			`<a:p><a:pPr algn="%s"><a:lnSpc><a:spcPct val="80000"/></a:lnSpc></a:pPr><a:r>%s<a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>`,
			id, esc(e.name), xfrm(e), algn, strings.Replace(e.style.rpr(t, "rPr"), "<a:rPr", `<a:rPr lang="en-GB"`, 1), esc(e.text))
	}
	return ""
}

const pNS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`
const xmlHead = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"
const grpHead = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`

func treeXML(t Tokens, els []el, rel map[string]string) string {
	var b strings.Builder
	b.WriteString("<p:spTree>" + grpHead)
	for i, e := range els {
		b.WriteString(shapeXML(t, e, i+2, rel))
	}
	b.WriteString("</p:spTree>")
	return b.String()
}

func bgXML(hex string) string {
	if hex == "" {
		return ""
	}
	return `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="` + hex + `"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
}

// deckLayouts is the layout system. It is the art direction of the kit: an
// asymmetric grid, monospace kickers with a signal dot, heavy tight display
// type, a serif italic for the human voice, hairlines instead of boxes.
func deckLayouts(t Tokens, lockupAspect float64) []layoutDef {
	title := func(size float64, color string) ts {
		return ts{font: "display", size: size, bold: true, color: color, spc: -int(size * 2.4), lnSpc: 96}
	}
	kick := func(color string) ts { return ts{font: "mono", size: 9, color: color, caps: true, spc: 80} }
	body := func(size float64, color string) ts { return ts{font: "body", size: size, color: color, lnSpc: 132} }
	mono := func(size float64, color string) ts {
		return ts{font: "mono", size: size, color: color, caps: true, spc: 50}
	}
	serif := func(size float64, color string) ts {
		return ts{font: "serif", size: size, italic: true, color: color, lnSpc: 114}
	}

	// kicker = a signal dot plus a tracked monospace label, as on the site.
	kicker := func(y float64, color, dot string, w float64) []el {
		return []el{
			{kind: "dot", name: "Signal dot", x: marginX, y: y + 0.035, w: 0.08, h: 0.08, fill: dot},
			{kind: "ph", name: "Kicker", ph: "body", idx: 10, x: marginX + 0.18, y: y, w: w, h: 0.24, style: kick(color), text: "KICKER · SECTION LABEL"},
		}
	}
	source := el{kind: "ph", name: "Source", ph: "body", idx: 12, x: marginX, y: 6.48, w: cw(8), h: 0.22, style: ts{font: "mono", size: 7.5, color: t.Muted}, text: "Source: where the numbers come from"}
	head := func(titleW float64, size float64) []el {
		return append(kicker(0.62, t.Accent, t.AccentSoft, 8),
			el{kind: "ph", name: "Title", ph: "title", x: marginX, y: 0.98, w: titleW, h: 1.15, style: title(size, t.Ink), text: "Say the specific thing in one line"})
	}
	// Dark rooms hide the master furniture and draw their own, reversed.
	darkFoot := func(lineC, inkC string) []el {
		return []el{
			{kind: "line", name: "Footer rule", x: marginX, y: footerY, w: slideW - 2*marginX, h: 0, fill: lineC},
			{kind: "ph", name: "Footer", ph: "ftr", idx: 3, x: marginX, y: 6.96, w: 7, h: 0.24, style: mono(7.5, inkC), anchor: "ctr", text: t.Footer},
			{kind: "ph", name: "Slide number", ph: "sldNum", idx: 4, x: slideW - marginX - 1, y: 6.96, w: 1, h: 0.24, style: ts{font: "mono", size: 7.5, color: inkC, align: "r"}, anchor: "ctr"},
		}
	}
	glyph := t.Spec.Voice.Currency
	if glyph == "" {
		glyph = initials(t.Name)
	}
	watermark := func(color string) el {
		return el{kind: "text", name: "Motif watermark", x: 5.4, y: 2.2, w: slideW - marginX - 5.4, h: 4.4, text: glyph,
			style: ts{font: "display", size: 230, bold: true, color: color, spc: -1200, align: "r"}}
	}
	lockup := func(key string) el {
		return el{kind: "pic", name: "Logo lockup", img: key, x: marginX, y: 0.6, w: 0.36 * lockupAspect, h: 0.36}
	}
	ground, surf := t.Ground, t.Surface
	_ = ground

	cover := layoutDef{name: "Cover", typ: "title", bg: t.Dark, hideMaster: true}
	cover.els = append(cover.els, lockup("lockupRev"))
	cover.els = append(cover.els, kicker(2.42, t.AccentOnDark, t.AccentSoft, 7)...)
	cover.els = append(cover.els,
		el{kind: "ph", name: "Title", ph: "ctrTitle", x: marginX, y: 2.82, w: cw(8), h: 2.25, style: ts{font: "display", size: 54, bold: true, color: t.OnDark, spc: -150, lnSpc: 90}, text: "The one thing this deck says"},
		el{kind: "ph", name: "Subtitle", ph: "subTitle", idx: 1, x: marginX, y: 5.2, w: cw(7), h: 0.95, style: serif(20, t.AccentOnDark), text: "A line in the human voice, set in the serif"},
		el{kind: "line", name: "Footer rule", x: marginX, y: footerY, w: slideW - 2*marginX, h: 0, fill: t.Accent},
		el{kind: "ph", name: "Meta", ph: "body", idx: 11, x: marginX, y: 6.96, w: 9, h: 0.24, style: mono(7.5, t.AccentOnDark), anchor: "ctr", text: "DATE · AUTHOR · CONFIDENTIALITY"})

	section := layoutDef{name: "Section", typ: "secHead", bg: t.Accent, hideMaster: true}
	section.els = append(section.els, watermark(mixHex(t.Accent, "FFFFFF", 0.09)))
	section.els = append(section.els, kicker(2.95, t.AccentOnDark, t.OnDark, 7)...)
	section.els = append(section.els,
		el{kind: "ph", name: "Title", ph: "title", x: marginX, y: 3.32, w: cw(8), h: 1.75, style: ts{font: "display", size: 44, bold: true, color: t.OnDark, spc: -120, lnSpc: 92}, text: "Name the room you are entering"},
		el{kind: "ph", name: "Lead", ph: "body", idx: 11, x: marginX, y: 5.2, w: cw(7), h: 0.95, style: serif(20, t.OnDark), text: "One sentence on why it matters"})
	section.els = append(section.els, darkFoot(t.AccentSoft, t.AccentOnDark)...)

	statement := layoutDef{name: "Statement"}
	statement.els = append(statement.els, watermark(mixHex(t.Ground, t.Accent, 0.045)))
	statement.els = append(statement.els, kicker(0.62, t.Accent, t.AccentSoft, 8)...)
	statement.els = append(statement.els,
		el{kind: "ph", name: "Title", ph: "title", x: marginX, y: 1.6, w: cw(10), h: 2.85, style: ts{font: "display", size: 40, bold: true, color: t.Ink, spc: -110, lnSpc: 98}, text: "A statement large enough to stand alone on the page"},
		el{kind: "ph", name: "Lead", ph: "body", idx: 11, x: marginX, y: 4.72, w: cw(5), h: 1.6, style: body(15, t.Muted), text: "Two or three sentences that earn the claim."})

	split := layoutDef{name: "Split"}
	split.els = append(split.els, el{kind: "rect", name: "Canvas panel", x: cx(5) - 0.1, y: 0, w: slideW - (cx(5) - 0.1), h: footerY, fill: surf})
	split.els = append(split.els, kicker(0.62, t.Accent, t.AccentSoft, 4.2)...)
	split.els = append(split.els,
		el{kind: "ph", name: "Title", ph: "title", x: marginX, y: 0.98, w: cw(5) - 0.35, h: 1.95, style: title(26, t.Ink), text: "A claim, with room to breathe beside it"},
		el{kind: "ph", name: "Body", ph: "body", idx: 1, x: marginX, y: 3.1, w: cw(5) - 0.35, h: 3.2, style: body(12.5, t.Ink), text: "The argument in plain sentences."},
		el{kind: "ph", name: "Source", ph: "body", idx: 12, x: marginX, y: 6.48, w: cw(5) - 0.35, h: 0.22, style: ts{font: "mono", size: 7.5, color: t.Muted}, text: "Source"})
	split.els = append(split.els, el{kind: "ph", name: "Picture", ph: "pic", idx: 15, x: cx(5) + 0.5, y: 0.62, w: slideW - marginX - cx(5) - 0.5, h: 5.62, style: body(11, t.Muted), text: "Picture, chart or diagram"})

	chart := layoutDef{name: "Chart"}
	chart.els = append(chart.els, head(cw(8), 26)...)
	chart.els = append(chart.els,
		el{kind: "ph", name: "Chart", ph: "chart", idx: 13, x: marginX, y: 2.4, w: cw(8), h: 3.95, style: body(11, t.Muted), text: "Chart"},
		el{kind: "line", name: "Rail rule", x: cx(8) + 0.02, y: 2.4, w: 0, h: 3.95, fill: t.Rule},
		el{kind: "ph", name: "Takeaway", ph: "body", idx: 11, x: cx(8) + 0.27, y: 2.36, w: slideW - marginX - cx(8) - 0.27, h: 1.95, style: serif(17, t.AccentDeep), text: "The one thing to read off this chart"},
		el{kind: "ph", name: "Body", ph: "body", idx: 1, x: cx(8) + 0.27, y: 4.42, w: slideW - marginX - cx(8) - 0.27, h: 1.93, style: body(11, t.Muted), text: "What drives it and what to do about it."},
		source)

	kpi := layoutDef{name: "KPI Row"}
	kpi.els = append(kpi.els, head(cw(9), 26)...)
	for i := 0; i < 4; i++ {
		x, w := cx(i*3), cw(3)-0.25
		kpi.els = append(kpi.els,
			el{kind: "line", name: fmt.Sprintf("KPI %d rule", i+1), x: x, y: 2.55, w: w, h: 0, fill: t.Accent, lineW: 1.5},
			el{kind: "ph", name: fmt.Sprintf("KPI %d value", i+1), ph: "body", idx: 20 + i, x: x, y: 2.72, w: w, h: 0.82, style: ts{font: "display", size: 38, bold: true, color: t.Accent, spc: -100, lnSpc: 100}, text: "00"},
			el{kind: "ph", name: fmt.Sprintf("KPI %d label", i+1), ph: "body", idx: 30 + i, x: x, y: 3.62, w: w, h: 0.24, style: mono(8, t.Ink), text: "WHAT IT MEASURES"},
			el{kind: "ph", name: fmt.Sprintf("KPI %d note", i+1), ph: "body", idx: 40 + i, x: x, y: 3.93, w: w, h: 0.9, style: body(10.5, t.Muted), text: "Why it moved."})
	}
	kpi.els = append(kpi.els, el{kind: "ph", name: "Body", ph: "body", idx: 1, x: marginX, y: 5.2, w: cw(8), h: 1.15, style: body(12.5, t.Ink), text: "What the numbers add up to."}, source)

	table := layoutDef{name: "Table"}
	table.els = append(table.els, head(cw(9), 26)...)
	table.els = append(table.els, el{kind: "ph", name: "Table", ph: "tbl", idx: 14, x: marginX, y: 2.4, w: cw(12), h: 3.9, style: body(11, t.Muted), text: "Table"}, source)

	story := layoutDef{name: "Story", bg: t.SurfaceAlt}
	story.els = append(story.els, kicker(0.62, t.Accent, t.AccentSoft, 8)...)
	story.els = append(story.els,
		el{kind: "ph", name: "Quote", ph: "title", x: marginX, y: 1.05, w: cw(10), h: 2.2, anchor: "b", style: ts{font: "serif", size: 30, italic: true, color: t.AccentDeep, lnSpc: 112}, text: "“What the owner said, in their words.”"},
		el{kind: "ph", name: "Attribution", ph: "body", idx: 11, x: marginX, y: 3.5, w: cw(9), h: 0.24, style: mono(8, t.Accent), text: "WHO SAID IT · WHERE"})
	for i, label := range []string{"BEFORE", "TURNING POINT", "LIFE NOW"} {
		x, w := cx(i*4), cw(4)-0.3
		story.els = append(story.els,
			el{kind: "line", name: fmt.Sprintf("Column %d rule", i+1), x: x, y: 4.18, w: w, h: 0, fill: t.AccentDeep},
			el{kind: "ph", name: fmt.Sprintf("Column %d label", i+1), ph: "body", idx: 50 + i, x: x, y: 4.3, w: w, h: 0.24, style: mono(8, t.AccentDeep), text: label},
			el{kind: "ph", name: fmt.Sprintf("Column %d body", i+1), ph: "body", idx: 60 + i, x: x, y: 4.64, w: w, h: 1.7, style: body(11.5, t.Ink), text: "What happened."})
	}

	pillars := layoutDef{name: "Pillars"}
	pillars.els = append(pillars.els, head(cw(8), 26)...)
	for i := 0; i < 4; i++ {
		y := 2.42 + float64(i)*0.98
		pillars.els = append(pillars.els,
			el{kind: "line", name: fmt.Sprintf("Row %d rule", i+1), x: marginX, y: y, w: cw(12), h: 0, fill: t.Rule},
			el{kind: "ph", name: fmt.Sprintf("Row %d label", i+1), ph: "body", idx: 20 + i, x: marginX, y: y + 0.22, w: cw(2), h: 0.24, style: kick(t.Accent), text: fmt.Sprintf("0%d / LABEL", i+1)},
			el{kind: "ph", name: fmt.Sprintf("Row %d heading", i+1), ph: "body", idx: 30 + i, x: cx(2), y: y + 0.16, w: cw(4), h: 0.7, style: ts{font: "display", size: 17, bold: true, color: t.Ink, spc: -40, lnSpc: 102}, text: "A promise in five words."},
			el{kind: "ph", name: fmt.Sprintf("Row %d body", i+1), ph: "body", idx: 40 + i, x: cx(6) + 0.1, y: y + 0.18, w: slideW - marginX - cx(6) - 0.1, h: 0.72, style: body(11, t.Muted), text: "How it is kept."})
	}
	pillars.els = append(pillars.els, el{kind: "line", name: "Closing rule", x: marginX, y: 2.42 + 4*0.98, w: cw(12), h: 0, fill: t.Rule})

	canvas := layoutDef{name: "Canvas", typ: "titleOnly"}
	canvas.els = append(canvas.els, head(cw(9), 26)...)
	canvas.els = append(canvas.els, source)

	closing := layoutDef{name: "Closing", bg: t.Dark, hideMaster: true}
	closing.els = append(closing.els, watermark(mixHex(t.Dark, t.Accent, 0.22)), lockup("lockupRev"))
	closing.els = append(closing.els, kicker(2.05, t.AccentOnDark, t.AccentSoft, 8)...)
	closing.els = append(closing.els,
		el{kind: "ph", name: "Title", ph: "title", x: marginX, y: 2.45, w: cw(9), h: 2.2, style: ts{font: "display", size: 60, bold: true, color: t.OnDark, spc: -170, lnSpc: 90}, text: "The line they should remember."},
		el{kind: "ph", name: "Lead", ph: "body", idx: 11, x: marginX, y: 4.8, w: cw(7), h: 0.95, style: serif(20, t.OnDark), text: "What happens next, in one sentence."},
		el{kind: "ph", name: "Call to action", ph: "body", idx: 12, x: marginX, y: 5.95, w: cw(9), h: 0.24, style: mono(9, t.AccentOnDark), text: "THE NEXT STEP · HOW TO TAKE IT"})
	closing.els = append(closing.els, darkFoot(t.Accent, t.AccentOnDark)...)

	return []layoutDef{cover, section, statement, split, chart, kpi, table, story, pillars, canvas, closing}
}

func mixHex(a, b string, tAmt float64) string {
	ca, cb := rgba("#"+a), rgba("#"+b)
	m := func(x, y uint8) uint8 { return uint8(float64(x) + (float64(y)-float64(x))*tAmt + 0.5) }
	return fmt.Sprintf("%02X%02X%02X", m(ca.R, cb.R), m(ca.G, cb.G), m(ca.B, cb.B))
}

func rels(items ...[3]string) []byte {
	var b strings.Builder
	b.WriteString(xmlHead + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`)
	for _, it := range items {
		fmt.Fprintf(&b, `<Relationship Id="%s" Type="http://schemas.openxmlformats.org/%s" Target="%s"/>`, it[0], it[1], it[2])
	}
	b.WriteString(`</Relationships>`)
	return []byte(b.String())
}

const relOD = "officeDocument/2006/relationships/"

// BrandTableStyleID is the GUID of the table style the deck template defines.
const BrandTableStyleID = "{8A107856-5554-42FB-B03E-39F5DBC370BA}"

func tableStylesXML(t Tokens) string {
	ln := func(w int, c string) string {
		if c == "" {
			return `<a:ln><a:noFill/></a:ln>`
		}
		return fmt.Sprintf(`<a:ln w="%d" cmpd="sng"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>`, w, c)
	}
	return xmlHead + `<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="` + BrandTableStyleID + `">` +
		`<a:tblStyle styleId="` + BrandTableStyleID + `" styleName="` + esc(t.Name) + ` Ledger">` +
		`<a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"/><a:srgbClr val="` + t.Ink + `"/></a:tcTxStyle><a:tcStyle><a:tcBdr>` +
		`<a:left>` + ln(0, "") + `</a:left><a:right>` + ln(0, "") + `</a:right><a:top>` + ln(0, "") + `</a:top>` +
		`<a:bottom>` + ln(6350, t.Rule) + `</a:bottom><a:insideH>` + ln(6350, t.Rule) + `</a:insideH><a:insideV>` + ln(0, "") + `</a:insideV>` +
		`</a:tcBdr><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl>` +
		`<a:lastRow><a:tcTxStyle b="on"><a:fontRef idx="minor"/><a:srgbClr val="` + t.Ink + `"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:top>` + ln(12700, t.Ink) + `</a:top></a:tcBdr></a:tcStyle></a:lastRow>` +
		`<a:firstRow><a:tcTxStyle b="on"><a:fontRef idx="minor"/><a:srgbClr val="` + t.Muted + `"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:bottom>` + ln(12700, t.Ink) + `</a:bottom></a:tcBdr></a:tcStyle></a:firstRow>` +
		`</a:tblStyle></a:tblStyleLst>`
}

// buildDeckParts assembles the package parts of the deck template.
func buildDeckParts(t Tokens, art MarkArt, template bool) map[string][]byte {
	parts := map[string][]byte{}
	aspect := float64(art.LockupW) / float64(max(art.LockupH, 1))
	layouts := deckLayouts(t, aspect)
	images := map[string][]byte{"tile": art.Tile, "tileRev": art.TileReversed, "lockup": art.Lockup, "lockupRev": art.LockupReversed}
	imgPart := map[string]string{"tile": "image1.png", "tileRev": "image2.png", "lockup": "image3.png", "lockupRev": "image4.png"}
	for k, p := range imgPart {
		parts["ppt/media/"+p] = images[k]
	}

	// Master.
	mono := ts{font: "mono", size: 7.5, color: t.Muted, caps: true, spc: 50}
	mEls := []el{
		{kind: "line", name: "Footer rule", x: marginX, y: footerY, w: slideW - 2*marginX, h: 0, fill: t.Rule},
		{kind: "pic", name: "Logo mark", img: "tile", x: marginX, y: 6.98, w: 0.2, h: 0.2},
		{kind: "ph", name: "Title", ph: "title", x: marginX, y: 0.98, w: cw(9), h: 1.15, style: ts{font: "display", size: 26, bold: true, color: t.Ink, spc: -62, lnSpc: 96}, text: "Click to edit the title"},
		{kind: "ph", name: "Body", ph: "body", idx: 1, x: marginX, y: 2.4, w: cw(12), h: 3.95, style: ts{font: "body", size: 13, color: t.Ink, lnSpc: 132}, text: "Click to edit text"},
		{kind: "ph", name: "Date", ph: "dt", idx: 2, x: 8.1, y: 6.96, w: 3.2, h: 0.24, style: ts{font: "mono", size: 7.5, color: t.Muted, caps: true, spc: 50, align: "r"}, anchor: "ctr", text: ""},
		{kind: "ph", name: "Footer", ph: "ftr", idx: 3, x: marginX + 0.3, y: 6.96, w: 7, h: 0.24, style: mono, anchor: "ctr", text: t.Footer},
		{kind: "ph", name: "Slide number", ph: "sldNum", idx: 4, x: slideW - marginX - 1, y: 6.96, w: 1, h: 0.24, style: ts{font: "mono", size: 7.5, color: t.Muted, align: "r"}, anchor: "ctr"},
	}
	// A slide shows a footer or number only when its layout carries the
	// placeholder, so the light layouts repeat the master's.
	for i := range layouts {
		if !layouts[i].hideMaster {
			layouts[i].els = append(layouts[i].els, mEls[5], mEls[6])
		}
	}
	var layoutIDs strings.Builder
	mRels := [][3]string{}
	for i := range layouts {
		fmt.Fprintf(&layoutIDs, `<p:sldLayoutId id="%d" r:id="rId%d"/>`, 2147483649+i, i+1)
		mRels = append(mRels, [3]string{fmt.Sprintf("rId%d", i+1), relOD + "slideLayout", fmt.Sprintf("../slideLayouts/slideLayout%d.xml", i+1)})
	}
	n := len(layouts)
	mRels = append(mRels, [3]string{fmt.Sprintf("rId%d", n+1), relOD + "theme", "../theme/theme1.xml"},
		[3]string{fmt.Sprintf("rId%d", n+2), relOD + "image", "../media/image1.png"})
	lvl := func(i int, marL, indent int, bullet string, size float64) string {
		bu := "<a:buNone/>"
		if bullet != "" {
			bu = `<a:buClr><a:srgbClr val="` + t.Accent + `"/></a:buClr><a:buFont typeface="` + esc(t.Body) + `"/><a:buChar char="` + bullet + `"/>`
		}
		return fmt.Sprintf(`<a:lvl%dpPr marL="%d" indent="%d" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="132000"/></a:lnSpc><a:spcBef><a:spcPts val="%d"/></a:spcBef>%s`+
			`<a:defRPr sz="%d" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl%dpPr>`,
			i, marL, indent, 400, bu, int(size*100), i)
	}
	master := xmlHead + `<p:sldMaster ` + pNS + `><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` +
		treeXML(t, mEls, map[string]string{"tile": fmt.Sprintf("rId%d", n+2)}) + `</p:cSld>` +
		`<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
		`<p:sldLayoutIdLst>` + layoutIDs.String() + `</p:sldLayoutIdLst>` +
		`<p:txStyles><p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="96000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>` +
		`<a:defRPr sz="2600" b="1" kern="1200" spc="-62"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr></p:titleStyle>` +
		`<p:bodyStyle>` + lvl(1, 0, 0, "", 13) + lvl(2, 228600, -228600, "–", 13) + lvl(3, 457200, -228600, "·", 12) + lvl(4, 685800, -228600, "·", 11) + lvl(5, 914400, -228600, "·", 11) + `</p:bodyStyle>` +
		`<p:otherStyle><a:defPPr><a:defRPr lang="en-GB"/></a:defPPr>` + strings.ReplaceAll(strings.ReplaceAll(lvl(1, 0, 0, "", 11), `<a:spcPct val="132000"/>`, `<a:spcPct val="100000"/>`), `<a:spcPts val="400"/>`, `<a:spcPts val="0"/>`) + `</p:otherStyle></p:txStyles></p:sldMaster>`
	parts["ppt/slideMasters/slideMaster1.xml"] = []byte(master)
	parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = rels(mRels...)

	// Layouts.
	for i, l := range layouts {
		used := map[string]bool{}
		for _, e := range l.els {
			if e.kind == "pic" {
				used[e.img] = true
			}
		}
		lr := [][3]string{{"rId1", relOD + "slideMaster", "../slideMasters/slideMaster1.xml"}}
		rel := map[string]string{}
		keys := make([]string, 0, len(used))
		for k := range used {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		for j, k := range keys {
			rel[k] = fmt.Sprintf("rId%d", j+2)
			lr = append(lr, [3]string{rel[k], relOD + "image", "../media/" + imgPart[k]})
		}
		attrs := ` preserve="1" userDrawn="1"`
		if l.typ != "" {
			attrs = ` type="` + l.typ + `"` + attrs
		}
		if l.hideMaster {
			attrs += ` showMasterSp="0"`
		}
		x := xmlHead + `<p:sldLayout ` + pNS + attrs + `><p:cSld name="` + esc(l.name) + `">` + bgXML(l.bg) + treeXML(t, l.els, rel) +
			`</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
		parts[fmt.Sprintf("ppt/slideLayouts/slideLayout%d.xml", i+1)] = []byte(x)
		parts[fmt.Sprintf("ppt/slideLayouts/_rels/slideLayout%d.xml.rels", i+1)] = rels(lr...)
	}

	parts["ppt/theme/theme1.xml"] = []byte(themeXML(t))
	parts["ppt/tableStyles.xml"] = []byte(tableStylesXML(t))
	parts["ppt/presProps.xml"] = []byte(xmlHead + `<p:presentationPr ` + pNS + `/>`)
	parts["ppt/viewProps.xml"] = []byte(xmlHead + `<p:viewPr ` + pNS + `><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr snapToGrid="0"><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr><p:guideLst/></p:cSldViewPr></p:slideViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`)
	parts["ppt/presentation.xml"] = []byte(xmlHead + `<p:presentation ` + pNS + ` saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
		fmt.Sprintf(`<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/>`, emu(slideW), emu(slideH)) +
		`<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-GB"/></a:defPPr><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle></p:presentation>`)
	parts["ppt/_rels/presentation.xml.rels"] = rels(
		[3]string{"rId1", relOD + "slideMaster", "slideMasters/slideMaster1.xml"}, [3]string{"rId2", relOD + "presProps", "presProps.xml"},
		[3]string{"rId3", relOD + "viewProps", "viewProps.xml"}, [3]string{"rId4", relOD + "theme", "theme/theme1.xml"}, [3]string{"rId5", relOD + "tableStyles", "tableStyles.xml"})
	parts["_rels/.rels"] = rels([3]string{"rId1", relOD + "officeDocument", "ppt/presentation.xml"},
		[3]string{"rId2", "package/2006/relationships/metadata/core-properties", "docProps/core.xml"}, [3]string{"rId3", relOD + "extended-properties", "docProps/app.xml"})
	parts["docProps/core.xml"] = []byte(coreProps(t.Name+" deck template", t.Name))
	parts["docProps/app.xml"] = []byte(xmlHead + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>office-mcp brand kit</Application><Company>` + esc(t.Name) + `</Company></Properties>`)

	main := "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
	if template {
		main = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
	}
	var ct strings.Builder
	ct.WriteString(xmlHead + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>`)
	over := func(part, typ string) { fmt.Fprintf(&ct, `<Override PartName="/%s" ContentType="%s"/>`, part, typ) }
	over("ppt/presentation.xml", main)
	over("ppt/slideMasters/slideMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml")
	for i := range layouts {
		over(fmt.Sprintf("ppt/slideLayouts/slideLayout%d.xml", i+1), "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml")
	}
	over("ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml")
	over("ppt/tableStyles.xml", "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml")
	over("ppt/presProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml")
	over("ppt/viewProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml")
	over("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml")
	over("docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml")
	ct.WriteString(`</Types>`)
	parts["[Content_Types].xml"] = []byte(ct.String())
	return parts
}

func coreProps(title, creator string) string {
	return xmlHead + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
		`<dc:title>` + esc(title) + `</dc:title><dc:creator>` + esc(creator) + `</dc:creator></cp:coreProperties>`
}

// writeZip writes parts as an OPC package: the content-types part first,
// then relationships, then everything else in name order.
func writeZip(path string, parts map[string][]byte) error {
	names := make([]string, 0, len(parts))
	for n := range parts {
		names = append(names, n)
	}
	rank := func(n string) int {
		switch {
		case n == "[Content_Types].xml":
			return 0
		case n == "_rels/.rels":
			return 1
		}
		return 2
	}
	sort.Slice(names, func(i, j int) bool {
		if rank(names[i]) != rank(names[j]) {
			return rank(names[i]) < rank(names[j])
		}
		return names[i] < names[j]
	})
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, n := range names {
		w, err := zw.Create(n)
		if err != nil {
			return err
		}
		if _, err := w.Write(parts[n]); err != nil {
			return err
		}
	}
	if err := zw.Close(); err != nil {
		return err
	}
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		return err
	}
	return os.WriteFile(path, buf.Bytes(), 0o644)
}
