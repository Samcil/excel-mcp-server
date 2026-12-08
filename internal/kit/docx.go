package kit

import (
	"fmt"
	"strings"
)

// The page is A4 with an offset text column: a 2 in left margin and a 1 in
// right margin give a 72-character measure, and headings, quotes, tables and
// figures hang 1.25 in into the left margin. That asymmetry is what makes a
// page look set rather than typed.
const (
	pageW, pageH           = 11906, 16838 // twips
	marL, marR, marT, marB = 2880, 1440, 1800, 1584
	hang                   = 1800 // how far display elements hang into the left margin
	textW                  = pageW - marL - marR
	fullW                  = textW + hang
)

const wNS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`

// P is a paragraph-property set; R a run-property set. Their render methods
// emit children in schema order, which Word requires.
type P struct {
	keepNext, keepLines, pageBreakBefore, contextual bool
	numID                                            int
	borders                                          string // ready-made <w:pBdr> children
	shade                                            string
	tabs                                             string
	before, after, line                              int // twips; line in 240ths when lineRule auto
	indLeft, indRight, hanging                       int
	hasInd                                           bool
	jc                                               string
	outline                                          int // 1-based; 0 = none
}

func (p P) xml() string {
	var b strings.Builder
	if p.keepNext {
		b.WriteString(`<w:keepNext/>`)
	}
	if p.keepLines {
		b.WriteString(`<w:keepLines/>`)
	}
	if p.pageBreakBefore {
		b.WriteString(`<w:pageBreakBefore/>`)
	}
	if p.numID > 0 {
		fmt.Fprintf(&b, `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="%d"/></w:numPr>`, p.numID)
	}
	if p.borders != "" {
		b.WriteString(`<w:pBdr>` + p.borders + `</w:pBdr>`)
	}
	if p.shade != "" {
		b.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="` + p.shade + `"/>`)
	}
	if p.tabs != "" {
		b.WriteString(`<w:tabs>` + p.tabs + `</w:tabs>`)
	}
	if p.before != 0 || p.after != 0 || p.line != 0 {
		b.WriteString(`<w:spacing`)
		fmt.Fprintf(&b, ` w:before="%d" w:after="%d"`, p.before, p.after)
		if p.line != 0 {
			fmt.Fprintf(&b, ` w:line="%d" w:lineRule="auto"`, p.line)
		}
		b.WriteString(`/>`)
	}
	if p.hasInd || p.indLeft != 0 || p.indRight != 0 || p.hanging != 0 {
		fmt.Fprintf(&b, `<w:ind w:left="%d" w:right="%d"`, p.indLeft, p.indRight)
		if p.hanging != 0 {
			fmt.Fprintf(&b, ` w:hanging="%d"`, p.hanging)
		}
		b.WriteString(`/>`)
	}
	if p.contextual {
		b.WriteString(`<w:contextualSpacing/>`)
	}
	if p.jc != "" {
		b.WriteString(`<w:jc w:val="` + p.jc + `"/>`)
	}
	if p.outline > 0 {
		fmt.Fprintf(&b, `<w:outlineLvl w:val="%d"/>`, p.outline-1)
	}
	if b.Len() == 0 {
		return ""
	}
	return `<w:pPr>` + b.String() + `</w:pPr>`
}

type R struct {
	font, theme        string // explicit face, or "major"/"minor"
	bold, italic, caps bool
	noBold, noItalic   bool
	color              string
	spacing            int     // twentieths of a point
	size               float64 // pt
}

func (r R) xml() string {
	var b strings.Builder
	switch {
	case r.font != "":
		f := esc(r.font)
		b.WriteString(`<w:rFonts w:ascii="` + f + `" w:hAnsi="` + f + `" w:cs="` + f + `"/>`)
	case r.theme == "major":
		b.WriteString(`<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/>`)
	case r.theme == "minor":
		b.WriteString(`<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>`)
	}
	if r.bold {
		b.WriteString(`<w:b/><w:bCs/>`)
	} else if r.noBold {
		b.WriteString(`<w:b w:val="0"/><w:bCs w:val="0"/>`)
	}
	if r.italic {
		b.WriteString(`<w:i/><w:iCs/>`)
	} else if r.noItalic {
		b.WriteString(`<w:i w:val="0"/><w:iCs w:val="0"/>`)
	}
	if r.caps {
		b.WriteString(`<w:caps/>`)
	}
	if r.color != "" {
		b.WriteString(`<w:color w:val="` + r.color + `"/>`)
	}
	if r.spacing != 0 {
		fmt.Fprintf(&b, `<w:spacing w:val="%d"/>`, r.spacing)
	}
	if r.size > 0 {
		fmt.Fprintf(&b, `<w:sz w:val="%d"/><w:szCs w:val="%d"/>`, int(r.size*2+0.5), int(r.size*2+0.5))
	}
	if b.Len() == 0 {
		return ""
	}
	return `<w:rPr>` + b.String() + `</w:rPr>`
}

func bdr(side string, eighths int, color string, space int) string {
	return fmt.Sprintf(`<w:%s w:val="single" w:sz="%d" w:space="%d" w:color="%s"/>`, side, eighths, space, color)
}

// DocStyle is one style of the Word template, exported so the audit of the
// result can be compared against what was intended.
type DocStyle struct {
	ID, Name, Kind, BasedOn, Next string
	P                             P
	R                             R
	Quick                         bool
}

// docStyles is the Word style sheet: the typographic system of the brand.
func docStyles(t Tokens) []DocStyle {
	mono := func(size float64, color string, track int) R {
		return R{font: t.Mono, size: size, caps: true, color: color, spacing: track, noBold: true, noItalic: true}
	}
	return []DocStyle{
		{ID: "Normal", Name: "Normal", Kind: "paragraph", Quick: true},
		{ID: "Title", Name: "Title", Kind: "paragraph", BasedOn: "Normal", Next: "Subtitle", Quick: true,
			P: P{keepNext: true, keepLines: true, after: 200, line: 221, indLeft: -hang, hasInd: true}, R: R{theme: "major", bold: true, color: t.Ink, spacing: -24, size: 36}},
		{ID: "Subtitle", Name: "Subtitle", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{keepNext: true, after: 320, line: 276, indLeft: -hang, hasInd: true}, R: R{font: t.Serif, italic: true, color: t.Accent, size: 17}},
		{ID: "Kicker", Name: "Kicker", Kind: "paragraph", BasedOn: "Normal", Next: "Title", Quick: true,
			P: P{keepNext: true, after: 120, line: 240, indLeft: -hang, hasInd: true}, R: mono(8, t.Accent, 16)},
		{ID: "Meta", Name: "Meta", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{after: 480, line: 264, indLeft: -hang, hasInd: true, borders: bdr("top", 6, t.Rule, 10)}, R: mono(7.5, t.Muted, 10)},
		{ID: "Heading1", Name: "heading 1", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{keepNext: true, keepLines: true, before: 520, after: 140, line: 240, indLeft: -hang, hasInd: true, outline: 1, borders: bdr("top", 6, t.Ink, 12)},
			R: R{theme: "major", bold: true, color: t.Ink, spacing: -10, size: 19}},
		{ID: "Heading2", Name: "heading 2", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{keepNext: true, keepLines: true, before: 320, after: 80, line: 252, outline: 2}, R: R{theme: "major", bold: true, color: t.Ink, size: 13}},
		{ID: "Heading3", Name: "heading 3", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{keepNext: true, before: 260, after: 60, line: 240, outline: 3}, R: mono(8, t.Accent, 14)},
		{ID: "Lead", Name: "Lead", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{after: 260, line: 324}, R: R{size: 13.5, color: t.Ink}},
		{ID: "Quote", Name: "Quote", Kind: "paragraph", BasedOn: "Normal", Next: "Attribution", Quick: true,
			P: P{keepNext: true, keepLines: true, before: 360, after: 100, line: 288, indLeft: -hang, hasInd: true}, R: R{font: t.Serif, italic: true, color: t.AccentDeep, size: 19}},
		{ID: "Attribution", Name: "Attribution", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{after: 360, line: 240, indLeft: -hang, hasInd: true}, R: mono(7.5, t.Accent, 12)},
		{ID: "Callout", Name: "Callout", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{keepLines: true, before: 240, after: 240, line: 312, shade: t.Surface,
				borders: bdr("top", 4, t.Surface, 10) + bdr("left", 24, t.Accent, 12) + bdr("bottom", 4, t.Surface, 10) + bdr("right", 4, t.Surface, 10)},
			R: R{size: 10.5, color: t.Ink}},
		{ID: "Caption", Name: "caption", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{before: 100, after: 320, line: 252, indLeft: -hang, hasInd: true}, R: R{font: t.Mono, size: 7.5, color: t.Muted}},
		{ID: "ListBullet", Name: "List Bullet", Kind: "paragraph", BasedOn: "Normal", Quick: true,
			P: P{numID: 1, after: 80, indLeft: 300, hanging: 300, contextual: true}},
		{ID: "ListNumber", Name: "List Number", Kind: "paragraph", BasedOn: "Normal", Quick: true,
			P: P{numID: 2, after: 80, indLeft: 300, hanging: 300, contextual: true}},
		{ID: "TableHead", Name: "Table Head", Kind: "paragraph", BasedOn: "Normal", Quick: true,
			P: P{before: 20, after: 20, line: 240}, R: mono(7, t.Muted, 10)},
		{ID: "TableText", Name: "Table Text", Kind: "paragraph", BasedOn: "Normal", Quick: true,
			P: P{before: 20, after: 20, line: 264}, R: R{size: 9.5, color: t.Ink}},
		{ID: "TableNumber", Name: "Table Number", Kind: "paragraph", BasedOn: "TableText", Quick: true, P: P{before: 20, after: 20, line: 264, jc: "right"}},
		{ID: "Figure", Name: "Figure", Kind: "paragraph", BasedOn: "Normal", Next: "Caption", Quick: true,
			P: P{keepNext: true, before: 240, after: 0, line: 240, indLeft: -hang, hasInd: true}},
		{ID: "CoverKicker", Name: "Cover Kicker", Kind: "paragraph", BasedOn: "Normal", Next: "CoverTitle", Quick: true,
			P: P{keepNext: true, before: 4300, after: 200, line: 240, indLeft: -hang, hasInd: true}, R: mono(8.5, t.AccentOnDark, 16)},
		{ID: "CoverTitle", Name: "Cover Title", Kind: "paragraph", BasedOn: "Normal", Next: "CoverSubtitle", Quick: true,
			P: P{keepNext: true, keepLines: true, after: 320, line: 216, indLeft: -hang, hasInd: true}, R: R{theme: "major", bold: true, color: t.OnDark, spacing: -34, size: 46}},
		{ID: "CoverSubtitle", Name: "Cover Subtitle", Kind: "paragraph", BasedOn: "Normal", Next: "CoverMeta", Quick: true,
			P: P{keepNext: true, after: 0, line: 288, indLeft: -hang, indRight: 1200, hasInd: true}, R: R{font: t.Serif, italic: true, color: t.AccentOnDark, size: 20}},
		{ID: "CoverMeta", Name: "Cover Meta", Kind: "paragraph", BasedOn: "Normal", Next: "Normal", Quick: true,
			P: P{before: 2600, after: 0, line: 300, indLeft: -hang, hasInd: true, borders: bdr("top", 6, t.Accent, 12)}, R: mono(7.5, t.AccentOnDark, 12)},
		{ID: "KPIValue", Name: "KPI Value", Kind: "paragraph", BasedOn: "Normal", Next: "KPILabel", Quick: true,
			P: P{keepNext: true, before: 100, after: 40, line: 240, borders: bdr("top", 12, t.Accent, 8)}, R: R{theme: "major", bold: true, color: t.Accent, spacing: -12, size: 20}},
		{ID: "KPILabel", Name: "KPI Label", Kind: "paragraph", BasedOn: "Normal", Next: "KPINote", Quick: true,
			P: P{keepNext: true, after: 50, line: 240}, R: mono(7, t.Ink, 10)},
		{ID: "KPINote", Name: "KPI Note", Kind: "paragraph", BasedOn: "Normal", Quick: true, P: P{after: 60, line: 264}, R: R{size: 8.5, color: t.Muted}},
		{ID: "Header", Name: "header", Kind: "paragraph", BasedOn: "Normal",
			P: P{after: 0, line: 240, indLeft: -hang, hasInd: true, tabs: fmt.Sprintf(`<w:tab w:val="right" w:pos="%d"/>`, textW)}, R: mono(7, t.Muted, 10)},
		{ID: "Footer", Name: "footer", Kind: "paragraph", BasedOn: "Normal",
			P: P{after: 0, line: 240, indLeft: -hang, hasInd: true, borders: bdr("top", 4, t.Rule, 8), tabs: fmt.Sprintf(`<w:tab w:val="right" w:pos="%d"/>`, textW)}, R: mono(7, t.Muted, 10)},
		{ID: "SerifAccent", Name: "Serif Accent", Kind: "character", R: R{font: t.Serif, italic: true, noBold: true}, Quick: true},
		{ID: "Mono", Name: "Mono", Kind: "character", R: R{font: t.Mono}, Quick: true},
		{ID: "Signal", Name: "Signal", Kind: "character", R: R{bold: true, color: t.Accent}, Quick: true},
	}
}

func stylesXML(t Tokens) string {
	var b strings.Builder
	b.WriteString(xmlHead + `<w:styles ` + wNS + `><w:docDefaults><w:rPrDefault><w:rPr>` +
		`<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>` +
		`<w:color w:val="` + t.Ink + `"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-GB" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>` +
		`<w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="170" w:line="331" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`)
	for _, s := range docStyles(t) {
		def := ""
		if s.ID == "Normal" {
			def = ` w:default="1"`
		}
		custom := ` w:customStyle="1"`
		switch s.ID {
		case "Normal", "Title", "Subtitle", "Heading1", "Heading2", "Heading3", "Quote", "Caption", "ListBullet", "ListNumber", "Header", "Footer":
			custom = ""
		}
		fmt.Fprintf(&b, `<w:style w:type="%s"%s%s w:styleId="%s"><w:name w:val="%s"/>`, s.Kind, def, custom, s.ID, esc(s.Name))
		if s.BasedOn != "" {
			b.WriteString(`<w:basedOn w:val="` + s.BasedOn + `"/>`)
		}
		if s.Next != "" {
			b.WriteString(`<w:next w:val="` + s.Next + `"/>`)
		}
		if s.Quick {
			b.WriteString(`<w:qFormat/>`)
		}
		if s.Kind == "paragraph" {
			b.WriteString(s.P.xml())
		}
		b.WriteString(s.R.xml() + `</w:style>`)
	}
	// Table styles. The ledger has no vertical rules and no fills: hairlines
	// between rows, a firm rule under the head and above the total.
	tb := func(side string, sz int, color string) string {
		return fmt.Sprintf(`<w:%s w:val="single" w:sz="%d" w:space="0" w:color="%s"/>`, side, sz, color)
	}
	none := func(side string) string { return `<w:` + side + ` w:val="nil"/>` }
	b.WriteString(`<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>` +
		`<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>`)
	b.WriteString(`<w:style w:type="table" w:customStyle="1" w:styleId="BrandLedger"><w:name w:val="` + esc(t.Name) + ` Ledger"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="59"/><w:qFormat/>` +
		`<w:tblPr><w:tblInd w:w="-` + fmt.Sprint(hang) + `" w:type="dxa"/><w:tblBorders>` + none("top") + none("left") + tb("bottom", 4, t.Rule) + none("right") + tb("insideH", 4, t.Rule) + none("insideV") + `</w:tblBorders>` +
		`<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
		`<w:tblStylePr w:type="firstRow"><w:tblPr/><w:tcPr><w:tcBorders>` + tb("bottom", 8, t.Ink) + `</w:tcBorders></w:tcPr></w:tblStylePr>` +
		`<w:tblStylePr w:type="lastRow"><w:rPr><w:b/><w:bCs/></w:rPr><w:tblPr/><w:tcPr><w:tcBorders>` + tb("top", 8, t.Ink) + `</w:tcBorders></w:tcPr></w:tblStylePr></w:style>`)
	b.WriteString(`<w:style w:type="table" w:customStyle="1" w:styleId="BrandKPI"><w:name w:val="` + esc(t.Name) + ` KPI Strip"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="59"/><w:qFormat/>` +
		`<w:tblPr><w:tblInd w:w="-` + fmt.Sprint(hang) + `" w:type="dxa"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="240" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>`)
	b.WriteString(`</w:styles>`)
	return b.String()
}

func numberingXML(t Tokens) string {
	lvl := func(i int, format, text string, left int, face string) string {
		rpr := ""
		if face != "" {
			rpr = `<w:rPr><w:rFonts w:ascii="` + esc(face) + `" w:hAnsi="` + esc(face) + `" w:hint="default"/><w:color w:val="` + t.Accent + `"/></w:rPr>`
		}
		return fmt.Sprintf(`<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="%s"/><w:lvlText w:val="%s"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="%d" w:hanging="300"/></w:pPr>%s</w:lvl>`, i, format, text, left, rpr)
	}
	return xmlHead + `<w:numbering ` + wNS + `>` +
		`<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>` + lvl(0, "bullet", "–", 300, t.Body) + lvl(1, "bullet", "·", 600, t.Body) + lvl(2, "bullet", "·", 900, t.Body) + `</w:abstractNum>` +
		`<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>` + lvl(0, "decimal", "%1.", 300, t.Mono) + lvl(1, "lowerLetter", "%2.", 600, t.Mono) + lvl(2, "lowerRoman", "%3.", 900, t.Mono) + `</w:abstractNum>` +
		`<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`
}

// inlinePic is an inline picture run. Sizes are EMU.
func inlinePic(rID string, id int, cxEmu, cyEmu int64, name string) string {
	return fmt.Sprintf(`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="%d" name="%s" descr="%s"/>`+
		`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`+
		`<pic:pic><pic:nvPicPr><pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`+
		`<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`,
		cxEmu, cyEmu, id, esc(name), esc(name), id, esc(name), rID, cxEmu, cyEmu)
}

func fld(instr, cached string) string {
	return `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ` + instr + ` </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>` + esc(cached) + `</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`
}

func para(style string, inner string) string {
	return `<w:p><w:pPr><w:pStyle w:val="` + style + `"/></w:pPr>` + inner + `</w:p>`
}

func run(text string) string {
	return `<w:r><w:t xml:space="preserve">` + esc(text) + `</w:t></w:r>`
}

// buildDocParts assembles the Word template: a cover block of fill tokens
// and one {{body}} insertion point, with the whole style sheet behind it.
func buildDocParts(t Tokens, art MarkArt, template bool) map[string][]byte {
	parts := map[string][]byte{}
	parts["word/styles.xml"] = []byte(stylesXML(t))
	parts["word/numbering.xml"] = []byte(numberingXML(t))
	parts["word/theme/theme1.xml"] = []byte(themeXML(t))
	parts["word/media/image1.png"] = art.Lockup
	parts["word/media/image2.png"] = art.Tile
	parts["word/media/image3.png"] = art.LockupReversed // for dark covers; see Fill's "cover" option
	aspect := float64(art.LockupW) / float64(max(art.LockupH, 1))

	parts["word/settings.xml"] = []byte(xmlHead + `<w:settings ` + wNS + `><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>` +
		`<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`)

	// Font table: the Office faces, plus the brand faces with an altName so a
	// document that names the brand face still falls back the way the brand's
	// own stack says it should.
	var ft strings.Builder
	ft.WriteString(xmlHead + `<w:fonts ` + wNS + `>`)
	seen := map[string]bool{}
	addFont := func(name, alt, family, pitch string) {
		if name == "" || seen[name] {
			return
		}
		seen[name] = true
		ft.WriteString(`<w:font w:name="` + esc(name) + `">`)
		if alt != "" && alt != name {
			ft.WriteString(`<w:altName w:val="` + esc(alt) + `"/>`)
		}
		ft.WriteString(`<w:charset w:val="00"/><w:family w:val="` + family + `"/><w:pitch w:val="` + pitch + `"/></w:font>`)
	}
	for _, role := range []string{"display", "body", "serif", "mono"} {
		fc := t.Spec.Font(role)
		family, pitch := "swiss", "variable"
		switch role {
		case "serif":
			family = "roman"
		case "mono":
			family, pitch = "modern", "fixed"
		}
		addFont(fc.Office, "", family, pitch)
		addFont(fc.Brand, fc.Office, family, pitch)
	}
	ft.WriteString(`</w:fonts>`)
	parts["word/fontTable.xml"] = []byte(ft.String())

	// Header: the mark and the name on the left, the document title on the right.
	tile := inlinePic("rId1", 1, emu(0.15), emu(0.15), t.Name+" mark")
	head := `<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>` + tile + run("  "+t.Name) + `<w:r><w:tab/></w:r>` + fld("TITLE", "{{title}}") + `</w:p>`
	parts["word/header1.xml"] = []byte(xmlHead + `<w:hdr ` + wNS + `>` + head + `</w:hdr>`)
	parts["word/_rels/header1.xml.rels"] = rels([3]string{"rId1", relOD + "image", "media/image2.png"})
	// First-page header: the full lockup, nothing else.
	lock := inlinePic("rId1", 2, emu(0.3*aspect), emu(0.3), t.Name+" logo")
	parts["word/header2.xml"] = []byte(xmlHead + `<w:hdr ` + wNS + `><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>` + lock + `</w:p></w:hdr>`)
	parts["word/_rels/header2.xml.rels"] = rels([3]string{"rId1", relOD + "image", "media/image1.png"})
	foot := `<w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>` + run(t.Footer) + `<w:r><w:tab/></w:r>` + fld("PAGE", "1") + run(" / ") + fld("NUMPAGES", "1") + `</w:p>`
	parts["word/footer1.xml"] = []byte(xmlHead + `<w:ftr ` + wNS + `>` + foot + `</w:ftr>`)
	parts["word/footer2.xml"] = []byte(xmlHead + `<w:ftr ` + wNS + `><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>` + run(t.Footer) + `</w:p></w:ftr>`)

	body := para("Kicker", run("{{kicker}}")) + para("Title", run("{{title}}")) + para("Subtitle", run("{{subtitle}}")) +
		para("Meta", run("{{date}}  ·  {{author}}  ·  {{status}}")) + para("Normal", run("{{body}}"))
	sect := fmt.Sprintf(`<w:sectPr><w:headerReference w:type="default" r:id="rId6"/><w:headerReference w:type="first" r:id="rId7"/><w:footerReference w:type="default" r:id="rId8"/><w:footerReference w:type="first" r:id="rId9"/>`+
		`<w:pgSz w:w="%d" w:h="%d"/><w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" w:header="760" w:footer="700" w:gutter="0"/><w:cols w:space="720"/><w:titlePg/></w:sectPr>`,
		pageW, pageH, marT, marR, marB, marL)
	parts["word/document.xml"] = []byte(xmlHead + `<w:document ` + wNS + `><w:body>` + body + sect + `</w:body></w:document>`)
	parts["word/_rels/document.xml.rels"] = rels(
		[3]string{"rId1", relOD + "styles", "styles.xml"}, [3]string{"rId2", relOD + "settings", "settings.xml"},
		[3]string{"rId3", relOD + "numbering", "numbering.xml"}, [3]string{"rId4", relOD + "theme", "theme/theme1.xml"},
		[3]string{"rId5", relOD + "fontTable", "fontTable.xml"}, [3]string{"rId6", relOD + "header", "header1.xml"},
		[3]string{"rId7", relOD + "header", "header2.xml"}, [3]string{"rId8", relOD + "footer", "footer1.xml"}, [3]string{"rId9", relOD + "footer", "footer2.xml"})
	parts["_rels/.rels"] = rels([3]string{"rId1", relOD + "officeDocument", "word/document.xml"},
		[3]string{"rId2", "package/2006/relationships/metadata/core-properties", "docProps/core.xml"}, [3]string{"rId3", relOD + "extended-properties", "docProps/app.xml"})
	parts["docProps/core.xml"] = []byte(coreProps("{{title}}", t.Name))
	parts["docProps/app.xml"] = []byte(xmlHead + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>office-mcp brand kit</Application><Company>` + esc(t.Name) + `</Company></Properties>`)

	main := "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
	if template {
		main = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
	}
	w := "application/vnd.openxmlformats-officedocument.wordprocessingml."
	parts["[Content_Types].xml"] = []byte(xmlHead + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>` +
		`<Override PartName="/word/document.xml" ContentType="` + main + `"/><Override PartName="/word/styles.xml" ContentType="` + w + `styles+xml"/>` +
		`<Override PartName="/word/settings.xml" ContentType="` + w + `settings+xml"/><Override PartName="/word/numbering.xml" ContentType="` + w + `numbering+xml"/>` +
		`<Override PartName="/word/fontTable.xml" ContentType="` + w + `fontTable+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` +
		`<Override PartName="/word/header1.xml" ContentType="` + w + `header+xml"/><Override PartName="/word/header2.xml" ContentType="` + w + `header+xml"/>` +
		`<Override PartName="/word/footer1.xml" ContentType="` + w + `footer+xml"/><Override PartName="/word/footer2.xml" ContentType="` + w + `footer+xml"/>` +
		`<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`)
	return parts
}
