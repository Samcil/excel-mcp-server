// Package pptxtest builds a small, valid .pptx for tests. There is no Go
// PowerPoint writer among the dependencies, so the package parts are written
// directly. PowerPoint itself opens the result (the pptcom tests check that),
// so it doubles as a fixture for the COM backend.
//
// The deck has five slides:
//
//  1. "Quarterly Review" (Title Slide layout), subtitle "March 2025"; one
//     legacy comment by Ann Reviewer.
//  2. "Performance" (Title and Content; title position inherited from the
//     layout): two bullet levels, a hyperlink, a 3x3 table with a merged cell,
//     speaker notes, and a modern threaded comment with a reply.
//  3. "Appendix" (Section Header layout), hidden.
//  4. "Allocation" (Title Only): a clustered column chart, a PNG picture with
//     alt text, and a group holding a text box with the word "needle".
//  5. Blank layout, no shapes.
//
// Sections: "Main" (slides 1-2) and "Back matter" (slides 3-5).
package pptxtest

import (
	"archive/zip"
	"bytes"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"os"
	"strings"
)

// Build returns the fixture deck's bytes.
func Build() []byte {
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, p := range parts() {
		w, err := zw.Create(p.name)
		if err != nil {
			panic(err)
		}
		if _, err := w.Write(p.data); err != nil {
			panic(err)
		}
	}
	if err := zw.Close(); err != nil {
		panic(err)
	}
	return buf.Bytes()
}

// Write saves the fixture deck to path.
func Write(path string) error { return os.WriteFile(path, Build(), 0o644) }

// PNG is the fixture picture: a 4x4 red square.
func PNG() []byte {
	img := image.NewRGBA(image.Rect(0, 0, 4, 4))
	for y := 0; y < 4; y++ {
		for x := 0; x < 4; x++ {
			img.Set(x, y, color.RGBA{R: 255, A: 255})
		}
	}
	var b bytes.Buffer
	_ = png.Encode(&b, img)
	return b.Bytes()
}

type part struct {
	name string
	data []byte
}

const (
	nsA   = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`
	nsR   = `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
	nsP   = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`
	nsAll = nsA + " " + nsR + " " + nsP
	decl  = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"

	relBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
	ctBase  = "application/vnd.openxmlformats-officedocument.presentationml."
)

func x(s string) []byte { return []byte(decl + s) }

func rels(rs ...string) []byte {
	return x(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
		strings.Join(rs, "") + `</Relationships>`)
}

func rl(id, typ, target string) string {
	if !strings.HasPrefix(typ, "http") {
		typ = relBase + typ
	}
	mode := ""
	if strings.HasPrefix(target, "http") {
		mode = ` TargetMode="External"`
	}
	return fmt.Sprintf(`<Relationship Id="%s" Type="%s" Target="%s"%s/>`, id, typ, target, mode)
}

func xfrm(x, y, cx, cy int) string {
	return fmt.Sprintf(`<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>`, x, y, cx, cy)
}

const grpHeader = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>`

func para(text string) string {
	return `<a:p><a:r><a:rPr lang="en-GB" dirty="0"/><a:t>` + text + `</a:t></a:r></a:p>`
}

func body(paras ...string) string {
	return `<p:txBody><a:bodyPr/><a:lstStyle/>` + strings.Join(paras, "") + `</p:txBody>`
}

// placeholder is a p:sp placeholder; pos "" inherits the layout's position.
func placeholder(id int, name, phType, idx, pos string, paras ...string) string {
	ph := `<p:ph`
	if phType != "" {
		ph += ` type="` + phType + `"`
	}
	if idx != "" {
		ph += ` idx="` + idx + `"`
	}
	ph += `/>`
	if len(paras) == 0 {
		paras = []string{`<a:p><a:endParaRPr lang="en-GB"/></a:p>`}
	}
	return fmt.Sprintf(`<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>%s</p:nvPr></p:nvSpPr><p:spPr>%s</p:spPr>%s</p:sp>`,
		id, name, ph, pos, body(paras...))
}

func textBox(id int, name, pos string, paras ...string) string {
	return fmt.Sprintf(`<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>`,
		id, name, pos, strings.Join(paras, ""))
}

func slideXML(attrs, shapes string) []byte {
	return x(`<p:sld ` + nsAll + attrs + `><p:cSld><p:spTree>` + grpHeader + shapes +
		`</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`)
}

func layoutXML(typ, name, shapes string) []byte {
	return x(`<p:sldLayout ` + nsAll + ` type="` + typ + `" preserve="1"><p:cSld name="` + name + `"><p:spTree>` +
		grpHeader + shapes + `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`)
}

const clrMap = `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>`

// Slide geometry, EMU: 16:9 at 13.333 x 7.5 in.
const (
	slideW = 12192000
	slideH = 6858000
)

var (
	posTitle    = xfrm(838200, 365125, 10515600, 1325563)
	posBody     = xfrm(838200, 1825625, 10515600, 4351338)
	posCtrTitle = xfrm(1524000, 1122363, 9144000, 2387600)
	posSubTitle = xfrm(1524000, 3602038, 9144000, 1655762)
)

func parts() []part {
	theme := themeXML()
	ps := []part{
		{"[Content_Types].xml", contentTypes()},
		{"_rels/.rels", rels(
			rl("rId1", "officeDocument", "ppt/presentation.xml"),
			rl("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"),
			rl("rId3", "extended-properties", "docProps/app.xml"),
		)},
		{"docProps/core.xml", x(`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
			`<dc:title>Fixture Deck</dc:title><dc:creator>Test Author</dc:creator><cp:lastModifiedBy>Test Editor</cp:lastModifiedBy><cp:revision>3</cp:revision>` +
			`<dcterms:created xsi:type="dcterms:W3CDTF">2025-01-02T03:04:05Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2025-03-31T12:00:00Z</dcterms:modified></cp:coreProperties>`)},
		{"docProps/app.xml", x(`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office PowerPoint</Application><Company>Example Ltd</Company><Slides>5</Slides></Properties>`)},
		{"ppt/presentation.xml", presentationXML()},
		{"ppt/_rels/presentation.xml.rels", rels(
			rl("rId1", "slideMaster", "slideMasters/slideMaster1.xml"),
			rl("rId2", "notesMaster", "notesMasters/notesMaster1.xml"),
			rl("rId3", "theme", "theme/theme1.xml"),
			rl("rId4", "commentAuthors", "commentAuthors.xml"),
			rl("rId5", "http://schemas.microsoft.com/office/2018/10/relationships/authors", "authors.xml"),
			rl("rId6", "presProps", "presProps.xml"),
			rl("rId7", "viewProps", "viewProps.xml"),
			rl("rId8", "tableStyles", "tableStyles.xml"),
			rl("rId11", "slide", "slides/slide1.xml"),
			rl("rId12", "slide", "slides/slide2.xml"),
			rl("rId13", "slide", "slides/slide3.xml"),
			rl("rId14", "slide", "slides/slide4.xml"),
			rl("rId15", "slide", "slides/slide5.xml"),
		)},
		{"ppt/presProps.xml", x(`<p:presentationPr ` + nsAll + `/>`)},
		{"ppt/viewProps.xml", x(`<p:viewPr ` + nsAll + `><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`)},
		{"ppt/tableStyles.xml", x(`<a:tblStyleLst ` + nsA + ` def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`)},
		{"ppt/theme/theme1.xml", theme},
		{"ppt/theme/theme2.xml", theme},
		{"ppt/slideMasters/slideMaster1.xml", masterXML()},
		{"ppt/slideMasters/_rels/slideMaster1.xml.rels", rels(
			rl("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
			rl("rId2", "slideLayout", "../slideLayouts/slideLayout2.xml"),
			rl("rId3", "slideLayout", "../slideLayouts/slideLayout3.xml"),
			rl("rId4", "slideLayout", "../slideLayouts/slideLayout4.xml"),
			rl("rId5", "slideLayout", "../slideLayouts/slideLayout5.xml"),
			rl("rId6", "theme", "../theme/theme1.xml"),
		)},
		{"ppt/slideLayouts/slideLayout1.xml", layoutXML("title", "Title Slide",
			placeholder(2, "Title 1", "ctrTitle", "", posCtrTitle)+placeholder(3, "Subtitle 2", "subTitle", "1", posSubTitle))},
		{"ppt/slideLayouts/slideLayout2.xml", layoutXML("obj", "Title and Content",
			placeholder(2, "Title 1", "title", "", posTitle)+placeholder(3, "Content Placeholder 2", "", "1", posBody))},
		{"ppt/slideLayouts/slideLayout3.xml", layoutXML("secHead", "Section Header",
			placeholder(2, "Title 1", "title", "", xfrm(831850, 1709738, 10515600, 2852737)))},
		{"ppt/slideLayouts/slideLayout4.xml", layoutXML("titleOnly", "Title Only",
			placeholder(2, "Title 1", "title", "", posTitle))},
		{"ppt/slideLayouts/slideLayout5.xml", layoutXML("blank", "Blank", "")},
		{"ppt/notesMasters/notesMaster1.xml", x(`<p:notesMaster ` + nsAll + `><p:cSld><p:spTree>` + grpHeader +
			placeholder(2, "Notes Placeholder 1", "body", "1", xfrm(685800, 4400550, 5486400, 3600450)) +
			`</p:spTree></p:cSld>` + clrMap + `</p:notesMaster>`)},
		{"ppt/notesMasters/_rels/notesMaster1.xml.rels", rels(rl("rId1", "theme", "../theme/theme2.xml"))},
		{"ppt/commentAuthors.xml", x(`<p:cmAuthorLst ` + nsAll + `><p:cmAuthor id="0" name="Ann Reviewer" initials="AR" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`)},
		{"ppt/authors.xml", x(`<p188:authorLst ` + nsA + ` ` + nsR + ` xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main">` +
			`<p188:author id="{11111111-1111-4111-8111-111111111111}" name="Bob Modern" initials="BM" userId="Bob Modern" providerId="None"/>` +
			`<p188:author id="{22222222-2222-4222-8222-222222222222}" name="Cara Reply" initials="CR" userId="Cara Reply" providerId="None"/>` +
			`</p188:authorLst>`)},
	}
	for l := 1; l <= 5; l++ {
		ps = append(ps, part{fmt.Sprintf("ppt/slideLayouts/_rels/slideLayout%d.xml.rels", l),
			rels(rl("rId1", "slideMaster", "../slideMasters/slideMaster1.xml"))})
	}
	ps = append(ps, slides()...)
	return ps
}

func slides() []part {
	slide1 := slideXML("",
		placeholder(2, "Title 1", "ctrTitle", "", "", para("Quarterly Review"))+
			placeholder(3, "Subtitle 2", "subTitle", "1", "", para("March 2025")))

	cell := func(text string, attrs string) string {
		return `<a:tc` + attrs + `><a:txBody><a:bodyPr/><a:lstStyle/>` + para(text) + `</a:txBody><a:tcPr/></a:tc>`
	}
	row := func(cells ...string) string { return `<a:tr h="370840">` + strings.Join(cells, "") + `</a:tr>` }
	table := `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table 3"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
		`<p:xfrm><a:off x="838200" y="4200000"/><a:ext cx="6000000" cy="1112520"/></p:xfrm>` +
		`<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/>` +
		`<a:tblGrid><a:gridCol w="2000000"/><a:gridCol w="2000000"/><a:gridCol w="2000000"/></a:tblGrid>` +
		row(cell("Fund", ""), cell("Q1", ""), cell("Q2", "")) +
		row(cell("Growth", ""), cell("1.2%", ""), cell("3.4%", "")) +
		row(cell("Income", ""), cell("0.5% both quarters", ` gridSpan="2"`), cell("", ` hMerge="1"`)) +
		`</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
	bullets := `<a:p><a:r><a:rPr lang="en-GB"/><a:t>Returns rose</a:t></a:r></a:p>` +
		`<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-GB"><a:hlinkClick r:id="rId4"/></a:rPr><a:t>Equities</a:t></a:r><a:r><a:rPr lang="en-GB"/><a:t> led the gains</a:t></a:r></a:p>`
	slide2 := slideXML("",
		placeholder(2, "Title 1", "title", "", "", para("Performance"))+
			placeholder(3, "Content Placeholder 2", "", "1", xfrm(838200, 1825625, 10515600, 2000000), bullets)+
			table)

	slide3 := slideXML(` show="0"`, placeholder(2, "Title 1", "title", "", "", para("Appendix")))

	chartFrame := `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Chart 2"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
		`<p:xfrm><a:off x="838200" y="1825625"/><a:ext cx="6000000" cy="4000000"/></p:xfrm>` +
		`<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame>`
	picture := `<p:pic><p:nvPicPr><p:cNvPr id="4" name="Picture 3" descr="Company logo"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
		`<p:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
		`<p:spPr>` + xfrm(7200000, 1825625, 914400, 914400) + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
	group := `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group 4"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
		`<p:grpSpPr><a:xfrm><a:off x="7200000" y="3000000"/><a:ext cx="3000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="3000000" cy="1000000"/></a:xfrm></p:grpSpPr>` +
		textBox(6, "TextBox 5", xfrm(0, 0, 3000000, 500000), para("Source: internal needle data")) +
		`</p:grpSp>`
	slide4 := slideXML("", placeholder(2, "Title 1", "title", "", "", para("Allocation"))+chartFrame+picture+group)

	slide5 := slideXML("", "")

	notes := x(`<p:notes ` + nsAll + `><p:cSld><p:spTree>` + grpHeader +
		`<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>` +
		placeholder(3, "Notes Placeholder 2", "body", "1", "", para("Mention the benchmark change."), para("Then take questions.")) +
		`</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`)

	modern := x(`<p188:cmLst ` + nsA + ` ` + nsR + ` xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main">` +
		`<p188:cm id="{33333333-3333-4333-8333-333333333333}" authorId="{11111111-1111-4111-8111-111111111111}" created="2025-03-02T09:00:00.000">` +
		`<pc:sldMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="0" sldId="257"/></pc:sldMkLst>` +
		`<p188:replyLst><p188:reply id="{44444444-4444-4444-8444-444444444444}" authorId="{22222222-2222-4222-8222-222222222222}" created="2025-03-03T10:00:00.000">` +
		`<p188:txBody><a:bodyPr/><a:lstStyle/>` + para("Agreed, will fix") + `</p188:txBody></p188:reply></p188:replyLst>` +
		`<p188:txBody><a:bodyPr/><a:lstStyle/>` + para("Is the Q2 figure final?") + `</p188:txBody></p188:cm></p188:cmLst>`)

	legacy := x(`<p:cmLst ` + nsAll + `><p:cm authorId="0" dt="2025-03-01T10:00:00.000" idx="1"><p:pos x="10" y="10"/><p:text>Check the date</p:text></p:cm></p:cmLst>`)

	return []part{
		{"ppt/slides/slide1.xml", slide1},
		{"ppt/slides/_rels/slide1.xml.rels", rels(
			rl("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
			rl("rId2", "comments", "../comments/comment1.xml"))},
		{"ppt/comments/comment1.xml", legacy},
		{"ppt/slides/slide2.xml", slide2},
		{"ppt/slides/_rels/slide2.xml.rels", rels(
			rl("rId1", "slideLayout", "../slideLayouts/slideLayout2.xml"),
			rl("rId2", "notesSlide", "../notesSlides/notesSlide1.xml"),
			rl("rId3", "http://schemas.microsoft.com/office/2018/10/relationships/comments", "../comments/modernComment_101_ABCDEF01.xml"),
			rl("rId4", "hyperlink", "https://example.com/report"))},
		{"ppt/comments/modernComment_101_ABCDEF01.xml", modern},
		{"ppt/notesSlides/notesSlide1.xml", notes},
		{"ppt/notesSlides/_rels/notesSlide1.xml.rels", rels(
			rl("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"),
			rl("rId2", "slide", "../slides/slide2.xml"))},
		{"ppt/slides/slide3.xml", slide3},
		{"ppt/slides/_rels/slide3.xml.rels", rels(rl("rId1", "slideLayout", "../slideLayouts/slideLayout3.xml"))},
		{"ppt/slides/slide4.xml", slide4},
		{"ppt/slides/_rels/slide4.xml.rels", rels(
			rl("rId1", "slideLayout", "../slideLayouts/slideLayout4.xml"),
			rl("rId2", "chart", "../charts/chart1.xml"),
			rl("rId3", "image", "../media/image1.png"))},
		{"ppt/charts/chart1.xml", chartXML()},
		{"ppt/media/image1.png", PNG()},
		{"ppt/slides/slide5.xml", slide5},
		{"ppt/slides/_rels/slide5.xml.rels", rels(rl("rId1", "slideLayout", "../slideLayouts/slideLayout5.xml"))},
	}
}

func contentTypes() []byte {
	ov := func(name, typ string) string {
		return `<Override PartName="/` + name + `" ContentType="` + typ + `"/>`
	}
	var b strings.Builder
	b.WriteString(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`)
	b.WriteString(`<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`)
	b.WriteString(`<Default Extension="xml" ContentType="application/xml"/>`)
	b.WriteString(`<Default Extension="png" ContentType="image/png"/>`)
	b.WriteString(ov("ppt/presentation.xml", ctBase+"presentation.main+xml"))
	b.WriteString(ov("ppt/presProps.xml", ctBase+"presProps+xml"))
	b.WriteString(ov("ppt/viewProps.xml", ctBase+"viewProps+xml"))
	b.WriteString(ov("ppt/tableStyles.xml", ctBase+"tableStyles+xml"))
	b.WriteString(ov("ppt/slideMasters/slideMaster1.xml", ctBase+"slideMaster+xml"))
	for i := 1; i <= 5; i++ {
		b.WriteString(ov(fmt.Sprintf("ppt/slideLayouts/slideLayout%d.xml", i), ctBase+"slideLayout+xml"))
		b.WriteString(ov(fmt.Sprintf("ppt/slides/slide%d.xml", i), ctBase+"slide+xml"))
	}
	b.WriteString(ov("ppt/notesMasters/notesMaster1.xml", ctBase+"notesMaster+xml"))
	b.WriteString(ov("ppt/notesSlides/notesSlide1.xml", ctBase+"notesSlide+xml"))
	b.WriteString(ov("ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"))
	b.WriteString(ov("ppt/theme/theme2.xml", "application/vnd.openxmlformats-officedocument.theme+xml"))
	b.WriteString(ov("ppt/commentAuthors.xml", ctBase+"commentAuthors+xml"))
	b.WriteString(ov("ppt/comments/comment1.xml", ctBase+"comments+xml"))
	b.WriteString(ov("ppt/authors.xml", "application/vnd.ms-powerpoint.authors+xml"))
	b.WriteString(ov("ppt/comments/modernComment_101_ABCDEF01.xml", "application/vnd.ms-powerpoint.comments+xml"))
	b.WriteString(ov("ppt/charts/chart1.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"))
	b.WriteString(ov("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"))
	b.WriteString(ov("docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml"))
	b.WriteString(`</Types>`)
	return x(b.String())
}

func presentationXML() []byte {
	section := func(name, guid string, ids ...int) string {
		s := `<p14:section name="` + name + `" id="` + guid + `"><p14:sldIdLst>`
		for _, id := range ids {
			s += fmt.Sprintf(`<p14:sldId id="%d"/>`, id)
		}
		return s + `</p14:sldIdLst></p14:section>`
	}
	return x(`<p:presentation ` + nsAll + ` saveSubsetFonts="1">` +
		`<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
		`<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>` +
		`<p:sldIdLst><p:sldId id="256" r:id="rId11"/><p:sldId id="257" r:id="rId12"/><p:sldId id="258" r:id="rId13"/><p:sldId id="259" r:id="rId14"/><p:sldId id="260" r:id="rId15"/></p:sldIdLst>` +
		fmt.Sprintf(`<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/>`, slideW, slideH) +
		`<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:defaultTextStyle>` +
		`<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">` +
		section("Main", "{AAAAAAAA-0000-4000-8000-000000000001}", 256, 257) +
		section("Back matter", "{AAAAAAAA-0000-4000-8000-000000000002}", 258, 259, 260) +
		`</p14:sectionLst></p:ext></p:extLst></p:presentation>`)
}

func masterXML() []byte {
	var ids strings.Builder
	for i := 1; i <= 5; i++ {
		fmt.Fprintf(&ids, `<p:sldLayoutId id="%d" r:id="rId%d"/>`, 2147483648+i, i)
	}
	return x(`<p:sldMaster ` + nsAll + `><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>` + grpHeader +
		placeholder(2, "Title Placeholder 1", "title", "", posTitle, para("Click to edit Master title style")) +
		placeholder(3, "Text Placeholder 2", "body", "1", posBody, para("Click to edit Master text styles")) +
		`</p:spTree></p:cSld>` + clrMap +
		`<p:sldLayoutIdLst>` + ids.String() + `</p:sldLayoutIdLst>` +
		`<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles>` +
		`</p:sldMaster>`)
}

func themeXML() []byte {
	clr := func(name, rgb string) string {
		return `<a:` + name + `><a:srgbClr val="` + rgb + `"/></a:` + name + `>`
	}
	fill := `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`
	line := `<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`
	effect := `<a:effectStyle><a:effectLst/></a:effectStyle>`
	font := func(tag, face string) string {
		return `<a:` + tag + `><a:latin typeface="` + face + `"/><a:ea typeface=""/><a:cs typeface=""/></a:` + tag + `>`
	}
	return x(`<a:theme ` + nsA + ` name="Office Theme"><a:themeElements>` +
		`<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>` +
		clr("dk2", "44546A") + clr("lt2", "E7E6E6") + clr("accent1", "4472C4") + clr("accent2", "ED7D31") + clr("accent3", "A5A5A5") +
		clr("accent4", "FFC000") + clr("accent5", "5B9BD5") + clr("accent6", "70AD47") + clr("hlink", "0563C1") + clr("folHlink", "954F72") +
		`</a:clrScheme><a:fontScheme name="Office">` + font("majorFont", "Calibri Light") + font("minorFont", "Calibri") + `</a:fontScheme>` +
		`<a:fmtScheme name="Office"><a:fillStyleLst>` + fill + fill + fill + `</a:fillStyleLst><a:lnStyleLst>` + line + line + line +
		`</a:lnStyleLst><a:effectStyleLst>` + effect + effect + effect + `</a:effectStyleLst><a:bgFillStyleLst>` + fill + fill + fill +
		`</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`)
}

func chartXML() []byte {
	str := func(vals ...string) string {
		s := fmt.Sprintf(`<c:strCache><c:ptCount val="%d"/>`, len(vals))
		for i, v := range vals {
			s += fmt.Sprintf(`<c:pt idx="%d"><c:v>%s</c:v></c:pt>`, i, v)
		}
		return s + `</c:strCache>`
	}
	num := func(vals ...string) string {
		s := fmt.Sprintf(`<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="%d"/>`, len(vals))
		for i, v := range vals {
			if v == "" {
				continue
			}
			s += fmt.Sprintf(`<c:pt idx="%d"><c:v>%s</c:v></c:pt>`, i, v)
		}
		return s + `</c:numCache>`
	}
	ser := func(idx int, name, col string, vals ...string) string {
		return fmt.Sprintf(`<c:ser><c:idx val="%d"/><c:order val="%d"/>`, idx, idx) +
			`<c:tx><c:strRef><c:f>Sheet1!$` + col + `$1</c:f>` + str(name) + `</c:strRef></c:tx><c:invertIfNegative val="0"/>` +
			`<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f>` + str("Equity", "Bonds", "Cash") + `</c:strRef></c:cat>` +
			`<c:val><c:numRef><c:f>Sheet1!$` + col + `$2:$` + col + `$4</c:f>` + num(vals...) + `</c:numRef></c:val></c:ser>`
	}
	return x(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ` + nsA + ` ` + nsR + `>` +
		`<c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>` + para("Asset mix") + `</c:rich></c:tx><c:overlay val="0"/></c:title>` +
		`<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>` +
		`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>` +
		ser(0, "Target", "B", "0.6", "0.30000000000000004", "0.1") + ser(1, "Actual", "C", "0.55", "", "0.12") +
		`<c:axId val="1001"/><c:axId val="1002"/></c:barChart>` +
		`<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1002"/></c:catAx>` +
		`<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1001"/></c:valAx>` +
		`</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`)
}
