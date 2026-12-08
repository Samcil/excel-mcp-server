package docx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"image"
	_ "image/jpeg"
	_ "image/png"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strings"

	"office-mcp/internal/brand"
)

// KPICard is one metric column inside a "kpi_strip" block.
type KPICard struct {
	Label string `json:"label"`
	Value string `json:"value"`
	Delta string `json:"delta,omitempty"`
}

// WriteBlock describes a block to create or append to a .docx document.
type WriteBlock struct {
	Kind        string     `json:"kind"`                  // heading, kicker, paragraph, bullet, quote, callout, kpi_strip, two_col, ledger, table, image, chart, page_break
	Level       int        `json:"level,omitempty"`       // 1..3 for heading (default 1)
	Kicker      string     `json:"kicker,omitempty"`      // eyebrow label for callout, two_col left, or ledger owner
	Title       string     `json:"title,omitempty"`       // title for ledger shop
	Quote       string     `json:"quote,omitempty"`       // pull quote for ledger
	Text        string     `json:"text,omitempty"`        // main text or image/chart caption
	RightKicker string     `json:"rightKicker,omitempty"` // right column label for two_col
	RightText   string     `json:"rightText,omitempty"`   // right column body for two_col
	Cards       []KPICard  `json:"cards,omitempty"`       // metrics for kpi_strip
	Rows        [][]string `json:"rows,omitempty"`        // rows for table or 3-col [Before, Turning, Now] for ledger
	ImagePath   string     `json:"imagePath,omitempty"`   // PNG/JPEG path for image block
	Chart       *ChartSpec `json:"chart,omitempty"`       // native editable OOXML chart for chart block
}

// ReplaceMatch records one text replacement in a .docx document.
type ReplaceMatch struct {
	Where  string `json:"where"`
	Before string `json:"before"`
	After  string `json:"after"`
}

// Create writes a publication-grade editorial .docx document atomically.
func Create(path, title string, blocks []WriteBlock) error {
	return CreateWithMeta(path, title, "", "", blocks)
}

// CreateWithMeta writes an editorial .docx using the default editorial BrandKit.
func CreateWithMeta(path, title, subtitle, meta string, blocks []WriteBlock) error {
	return CreateWithBrand(path, title, subtitle, meta, blocks, brand.Preset("editorial"))
}

// CreateWithBrand writes a publication-grade editorial .docx styled with bk's
// 3-font grammar (Display grotesque, Serif italic subtitles/quotes/captions,
// Mono kickers & metadata), embedded word/theme/theme1.xml, 10 named styles,
// dark-brand executive masthead with optional monogram badge, and pagination
// hygiene (<w:keepNext/>, <w:tblHeader/>, <w:cantSplit/>).
func CreateWithBrand(path, title, subtitle, meta string, blocks []WriteBlock, bk brand.BrandKit) error {
	bk.Normalize()
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		return err
	}

	inkHex := brand.HexBare(bk.Palette.Ink)
	mutedHex := brand.HexBare(bk.Palette.InkMuted)
	accentHex := brand.HexBare(bk.Palette.Accent)
	accentDeep := brand.HexBare(bk.Palette.AccentDeep)
	ruleHex := brand.HexBare(bk.Palette.Rule)
	fDisplay := xmlEscape(bk.Fonts.Display)
	fBody := xmlEscape(bk.Fonts.Body)
	fSerif := xmlEscape(bk.Fonts.Serif)
	fMono := xmlEscape(bk.Fonts.Mono)

	var docRels strings.Builder
	docRels.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n")
	docRels.WriteString(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` + "\n")
	docRels.WriteString(`  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` + "\n")
	docRels.WriteString(`  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>` + "\n")
	docRels.WriteString(`  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>` + "\n")
	docRels.WriteString(`  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` + "\n")

	parts := map[string][]byte{}
	nextRID := 5
	imgNum := 0
	chartNum := 0
	var chartOverrides strings.Builder
	hasPNG := false
	hasJPEG := false

	logoRelID := ""
	var logoBytes []byte
	if bk.LogoPath != "" {
		if raw, _, _, ext, err := loadImage(bk.LogoPath); err == nil && ext == "png" {
			logoBytes = raw
		}
	}
	if len(logoBytes) == 0 && bk.Monogram != "" {
		if pngDark, err := brand.RenderMonogramPNG(bk, 192, true); err == nil {
			logoBytes = pngDark
		}
	}
	if len(logoBytes) > 0 {
		imgNum++
		logoRelID = fmt.Sprintf("rId%d", nextRID)
		nextRID++
		parts["word/media/brand_logo.png"] = logoBytes
		hasPNG = true
		fmt.Fprintf(&docRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/brand_logo.png"/>`+"\n", logoRelID)
	}

	var body strings.Builder

	if strings.TrimSpace(title) != "" {
		body.WriteString(renderMastheadXML(title, subtitle, meta, logoRelID, imgNum, bk))
	}

	for _, blk := range blocks {
		if strings.EqualFold(blk.Kind, "image") && blk.ImagePath != "" {
			if raw, w, h, ext, err := loadImage(blk.ImagePath); err == nil {
				imgNum++
				rId := fmt.Sprintf("rId%d", nextRID)
				nextRID++
				mediaPath := fmt.Sprintf("word/media/image%d.%s", imgNum, ext)
				parts[mediaPath] = raw
				if ext == "jpeg" {
					hasJPEG = true
				} else {
					hasPNG = true
				}
				fmt.Fprintf(&docRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image%d.%s"/>`+"\n", rId, imgNum, ext)
				body.WriteString(renderImageXML(rId, imgNum, w, h, blk.Text, bk))
			}
			continue
		}
		if strings.EqualFold(blk.Kind, "chart") && blk.Chart != nil && len(blk.Chart.Series) > 0 {
			chartNum++
			rId := fmt.Sprintf("rId%d", nextRID)
			nextRID++
			chartPart := fmt.Sprintf("word/charts/chart%d.xml", chartNum)
			parts[chartPart] = buildWordChartXML(blk.Chart, bk)
			fmt.Fprintf(&docRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart%d.xml"/>`+"\n", rId, chartNum)
			fmt.Fprintf(&chartOverrides, "\n  <Override PartName=\"/%s\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>", chartPart)
			body.WriteString(renderChartDrawingXML(rId, chartNum, blk.Text, bk))
			continue
		}
		body.WriteString(renderBlockXMLWithBrand(blk, bk))
	}
	docRels.WriteString(`</Relationships>`)

	mediaDefaults := ""
	if hasPNG {
		mediaDefaults += "\n  <Default Extension=\"png\" ContentType=\"image/png\"/>"
	}
	if hasJPEG {
		mediaDefaults += "\n  <Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/>"
	}

	parts["[Content_Types].xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>%s
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>%s
</Types>`, mediaDefaults, chartOverrides.String()))

	parts["_rels/.rels"] = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`)

	parts["word/_rels/document.xml.rels"] = []byte(docRels.String())

	parts["word/theme/theme1.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="%s">
  <a:themeElements>
    <a:clrScheme name="%s">
      <a:dk1><a:srgbClr val="%s"/></a:dk1><a:lt1><a:srgbClr val="%s"/></a:lt1>
      <a:dk2><a:srgbClr val="%s"/></a:dk2><a:lt2><a:srgbClr val="%s"/></a:lt2>
      <a:accent1><a:srgbClr val="%s"/></a:accent1><a:accent2><a:srgbClr val="%s"/></a:accent2>
      <a:accent3><a:srgbClr val="%s"/></a:accent3><a:accent4><a:srgbClr val="%s"/></a:accent4>
      <a:accent5><a:srgbClr val="%s"/></a:accent5><a:accent6><a:srgbClr val="%s"/></a:accent6>
      <a:hlink><a:srgbClr val="%s"/></a:hlink><a:folHlink><a:srgbClr val="%s"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="%s">
      <a:majorFont><a:latin typeface="%s"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="%s"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`,
		xmlEscape(bk.Name), xmlEscape(bk.Name),
		inkHex, brand.HexBare(bk.Palette.Ground),
		accentDeep, brand.HexBare(bk.Palette.Surface),
		accentHex, brand.HexBare(bk.Palette.CrossGreen),
		brand.HexBare(bk.Palette.WarnAmber), brand.HexBare(bk.Palette.ErrRed),
		brand.HexBare(bk.Palette.AccentSoft), mutedHex,
		accentHex, accentDeep,
		xmlEscape(bk.Name), fDisplay, fBody,
	))

	parts["word/styles.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:after="140" w:line="284" w:lineRule="auto"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:cs="%s"/><w:color w:val="%s"/><w:sz w:val="21"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="0" w:after="80"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="46"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle">
    <w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="0" w:after="140"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="25"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="320" w:after="110"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="%s"/></w:pBdr></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="30"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="240" w:after="90"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="24"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="180" w:after="70"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="21"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="EyebrowKicker">
    <w:name w:val="Eyebrow Kicker"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="220" w:after="40"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="PullQuote">
    <w:name w:val="Pull Quote"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:left="420" w:right="320"/><w:spacing w:before="160" w:after="160" w:line="300" w:lineRule="auto"/><w:pBdr><w:left w:val="single" w:sz="20" w:space="12" w:color="%s"/></w:pBdr></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="25"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="FigureCaption">
    <w:name w:val="Figure Caption"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:jc w:val="center"/><w:spacing w:before="40" w:after="180"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="18"/></w:rPr>
  </w:style>
</w:styles>`,
		fBody, fBody, fBody, inkHex,
		fDisplay, fDisplay, inkHex,
		fSerif, fSerif, mutedHex,
		ruleHex, fDisplay, fDisplay, accentDeep,
		fDisplay, fDisplay, accentHex,
		fDisplay, fDisplay, mutedHex,
		fMono, fMono, accentHex,
		accentHex, fSerif, fSerif, accentDeep,
		fSerif, fSerif, mutedHex,
	))

	headerTxt := title
	if headerTxt == "" {
		headerTxt = bk.Name
	}
	headerClean := strings.ReplaceAll(headerTxt, "*", "")
	parts["word/header1.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="right"/><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="%s"/></w:pBdr></w:pPr>
    <w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t xml:space="preserve">%s  ·  </w:t></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t>%s</w:t></w:r>
  </w:p>
</w:hdr>`, ruleHex, fMono, fMono, accentHex, xmlEscape(strings.ToUpper(bk.Name)), fMono, fMono, mutedHex, xmlEscape(strings.ToUpper(headerClean))))

	footerLead := bk.Footer
	if footerLead == "" {
		footerLead = bk.Name + "  ·  CONFIDENTIAL"
	}
	parts["word/footer1.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="right"/><w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="%s"/></w:pBdr></w:pPr>
    <w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t xml:space="preserve">%s   |   Page </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t xml:space="preserve"> of </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:p>
</w:ftr>`, ruleHex, fMono, fMono, mutedHex, xmlEscape(footerLead), fMono, fMono, inkHex, fMono, fMono, mutedHex, fMono, fMono, inkHex))

	parts["docProps/core.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>%s</dc:title>
  <dc:creator>%s · office-mcp</dc:creator>
</cp:coreProperties>`, xmlEscape(headerClean), xmlEscape(bk.Name)))

	parts["word/document.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
%s    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId2"/>
      <w:footerReference w:type="default" r:id="rId3"/>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1080" w:right="1152" w:bottom="1080" w:left="1152" w:header="540" w:footer="540"/>
    </w:sectPr>
  </w:body>
</w:document>`, body.String()))

	return writeZipAtomically(path, parts)
}

func buildWordMixedRuns(text string, szHalfPt int, colHex, fDisplay, fSerif string) string {
	var out strings.Builder
	rem := text
	for len(rem) > 0 {
		start := strings.IndexByte(rem, '*')
		if start < 0 {
			fmt.Fprintf(&out, `<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="%d"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>`,
				fDisplay, fDisplay, colHex, szHalfPt, xmlEscape(rem))
			break
		}
		end := strings.IndexByte(rem[start+1:], '*')
		if end < 0 {
			fmt.Fprintf(&out, `<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="%d"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>`,
				fDisplay, fDisplay, colHex, szHalfPt, xmlEscape(rem))
			break
		}
		if start > 0 {
			fmt.Fprintf(&out, `<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="%d"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>`,
				fDisplay, fDisplay, colHex, szHalfPt, xmlEscape(rem[:start]))
		}
		serifSz := szHalfPt + 2
		fmt.Fprintf(&out, `<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="%d"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>`,
			fSerif, fSerif, colHex, serifSz, xmlEscape(rem[start+1:start+1+end]))
		rem = rem[start+1+end+1:]
	}
	return out.String()
}

func renderMastheadXML(title, subtitle, meta, logoRelID string, logoDocID int, bk brand.BrandKit) string {
	accentHex := brand.HexBare(bk.Palette.Accent)
	darkBg := brand.HexBare(bk.Palette.AccentDeep)
	if brand.HexBare(bk.Palette.DarkGround) != "" {
		darkBg = brand.HexBare(bk.Palette.DarkGround)
	}
	onDark := brand.HexBare(bk.Palette.InkOnDark)
	mutedOnDark := brand.HexBare(bk.Palette.MutedOnDark)
	accentSoft := brand.HexBare(bk.Palette.AccentSoft)
	surfaceHex := brand.HexBare(bk.Palette.Surface)
	ruleHex := brand.HexBare(bk.Palette.Rule)
	inkHex := brand.HexBare(bk.Palette.Ink)
	fDisplay := xmlEscape(bk.Fonts.Display)
	fSerif := xmlEscape(bk.Fonts.Serif)
	fMono := xmlEscape(bk.Fonts.Mono)

	// Paragraph-shaded dark executive masthead banner (zero layout <w:tbl> pollution so TableIndex=1 stays the first data table!).
	logoInline := ""
	if logoRelID != "" {
		cx := 285750 // ~22.5 pt crisp inline monogram badge
		logoInline = fmt.Sprintf(`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="114300"><wp:extent cx="%d" cy="%d"/><wp:docPr id="%d" name="Brand Monogram"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="%d" name="brand_logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`,
			cx, cx, logoDocID, logoDocID, logoRelID, cx, cx)
	}

	titleRuns := buildWordMixedRuns(title, 44, onDark, fDisplay, fSerif)
	var b strings.Builder
	fmt.Fprintf(&b, `    <w:p><w:pPr><w:keepNext/><w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:spacing w:before="0" w:after="40"/><w:ind w:left="220" w:right="220"/><w:pBdr><w:top w:val="single" w:sz="36" w:space="12" w:color="%s"/></w:pBdr></w:pPr>%s<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">  %s  ·  EXECUTIVE DOSSIER</w:t></w:r></w:p>`+"\n",
		darkBg, accentHex, logoInline, fMono, fMono, accentSoft, xmlEscape(strings.ToUpper(bk.Name)))

	afterTitle := "160"
	if strings.TrimSpace(subtitle) != "" {
		afterTitle = "60"
	}
	fmt.Fprintf(&b, `    <w:p><w:pPr><w:keepNext/><w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:spacing w:before="0" w:after="%s" w:line="264" w:lineRule="auto"/><w:ind w:left="220" w:right="220"/></w:pPr>%s</w:p>`+"\n",
		darkBg, afterTitle, titleRuns)

	if strings.TrimSpace(subtitle) != "" {
		fmt.Fprintf(&b, `    <w:p><w:pPr><w:keepNext/><w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:spacing w:before="0" w:after="180" w:line="276" w:lineRule="auto"/><w:ind w:left="220" w:right="220"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="23"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>`+"\n",
			darkBg, fSerif, fSerif, mutedOnDark, xmlEscape(subtitle))
	}

	if strings.TrimSpace(meta) != "" {
		fmt.Fprintf(&b, `    <w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:spacing w:before="0" w:after="200"/><w:ind w:left="220" w:right="220"/><w:pBdr><w:top w:val="single" w:sz="4" w:space="6" w:color="%s"/><w:bottom w:val="single" w:sz="8" w:space="8" w:color="%s"/></w:pBdr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>`+"\n",
			surfaceHex, ruleHex, ruleHex, fMono, fMono, inkHex, xmlEscape(meta))
	} else {
		b.WriteString(`    <w:p><w:pPr><w:spacing w:after="140"/></w:pPr></w:p>` + "\n")
	}
	return b.String()
}

// Append appends blocks to the end of an existing .docx body and saves atomically.
func Append(path string, blocks []WriteBlock) (int, error) {
	bk, err := brand.Discover(path)
	if err != nil {
		bk = brand.Preset("editorial")
	}
	parts, err := loadZip(path)
	if err != nil {
		return 0, err
	}
	docXML, ok := parts["word/document.xml"]
	if !ok {
		return 0, fmt.Errorf("%s is missing word/document.xml", path)
	}
	var add strings.Builder
	for _, blk := range blocks {
		add.WriteString(renderBlockXMLWithBrand(blk, bk))
	}
	s := string(docXML)
	if idx := strings.LastIndex(s, "<w:sectPr"); idx >= 0 {
		s = s[:idx] + add.String() + s[idx:]
	} else if idx := strings.LastIndex(s, "</w:body>"); idx >= 0 {
		s = s[:idx] + add.String() + s[idx:]
	} else {
		return 0, fmt.Errorf("word/document.xml has no </w:body>")
	}
	parts["word/document.xml"] = []byte(s)
	if err := writeZipAtomically(path, parts); err != nil {
		return 0, err
	}
	return len(blocks), nil
}

// ReplaceText replaces occurrences of query with replacement across word/document.xml, headers, and footers.
func ReplaceText(path, query, replacement string, useRegex, preview bool) ([]ReplaceMatch, error) {
	if query == "" {
		return nil, fmt.Errorf("query is required")
	}
	var re *regexp.Regexp
	var err error
	if useRegex {
		re, err = regexp.Compile(query)
		if err != nil {
			return nil, fmt.Errorf("invalid regex %q: %w", query, err)
		}
	}
	parts, err := loadZip(path)
	if err != nil {
		return nil, err
	}
	var matches []ReplaceMatch
	changed := false
	for name, data := range parts {
		where := ""
		switch {
		case name == "word/document.xml":
			where = "body"
		case strings.HasPrefix(name, "word/header") && strings.HasSuffix(name, ".xml"):
			where = "header"
		case strings.HasPrefix(name, "word/footer") && strings.HasSuffix(name, ".xml"):
			where = "footer"
		default:
			continue
		}
		updated, found := replaceInWordXML(data, query, replacement, re, where)
		if len(found) > 0 {
			matches = append(matches, found...)
			parts[name] = updated
			changed = true
		}
	}
	if changed && !preview {
		if err := writeZipAtomically(path, parts); err != nil {
			return nil, err
		}
	}
	return matches, nil
}

// SetTable updates cells in the 1-based tableIndex table of word/document.xml.
func SetTable(path string, tableIndex, startRow, startCol int, values [][]string) (int, error) {
	if tableIndex <= 0 {
		tableIndex = 1
	}
	parts, err := loadZip(path)
	if err != nil {
		return 0, err
	}
	docXML, ok := parts["word/document.xml"]
	if !ok {
		return 0, fmt.Errorf("%s is missing word/document.xml", path)
	}
	updated, cellsChanged, err := updateWordTableXML(docXML, tableIndex, startRow, startCol, values)
	if err != nil {
		return 0, err
	}
	parts["word/document.xml"] = updated
	if err := writeZipAtomically(path, parts); err != nil {
		return 0, err
	}
	return cellsChanged, nil
}

func renderBlockXML(blk WriteBlock) string {
	return renderBlockXMLWithBrand(blk, brand.Preset("editorial"))
}

func renderBlockXMLWithBrand(blk WriteBlock, bk brand.BrandKit) string {
	inkHex := brand.HexBare(bk.Palette.Ink)
	mutedHex := brand.HexBare(bk.Palette.InkMuted)
	paperHex := brand.HexBare(bk.Palette.InkOnDark)
	accentHex := brand.HexBare(bk.Palette.Accent)
	accentDeep := brand.HexBare(bk.Palette.AccentDeep)
	surfaceHex := brand.HexBare(bk.Palette.Surface)
	surfaceAlt := brand.HexBare(bk.Palette.SurfaceAlt)
	ruleHex := brand.HexBare(bk.Palette.Rule)
	fDisplay := xmlEscape(bk.Fonts.Display)
	fBody := xmlEscape(bk.Fonts.Body)
	fSerif := xmlEscape(bk.Fonts.Serif)
	fMono := xmlEscape(bk.Fonts.Mono)

	const bodyWidthDXA = 9936

	switch strings.ToLower(blk.Kind) {
	case "page_break":
		return `    <w:p><w:r><w:br w:type="page"/></w:r></w:p>` + "\n"
	case "kicker":
		return fmt.Sprintf(`    <w:p><w:pPr><w:pStyle w:val="EyebrowKicker"/><w:keepNext/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">●  %s</w:t></w:r></w:p>`+"\n",
			fMono, fMono, accentHex, xmlEscape(strings.ToUpper(blk.Text)))
	case "heading":
		lvl := blk.Level
		if lvl < 1 || lvl > 3 {
			lvl = 1
		}
		sz := map[int]int{1: 30, 2: 24, 3: 21}[lvl]
		col := map[int]string{1: accentDeep, 2: accentHex, 3: mutedHex}[lvl]
		runs := buildWordMixedRuns(blk.Text, sz, col, fDisplay, fSerif)
		return fmt.Sprintf(`    <w:p><w:pPr><w:pStyle w:val="Heading%d"/><w:keepNext/></w:pPr>%s</w:p>`+"\n", lvl, runs)
	case "quote":
		return fmt.Sprintf(`    <w:p><w:pPr><w:pStyle w:val="PullQuote"/><w:ind w:left="420" w:right="320"/><w:spacing w:before="160" w:after="160" w:line="300" w:lineRule="auto"/><w:pBdr><w:left w:val="single" w:sz="20" w:space="12" w:color="%s"/></w:pBdr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="25"/></w:rPr><w:t xml:space="preserve">“%s”</w:t></w:r></w:p>`+"\n",
			accentHex, fSerif, fSerif, accentDeep, xmlEscape(blk.Text))
	case "bullet":
		return fmt.Sprintf(`    <w:p><w:pPr><w:ind w:left="360" w:hanging="220"/><w:spacing w:after="95" w:line="280" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/></w:rPr><w:t xml:space="preserve">—  </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="21"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>`+"\n",
			fMono, fMono, accentHex, fBody, fBody, inkHex, xmlEscape(blk.Text))
	case "callout":
		kicker := blk.Kicker
		if kicker == "" {
			kicker = "KEY TAKEAWAY"
		}
		return fmt.Sprintf(`    <w:tbl>
      <w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders><w:top w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:left w:val="single" w:sz="28" w:color="%s"/></w:tblBorders><w:tblCellMar><w:top w:w="150" w:type="dxa"/><w:bottom w:w="150" w:type="dxa"/><w:left w:w="240" w:type="dxa"/><w:right w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPr>
      <w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="%s"/></w:tcPr>
        <w:p><w:pPr><w:spacing w:after="50"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr><w:t>%s</w:t></w:r></w:p>
        <w:p><w:pPr><w:spacing w:after="0" w:line="280" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="21"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>
      </w:tc></w:tr>
    </w:tbl>
    <w:p><w:pPr><w:spacing w:after="80"/></w:pPr></w:p>`+"\n", bodyWidthDXA, accentHex, bodyWidthDXA, surfaceHex, fMono, fMono, accentHex, xmlEscape(strings.ToUpper(kicker)), fBody, fBody, inkHex, xmlEscape(blk.Text))
	case "two_col":
		leftW := 4760
		gutterW := 416
		rightW := bodyWidthDXA - leftW - gutterW
		lk := blk.Kicker
		if lk == "" {
			lk = "01 // CONTEXT"
		}
		rk := blk.RightKicker
		if rk == "" {
			rk = "02 // IMPLICATION"
		}
		return fmt.Sprintf(`    <w:tbl>
      <w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders><w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders><w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>
      <w:tr><w:trPr><w:cantSplit/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="12" w:color="%s"/></w:tcBorders></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="80" w:after="50"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr><w:t>%s</w:t></w:r></w:p>
          <w:p><w:pPr><w:spacing w:after="0" w:line="280" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>
        </w:tc>
        <w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="12" w:color="%s"/></w:tcBorders></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="80" w:after="50"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr><w:t>%s</w:t></w:r></w:p>
          <w:p><w:pPr><w:spacing w:after="0" w:line="280" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:spacing w:after="100"/></w:pPr></w:p>`+"\n",
			bodyWidthDXA,
			leftW, accentHex, fMono, fMono, accentHex, xmlEscape(strings.ToUpper(lk)), fBody, fBody, inkHex, xmlEscape(blk.Text),
			gutterW,
			rightW, accentDeep, fMono, fMono, accentDeep, xmlEscape(strings.ToUpper(rk)), fBody, fBody, inkHex, xmlEscape(blk.RightText))
	case "ledger":
		var before, turning, now string
		if len(blk.Rows) > 0 && len(blk.Rows[0]) >= 3 {
			before, turning, now = blk.Rows[0][0], blk.Rows[0][1], blk.Rows[0][2]
		}
		colW := bodyWidthDXA / 3
		return fmt.Sprintf(`    <w:tbl>
      <w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="6" w:color="%s"/><w:bottom w:val="single" w:sz="6" w:color="%s"/><w:right w:val="single" w:sz="6" w:color="%s"/><w:left w:val="single" w:sz="36" w:color="%s"/><w:insideH w:val="single" w:sz="4" w:color="%s"/><w:insideV w:val="none"/></w:tblBorders><w:tblCellMar><w:top w:w="140" w:type="dxa"/><w:bottom w:w="140" w:type="dxa"/><w:left w:w="220" w:type="dxa"/><w:right w:w="180" w:type="dxa"/></w:tblCellMar></w:tblPr>
      <w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/><w:gridSpan w:val="3"/><w:shd w:val="clear" w:color="auto" w:fill="%s"/></w:tcPr>
        <w:p><w:pPr><w:spacing w:after="30"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="26"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">   ·   %s</w:t></w:r></w:p>
        <w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="23"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>
      </w:tc></w:tr>
      <w:tr><w:trPr><w:cantSplit/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="40"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t>01 · BEFORE</w:t></w:r></w:p><w:p><w:pPr><w:spacing w:after="0" w:line="264" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="40"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t>02 · TURNING POINT</w:t></w:r></w:p><w:p><w:pPr><w:spacing w:after="0" w:line="264" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="40"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t>03 · LIFE NOW</w:t></w:r></w:p><w:p><w:pPr><w:spacing w:after="0" w:line="264" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:spacing w:after="100"/></w:pPr></w:p>`+"\n",
			bodyWidthDXA, ruleHex, ruleHex, ruleHex, accentHex, ruleHex,
			bodyWidthDXA, surfaceHex,
			fDisplay, fDisplay, inkHex, xmlEscape(blk.Title), fMono, fMono, accentHex, xmlEscape(blk.Kicker),
			fSerif, fSerif, accentDeep, xmlEscape(blk.Quote),
			colW, fMono, fMono, accentHex, fBody, fBody, mutedHex, xmlEscape(before),
			colW, fMono, fMono, accentHex, fBody, fBody, mutedHex, xmlEscape(turning),
			bodyWidthDXA-2*colW, fMono, fMono, accentHex, fBody, fBody, inkHex, xmlEscape(now))
	case "kpi_strip":
		if len(blk.Cards) == 0 {
			return ""
		}
		n := min(len(blk.Cards), 4)
		colW := bodyWidthDXA / n
		var cells strings.Builder
		for i := 0; i < n; i++ {
			c := blk.Cards[i]
			deltaP := ""
			if c.Delta != "" {
				deltaP = fmt.Sprintf(`<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="17"/></w:rPr><w:t>%s</w:t></w:r></w:p>`, fBody, fBody, accentHex, xmlEscape(c.Delta))
			}
			rBorder := `<w:right w:val="none"/>`
			if i+1 < n {
				rBorder = fmt.Sprintf(`<w:right w:val="single" w:sz="6" w:color="%s"/>`, ruleHex)
			}
			fmt.Fprintf(&cells, `<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:tcBorders><w:top w:val="single" w:sz="18" w:color="%s"/><w:bottom w:val="single" w:sz="4" w:color="%s"/><w:left w:val="none"/>%s</w:tcBorders></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="40" w:after="30"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="15"/></w:rPr><w:t>%s</w:t></w:r></w:p>
          <w:p><w:pPr><w:spacing w:after="30"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="34"/></w:rPr><w:t>%s</w:t></w:r></w:p>%s
        </w:tc>`, colW, surfaceHex, accentHex, ruleHex, rBorder, fMono, fMono, mutedHex, xmlEscape(strings.ToUpper(c.Label)), fDisplay, fDisplay, inkHex, xmlEscape(c.Value), deltaP)
		}
		return fmt.Sprintf(`    <w:tbl>
      <w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders><w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders><w:tblCellMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/><w:left w:w="140" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tblCellMar></w:tblPr>
      <w:tr><w:trPr><w:cantSplit/></w:trPr>%s</w:tr>
    </w:tbl>
    <w:p><w:pPr><w:spacing w:after="110"/></w:pPr></w:p>`+"\n", bodyWidthDXA, cells.String())
	case "table":
		if len(blk.Rows) == 0 {
			return ""
		}
		cols := 0
		for _, r := range blk.Rows {
			cols = max(cols, len(r))
		}
		if cols == 0 {
			return ""
		}
		colWidths := make([]int, cols)
		if cols >= 3 {
			colWidths[0] = 3500
			rem := (bodyWidthDXA - 3500) / (cols - 1)
			for c := 1; c < cols; c++ {
				colWidths[c] = rem
			}
			colWidths[cols-1] = bodyWidthDXA - 3500 - rem*(cols-2)
		} else {
			for c := 0; c < cols; c++ {
				colWidths[c] = bodyWidthDXA / cols
			}
		}
		var rows strings.Builder
		for rIdx, row := range blk.Rows {
			isHeader := rIdx == 0
			isSection := !isHeader && len(row) > 0 && strings.TrimSpace(row[0]) != "" && allTrailingEmpty(row[1:])
			isTotal := !isHeader && !isSection && len(row) > 0 && isWordSummaryLabel(row[0])

			trPr := "<w:trPr><w:cantSplit/></w:trPr>"
			if isHeader {
				trPr = "<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>"
			}
			rows.WriteString("      <w:tr>" + trPr)

			if isSection && cols > 1 {
				fmt.Fprintf(&rows, `<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/><w:gridSpan w:val="%d"/><w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:tcBorders><w:top w:val="single" w:sz="6" w:color="%s"/><w:bottom w:val="single" w:sz="8" w:color="%s"/><w:left w:val="none"/><w:right w:val="none"/></w:tcBorders><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="17"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p></w:tc></w:tr>`+"\n",
					bodyWidthDXA, cols, surfaceAlt, ruleHex, accentHex, fMono, fMono, accentDeep, xmlEscape(strings.ToUpper(row[0])))
				continue
			}

			for cIdx := 0; cIdx < cols; cIdx++ {
				cell := ""
				if cIdx < len(row) {
					cell = row[cIdx]
				}
				jc := "left"
				if cIdx > 0 && (isWordNumeric(cell) || (isHeader && firstDataCellNumeric(blk.Rows, cIdx))) {
					jc = "right"
				}
				shd := ""
				borders := fmt.Sprintf(`<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/><w:bottom w:val="single" w:sz="4" w:color="%s"/></w:tcBorders>`, ruleHex)
				rPr := fmt.Sprintf(`<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="19"/></w:rPr>`, fBody, fBody, inkHex)
				if isHeader {
					shd = fmt.Sprintf(`<w:shd w:val="clear" w:color="auto" w:fill="%s"/>`, accentDeep)
					borders = fmt.Sprintf(`<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/><w:bottom w:val="single" w:sz="12" w:color="%s"/></w:tcBorders>`, accentHex)
					rPr = fmt.Sprintf(`<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="19"/></w:rPr>`, fBody, fBody, paperHex)
				} else if isTotal {
					shd = fmt.Sprintf(`<w:shd w:val="clear" w:color="auto" w:fill="%s"/>`, surfaceAlt)
					borders = fmt.Sprintf(`<w:tcBorders><w:top w:val="single" w:sz="8" w:color="%s"/><w:bottom w:val="double" w:sz="8" w:color="%s"/><w:left w:val="none"/><w:right w:val="none"/></w:tcBorders>`, inkHex, inkHex)
					rPr = fmt.Sprintf(`<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:b/><w:color w:val="%s"/><w:sz w:val="19"/></w:rPr>`, fBody, fBody, inkHex)
				} else if rIdx%2 == 0 {
					shd = fmt.Sprintf(`<w:shd w:val="clear" w:color="auto" w:fill="%s"/>`, surfaceHex)
				}
				fmt.Fprintf(&rows, `<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s%s<w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:jc w:val="%s"/><w:spacing w:before="0" w:after="0"/></w:pPr><w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p></w:tc>`,
					colWidths[cIdx], shd, borders, jc, rPr, xmlEscape(cell))
			}
			rows.WriteString("</w:tr>\n")
		}
		return fmt.Sprintf(`    <w:tbl>
      <w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders><w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders><w:tblCellMar><w:top w:w="95" w:type="dxa"/><w:bottom w:w="95" w:type="dxa"/><w:left w:w="130" w:type="dxa"/><w:right w:w="130" w:type="dxa"/></w:tblCellMar></w:tblPr>
%s    </w:tbl>
    <w:p><w:pPr><w:spacing w:after="100"/></w:pPr></w:p>`+"\n", bodyWidthDXA, rows.String())
	default:
		return fmt.Sprintf(`    <w:p><w:pPr><w:spacing w:after="140" w:line="284" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:color w:val="%s"/><w:sz w:val="21"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>`+"\n",
			fBody, fBody, inkHex, xmlEscape(blk.Text))
	}
}

func allTrailingEmpty(cells []string) bool {
	if len(cells) == 0 {
		return false
	}
	for _, c := range cells {
		if strings.TrimSpace(c) != "" {
			return false
		}
	}
	return true
}

func firstDataCellNumeric(rows [][]string, cIdx int) bool {
	for r := 1; r < len(rows); r++ {
		if cIdx < len(rows[r]) && strings.TrimSpace(rows[r][cIdx]) != "" {
			return isWordNumeric(rows[r][cIdx])
		}
	}
	return false
}

func loadImage(p string) ([]byte, int, int, string, error) {
	raw, err := os.ReadFile(p)
	if err != nil {
		return nil, 0, 0, "", err
	}
	cfg, format, err := image.DecodeConfig(bytes.NewReader(raw))
	if err != nil {
		return nil, 0, 0, "", err
	}
	ext := "png"
	if format == "jpeg" {
		ext = "jpeg"
	}
	return raw, cfg.Width, cfg.Height, ext, nil
}

func renderImageXML(rId string, imgNum, w, h int, caption string, bk brand.BrandKit) string {
	maxCx := 6200000 // ~6.5 in full column width
	cx := w * 9525
	cy := h * 9525
	if cx > maxCx && cx > 0 {
		scale := float64(maxCx) / float64(cx)
		cx = maxCx
		cy = int(float64(cy) * scale)
	}
	var b strings.Builder
	fmt.Fprintf(&b, `    <w:p><w:pPr><w:jc w:val="center"/><w:keepNext/><w:spacing w:before="120" w:after="50"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="%d" cy="%d"/><wp:docPr id="%d" name="Figure %d"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="%d" name="image%d.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`+"\n",
		cx, cy, imgNum, imgNum, imgNum, imgNum, rId, cx, cy)
	if strings.TrimSpace(caption) != "" {
		fSerif := xmlEscape(bk.Fonts.Serif)
		mutedHex := brand.HexBare(bk.Palette.InkMuted)
		fmt.Fprintf(&b, `    <w:p><w:pPr><w:pStyle w:val="FigureCaption"/><w:jc w:val="center"/><w:spacing w:before="0" w:after="160"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>`+"\n", fSerif, fSerif, mutedHex, xmlEscape(caption))
	}
	return b.String()
}

func isWordSummaryLabel(s string) bool {
	l := strings.ToLower(strings.TrimSpace(s))
	for _, bad := range []string{"%", "margin", "ratio", "multiple", "growth", "yoy", "cagr", "nrr", "retention"} {
		if strings.Contains(l, bad) {
			return false
		}
	}
	for _, kw := range []string{"total", "implied", "enterprise value", "equity value", "subtotal", "ebitda", "gross profit", "free cash flow", "expected cash"} {
		if strings.Contains(l, kw) {
			return true
		}
	}
	return false
}

func isWordNumeric(s string) bool {
	t := strings.TrimSpace(s)
	if t == "" {
		return false
	}
	digits := 0
	for _, r := range t {
		if r >= '0' && r <= '9' {
			digits++
		}
	}
	return digits > 0 && (strings.HasPrefix(t, "GH₵") || strings.HasPrefix(t, "£") || strings.HasPrefix(t, "€") ||
		t[0] == '$' || t[0] == '+' || t[0] == '-' || t[0] == '(' || (t[0] >= '0' && t[0] <= '9') ||
		strings.HasSuffix(t, "%") || strings.HasSuffix(t, "M") || strings.HasSuffix(t, "B") || strings.HasSuffix(t, "x") || strings.HasSuffix(t, "×"))
}

var (
	reWordPara  = regexp.MustCompile(`(?s)<w:p(?:\s[^>]*)?>.*?</w:p>`)
	reWordText  = regexp.MustCompile(`(?s)(<w:t(?:\s[^>]*)?>)(.*?)(</w:t>)`)
	reWordTable = regexp.MustCompile(`(?s)<w:tbl\b[^>]*>.*?</w:tbl>`)
	reWordRow   = regexp.MustCompile(`(?s)<w:tr\b[^>]*>.*?</w:tr>`)
	reWordCell  = regexp.MustCompile(`(?s)<w:tc\b[^>]*>.*?</w:tc>`)
)

func replaceInWordXML(data []byte, query, replacement string, re *regexp.Regexp, where string) ([]byte, []ReplaceMatch) {
	var matches []ReplaceMatch
	apply := func(s string) (string, bool) {
		if re != nil {
			out := re.ReplaceAllString(s, replacement)
			return out, out != s
		}
		if !strings.Contains(s, query) {
			return s, false
		}
		return strings.ReplaceAll(s, query, replacement), true
	}
	updated := reWordPara.ReplaceAllStringFunc(string(data), func(para string) string {
		subs := reWordText.FindAllStringSubmatchIndex(para, -1)
		if len(subs) == 0 {
			return para
		}
		anyRunChanged := false
		var out strings.Builder
		last := 0
		for _, loc := range subs {
			inner := xmlUnescape(para[loc[4]:loc[5]])
			if rep, ok := apply(inner); ok {
				anyRunChanged = true
				matches = append(matches, ReplaceMatch{Where: where, Before: inner, After: rep})
				out.WriteString(para[last:loc[4]])
				out.WriteString(xmlEscape(rep))
				last = loc[5]
			}
		}
		if anyRunChanged {
			out.WriteString(para[last:])
			return out.String()
		}
		if len(subs) < 2 {
			return para
		}
		var full strings.Builder
		for _, loc := range subs {
			full.WriteString(xmlUnescape(para[loc[4]:loc[5]]))
		}
		orig := full.String()
		rep, ok := apply(orig)
		if !ok {
			return para
		}
		matches = append(matches, ReplaceMatch{Where: where, Before: orig, After: rep})
		var rebuilt strings.Builder
		pos := 0
		for i, loc := range subs {
			rebuilt.WriteString(para[pos:loc[4]])
			if i == 0 {
				rebuilt.WriteString(xmlEscape(rep))
			}
			pos = loc[5]
		}
		rebuilt.WriteString(para[pos:])
		return rebuilt.String()
	})
	return []byte(updated), matches
}

func updateWordTableXML(data []byte, tableIndex, startRow, startCol int, values [][]string) ([]byte, int, error) {
	found := 0
	matched := false
	cellsChanged := 0
	updated := reWordTable.ReplaceAllStringFunc(string(data), func(tbl string) string {
		found++
		if found != tableIndex {
			return tbl
		}
		matched = true
		rIdx := 0
		return reWordRow.ReplaceAllStringFunc(tbl, func(row string) string {
			curRow := rIdx
			rIdx++
			vi := curRow - startRow
			if vi < 0 || vi >= len(values) {
				return row
			}
			cIdx := 0
			return reWordCell.ReplaceAllStringFunc(row, func(cell string) string {
				curCol := cIdx
				cIdx++
				vj := curCol - startCol
				if vj < 0 || vj >= len(values[vi]) {
					return cell
				}
				cellsChanged++
				return setWordCellText(cell, values[vi][vj])
			})
		})
	})
	if !matched {
		if found == 0 {
			return nil, 0, fmt.Errorf("document has no tables")
		}
		return nil, 0, fmt.Errorf("tableIndex %d out of range (document has %d table(s))", tableIndex, found)
	}
	return []byte(updated), cellsChanged, nil
}

func setWordCellText(cellXML, text string) string {
	locs := reWordText.FindAllStringSubmatchIndex(cellXML, -1)
	if len(locs) > 0 {
		var b strings.Builder
		pos := 0
		for i, loc := range locs {
			b.WriteString(cellXML[pos:loc[4]])
			if i == 0 {
				b.WriteString(xmlEscape(text))
			}
			pos = loc[5]
		}
		b.WriteString(cellXML[pos:])
		return b.String()
	}
	if idx := strings.Index(cellXML, "</w:p>"); idx >= 0 {
		return cellXML[:idx] + `<w:r><w:t xml:space="preserve">` + xmlEscape(text) + `</w:t></w:r>` + cellXML[idx:]
	}
	return cellXML
}

func loadZip(path string) (map[string][]byte, error) {
	raw, err := os.ReadFile(path)
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
	if err != nil {
		return nil, err
	}
	parts := make(map[string][]byte, len(zr.File))
	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			return nil, err
		}
		parts[strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")] = b
	}
	return parts, nil
}

func writeZipAtomically(dst string, parts map[string][]byte) error {
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for name, data := range parts {
		w, err := zw.Create(name)
		if err != nil {
			return err
		}
		if _, err := w.Write(data); err != nil {
			return err
		}
	}
	if err := zw.Close(); err != nil {
		return err
	}
	tmp, err := os.CreateTemp(filepath.Dir(dst), "."+strings.TrimSuffix(filepath.Base(dst), filepath.Ext(dst))+"-*"+filepath.Ext(dst))
	if err != nil {
		return err
	}
	tmpPath := tmp.Name()
	if _, err := tmp.Write(buf.Bytes()); err != nil {
		tmp.Close()
		os.Remove(tmpPath)
		return err
	}
	if err := tmp.Close(); err != nil {
		os.Remove(tmpPath)
		return err
	}
	if err := os.Rename(tmpPath, dst); err != nil {
		os.Remove(tmpPath)
		return os.WriteFile(dst, buf.Bytes(), 0o644)
	}
	return nil
}

func xmlEscape(s string) string {
	var b bytes.Buffer
	_ = xml.EscapeText(&b, []byte(s))
	return b.String()
}

func xmlUnescape(s string) string {
	var out string
	dec := xml.NewDecoder(strings.NewReader("<x>" + s + "</x>"))
	if err := dec.Decode(&out); err != nil {
		return s
	}
	return out
}
