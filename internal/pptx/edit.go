package pptx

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
	"path"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"

	"office-mcp/internal/brand"
)

// KPICard is a clean typographic metric callout rendered on a slide.
type KPICard struct {
	Label string `json:"label"`
	Value string `json:"value"`
	Delta string `json:"delta,omitempty"`
}

// SlideContent describes an art-directed slide to create or append to a .pptx deck.
type SlideContent struct {
	Layout      string       `json:"layout,omitempty"`      // cover, light, tinted, dark, split, pillars, timeline, ledger, tiers, closing
	Kicker      string       `json:"kicker,omitempty"`      // uppercase monospace eyebrow tag above the title
	Title       string       `json:"title,omitempty"`       // supports *italic serif* spans inline!
	Subtitle    string       `json:"subtitle,omitempty"`    // italic serif takeaway below the title
	Watermark   string       `json:"watermark,omitempty"`   // subtle oversized background glyph (e.g. "$" or "01")
	TrustBar    string       `json:"trustBar,omitempty"`    // bottom-left cover proof line (e.g. "PREPARED FOR BOARD REVIEW — ...")
	Body        string       `json:"body,omitempty"`        // prose paragraphs
	Bullets     []string     `json:"bullets,omitempty"`     // editorial em-dash / arrow bullets
	Callout     *CalloutSpec `json:"callout,omitempty"`     // highlighted insight callout box
	Cards       []KPICard    `json:"cards,omitempty"`       // up to 4 hairline KPI metric cards
	Table       [][]string   `json:"table,omitempty"`       // publication-grade horizontal-hairline table
	Chart       *ChartSpec   `json:"chart,omitempty"`       // native editable OOXML chart (<c:chartSpace>)
	Pillars     []PillarSpec `json:"pillars,omitempty"`     // 4-row architectural ledger or 4-column timeline beats
	PillarStyle string       `json:"pillarStyle,omitempty"` // "rows" (default) or "columns"
	Ledger      *LedgerSpec  `json:"ledger,omitempty"`      // Open Ledger customer case study spread
	Receipt     *ReceiptSpec `json:"receipt,omitempty"`     // sculptural thermal paper receipt card
	Tiers       []TierSpec   `json:"tiers,omitempty"`       // 3-column architectural pricing / stages grid
	ImagePath   string       `json:"imagePath,omitempty"`   // optional PNG/JPEG path to embed cleanly
	Notes       string       `json:"notes,omitempty"`       // speaker notes
	Footer      string       `json:"footer,omitempty"`      // slide footer text
}

// ReplaceMatch records one text replacement in a presentation.
type ReplaceMatch struct {
	Slide  int    `json:"slide"`
	Where  string `json:"where"`
	Before string `json:"before"`
	After  string `json:"after"`
}

// Create writes a valid 16:9 widescreen .pptx deck with the default editorial BrandKit.
func Create(path string, slides []SlideContent) error {
	return CreateWithBrand(path, slides, brand.Preset("editorial"))
}

type layoutDef struct {
	file string
	name string
	kind string
	bg   string
	xml  []byte
}

func buildMasterLayouts(bk brand.BrandKit) []layoutDef {
	ground := brand.HexBare(bk.Palette.Ground)
	tint := brand.HexBare(bk.Palette.Surface)
	alt := brand.HexBare(bk.Palette.SurfaceAlt)
	dark := brand.HexBare(bk.Palette.DarkGround)

	mk := func(file, name, kind, bgHex, slots string) layoutDef {
		body := fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="%s" preserve="1">
  <p:cSld name="%s">
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
%s    </p:spTree>
  </p:cSld>
</p:sldLayout>`, kind, xmlEscapeAttr(name), bgHex, slots)
		return layoutDef{file: file, name: name, kind: kind, bg: bgHex, xml: []byte(body)}
	}

	ph := func(id int, name, phType, idx string, x, y, cx, cy int) string {
		idxAttr := ""
		if idx != "" {
			idxAttr = fmt.Sprintf(` idx="%s"`, idx)
		}
		return fmt.Sprintf(`      <p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr><p:ph type="%s"%s/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`+"\n",
			id, xmlEscapeAttr(name), phType, idxAttr, x, y, cx, cy)
	}

	return []layoutDef{
		mk("slideLayout1.xml", "01 Editorial Cover", "title", dark,
			ph(2, "Kicker Slot", "body", "1", 762000, 1180000, 5780000, 260000)+
				ph(3, "Cover Headline", "ctrTitle", "", 762000, 1500000, 5780000, 1900000)+
				ph(4, "Cover Subtitle", "subTitle", "2", 762000, 3500000, 5780000, 720000)+
				ph(5, "Hero Visual Slot", "pic", "3", 6880000, 980000, 4550000, 5100000)+
				ph(6, "Footer Slot", "ftr", "10", 762000, 6410000, 8600000, 260000)),
		mk("slideLayout2.xml", "02 Executive KPI & Chart", "obj", ground,
			ph(2, "Slide Title", "title", "", 762000, 740000, 10120000, 580000)+
				ph(3, "KPI Strip Slot", "body", "1", 762000, 1780000, 10668000, 1080000)+
				ph(4, "Primary Chart Slot", "chart", "2", 762000, 3020000, 10668000, 3100000)+
				ph(5, "Footer Slot", "ftr", "10", 762000, 6410000, 8600000, 260000)+
				ph(6, "Slide Number", "sldNum", "11", 9600000, 6410000, 1830000, 260000)),
		mk("slideLayout3.xml", "03 Asymmetric Split", "twoObj", ground,
			ph(2, "Slide Title", "title", "", 762000, 740000, 10120000, 580000)+
				ph(3, "Narrative Left Column", "body", "1", 762000, 1800000, 4280000, 4320000)+
				ph(4, "Visual & Data Right Column", "body", "2", 5340000, 1800000, 6090000, 4320000)+
				ph(5, "Footer Slot", "ftr", "10", 762000, 6410000, 8600000, 260000)),
		mk("slideLayout4.xml", "04 Architectural Pillars & Matrix", "obj", tint,
			ph(2, "Slide Title", "title", "", 762000, 740000, 10120000, 580000)+
				ph(3, "Architectural Grid Slot", "body", "1", 762000, 1800000, 10668000, 4320000)+
				ph(4, "Footer Slot", "ftr", "10", 762000, 6410000, 8600000, 260000)),
		mk("slideLayout5.xml", "05 Open Ledger Case Study", "obj", alt,
			ph(2, "Slide Title", "title", "", 762000, 740000, 10120000, 580000)+
				ph(3, "Open Ledger Spread", "body", "1", 762000, 1820000, 10668000, 4260000)+
				ph(4, "Footer Slot", "ftr", "10", 762000, 6410000, 8600000, 260000)),
		mk("slideLayout6.xml", "06 Midnight Closing & Roadmap", "secHead", dark,
			ph(2, "Verdict Headline", "title", "", 762000, 960000, 10120000, 880000)+
				ph(3, "Execution Roadmap Slot", "body", "1", 762000, 2400000, 10668000, 3680000)+
				ph(4, "Footer Slot", "ftr", "10", 762000, 6410000, 8600000, 260000)),
	}
}

func selectLayoutIndex(sc SlideContent, slideIdx int) (int, string) {
	l := strings.ToLower(strings.TrimSpace(sc.Layout))
	switch l {
	case "cover":
		return 1, "cover"
	case "ledger":
		return 5, "ledger"
	case "pillars":
		return 4, "pillars"
	case "timeline":
		return 4, "timeline"
	case "tiers", "pricing":
		return 4, "tiers"
	case "split":
		return 3, "split"
	case "tinted":
		return 4, "tinted"
	case "dark", "closing":
		return 6, "dark"
	case "light", "content":
		if sc.Chart != nil || len(sc.Cards) > 0 {
			return 2, "light"
		}
		return 3, "light"
	default:
		if slideIdx == 0 && len(sc.Table) == 0 && len(sc.Bullets) == 0 && len(sc.Cards) == 0 && len(sc.Tiers) == 0 && sc.Chart == nil && sc.Ledger == nil && len(sc.Pillars) == 0 {
			return 1, "cover"
		}
		if sc.Ledger != nil {
			return 5, "ledger"
		}
		if len(sc.Pillars) > 0 || len(sc.Tiers) > 0 {
			return 4, "tinted"
		}
		if slideIdx%2 == 1 {
			return 2, "light"
		}
		return 4, "tinted"
	}
}

// CreateWithBrand writes a 16:9 art-directed editorial .pptx deck styled with bk,
// including a 6-layout Slide Master, optional brand monogram logo, native OOXML
// vector charts, asymmetric 2-column compositions, architectural pillar ledgers,
// Open Ledger customer case studies, and sculptural receipt cards.
func CreateWithBrand(path string, slides []SlideContent, bk brand.BrandKit) error {
	bk.Normalize()
	if len(slides) == 0 {
		slides = []SlideContent{{Title: "New Presentation"}}
	}
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		return err
	}
	parts := map[string][]byte{}
	parts["_rels/.rels"] = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`)

	parts["docProps/core.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>%s</dc:title>
  <dc:creator>%s · office-mcp</dc:creator>
</cp:coreProperties>`, xmlEscapeText(bk.Name+" Presentation"), xmlEscapeText(bk.Name)))

	layouts := buildMasterLayouts(bk)
	var masterLayoutIDs, masterRels, ctOverrides strings.Builder
	for i, ld := range layouts {
		rID := fmt.Sprintf("rId%d", i+1)
		fmt.Fprintf(&masterLayoutIDs, `    <p:sldLayoutId id="%d" r:id="%s"/>`+"\n", 2147483649+i, rID)
		fmt.Fprintf(&masterRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/%s"/>`+"\n", rID, ld.file)
		parts["ppt/slideLayouts/"+ld.file] = ld.xml
		parts["ppt/slideLayouts/_rels/"+ld.file+".rels"] = []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`)
		fmt.Fprintf(&ctOverrides, `  <Override PartName="/ppt/slideLayouts/%s" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`+"\n", ld.file)
	}
	themeRID := fmt.Sprintf("rId%d", len(layouts)+1)
	fmt.Fprintf(&masterRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>`+"\n", themeRID)

	parts["ppt/slideMasters/slideMaster1.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld name="%s Master"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
%s  </p:sldLayoutIdLst>
</p:sldMaster>`, xmlEscapeAttr(bk.Name), masterLayoutIDs.String()))

	parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
%s</Relationships>`, masterRels.String()))

	parts["ppt/theme/theme1.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
		xmlEscapeAttr(bk.Name), xmlEscapeAttr(bk.Name),
		brand.HexBare(bk.Palette.Ink), brand.HexBare(bk.Palette.Ground),
		brand.HexBare(bk.Palette.AccentDeep), brand.HexBare(bk.Palette.Surface),
		brand.HexBare(bk.Palette.Accent), brand.HexBare(bk.Palette.CrossGreen),
		brand.HexBare(bk.Palette.WarnAmber), brand.HexBare(bk.Palette.ErrRed),
		brand.HexBare(bk.Palette.AccentSoft), brand.HexBare(bk.Palette.InkMuted),
		brand.HexBare(bk.Palette.Accent), brand.HexBare(bk.Palette.AccentDeep),
		xmlEscapeAttr(bk.Name), xmlEscapeAttr(bk.Fonts.Display), xmlEscapeAttr(bk.Fonts.Body),
	))

	var presRels, sldIdLst strings.Builder
	hasPNG := false
	hasJPEG := false
	hasBrandLogo := false
	hasBrandLogoDark := false
	if bk.LogoPath != "" {
		if raw, _, _, _, err := loadImage(bk.LogoPath); err == nil {
			parts["ppt/media/brand_logo.png"] = raw
			hasBrandLogo = true
			hasPNG = true
		}
	}
	if !hasBrandLogo && bk.Monogram != "" {
		if pngLight, err := brand.RenderMonogramPNG(bk, 192, false); err == nil {
			parts["ppt/media/brand_logo.png"] = pngLight
			hasBrandLogo = true
			hasPNG = true
		}
	}
	if bk.Monogram != "" {
		if pngDark, err := brand.RenderMonogramPNG(bk, 192, true); err == nil {
			parts["ppt/media/brand_logo_dark.png"] = pngDark
			hasBrandLogoDark = true
			hasPNG = true
		}
	}

	presRels.WriteString(`  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>` + "\n")
	presRels.WriteString(`  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` + "\n")

	totalSlides := len(slides)
	chartSeq := 0
	for i, sc := range slides {
		num := i + 1
		rId := fmt.Sprintf("rId%d", num+2)
		slidePath := fmt.Sprintf("ppt/slides/slide%d.xml", num)
		slideRelsPath := fmt.Sprintf("ppt/slides/_rels/slide%d.xml.rels", num)

		layoutIdx, room := selectLayoutIndex(sc, i)
		isDark := room == "cover" || room == "dark"

		var sRels strings.Builder
		sRels.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n")
		sRels.WriteString(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` + "\n")
		fmt.Fprintf(&sRels, `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout%d.xml"/>`+"\n", layoutIdx)
		nextRel := 2

		var imgRelID string
		var imgW, imgH int
		if sc.ImagePath != "" {
			if raw, w, h, ext, err := loadImage(sc.ImagePath); err == nil {
				mediaPath := fmt.Sprintf("ppt/media/image%d.%s", num, ext)
				parts[mediaPath] = raw
				imgRelID = fmt.Sprintf("rId%d", nextRel)
				nextRel++
				imgW, imgH = w, h
				if ext == "jpeg" {
					hasJPEG = true
				} else {
					hasPNG = true
				}
				fmt.Fprintf(&sRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image%d.%s"/>`+"\n", imgRelID, num, ext)
			}
		}

		var logoRelID string
		if isDark && hasBrandLogoDark {
			logoRelID = fmt.Sprintf("rId%d", nextRel)
			nextRel++
			fmt.Fprintf(&sRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/brand_logo_dark.png"/>`+"\n", logoRelID)
		} else if hasBrandLogo {
			logoRelID = fmt.Sprintf("rId%d", nextRel)
			nextRel++
			fmt.Fprintf(&sRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/brand_logo.png"/>`+"\n", logoRelID)
		}

		var chartRelID string
		if sc.Chart != nil && len(sc.Chart.Series) > 0 {
			chartSeq++
			chartPath := fmt.Sprintf("ppt/charts/chart%d.xml", chartSeq)
			parts[chartPath] = buildNativeChartXML(sc.Chart, bk, isDark)
			chartRelID = fmt.Sprintf("rId%d", nextRel)
			nextRel++
			fmt.Fprintf(&sRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart%d.xml"/>`+"\n", chartRelID, chartSeq)
			fmt.Fprintf(&ctOverrides, `  <Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`+"\n", chartPath)
		}

		if strings.TrimSpace(sc.Notes) != "" {
			notesPath := fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", num)
			parts[notesPath] = buildNotesXML(sc.Notes)
			parts[fmt.Sprintf("ppt/notesSlides/_rels/notesSlide%d.xml.rels", num)] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide%d.xml"/>
</Relationships>`, num))
			notesRID := fmt.Sprintf("rId%d", nextRel)
			nextRel++
			fmt.Fprintf(&sRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide%d.xml"/>`+"\n", notesRID, num)
			fmt.Fprintf(&ctOverrides, `  <Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`+"\n", notesPath)
		}

		sRels.WriteString(`</Relationships>`)
		parts[slideRelsPath] = []byte(sRels.String())

		if sc.Footer == "" && bk.Footer != "" {
			sc.Footer = bk.Footer
		}
		parts[slidePath] = buildEditorialSlideXML(sc, bk, num, totalSlides, room, logoRelID, chartRelID, imgRelID, imgW, imgH)

		fmt.Fprintf(&ctOverrides, `  <Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`+"\n", slidePath)
		fmt.Fprintf(&presRels, `  <Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide%d.xml"/>`+"\n", rId, num)
		fmt.Fprintf(&sldIdLst, `    <p:sldId id="%d" r:id="%s"/>`+"\n", 255+num, rId)
	}

	mediaDefaults := ""
	if hasPNG {
		mediaDefaults += "\n  <Default Extension=\"png\" ContentType=\"image/png\"/>"
	}
	if hasJPEG {
		mediaDefaults += "\n  <Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/>"
	}

	parts["ppt/presentation.xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
%s  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`, sldIdLst.String()))

	parts["ppt/_rels/presentation.xml.rels"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
%s</Relationships>`, presRels.String()))

	parts["[Content_Types].xml"] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>%s
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
%s</Types>`, mediaDefaults, ctOverrides.String()))

	return writeZipAtomically(path, parts)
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

func aTextTag(s string) string {
	if strings.HasPrefix(s, " ") || strings.HasSuffix(s, " ") || strings.Contains(s, "  ") {
		return `<a:t xml:space="preserve">` + xmlEscapeText(s) + `</a:t>`
	}
	return `<a:t>` + xmlEscapeText(s) + `</a:t>`
}

// buildStyledHeadlineRuns converts "Complete control *over your business.*" into
// bold grotesque runs + italic serif accent runs inside a single <a:p>.
func buildStyledHeadlineRuns(text string, baseSz int, colHex, fDisplay, fSerif string) string {
	var out strings.Builder
	rem := text
	for len(rem) > 0 {
		start := strings.IndexByte(rem, '*')
		if start < 0 {
			fmt.Fprintf(&out, `<a:r><a:rPr lang="en-US" sz="%d" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r>`,
				baseSz, colHex, fDisplay, aTextTag(rem))
			break
		}
		end := strings.IndexByte(rem[start+1:], '*')
		if end < 0 {
			fmt.Fprintf(&out, `<a:r><a:rPr lang="en-US" sz="%d" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r>`,
				baseSz, colHex, fDisplay, aTextTag(rem))
			break
		}
		if start > 0 {
			fmt.Fprintf(&out, `<a:r><a:rPr lang="en-US" sz="%d" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r>`,
				baseSz, colHex, fDisplay, aTextTag(rem[:start]))
		}
		accentTxt := rem[start+1 : start+1+end]
		serifSz := int(float64(baseSz) * 1.07)
		fmt.Fprintf(&out, `<a:r><a:rPr lang="en-US" sz="%d" i="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r>`,
			serifSz, colHex, fSerif, aTextTag(accentTxt))
		rem = rem[start+1+end+1:]
	}
	return out.String()
}

func buildEditorialSlideXML(
	sc SlideContent,
	bk brand.BrandKit,
	slideNum, totalSlides int,
	room, logoRelID, chartRelID, imgRelID string,
	imgW, imgH int,
) []byte {
	bk.Normalize()
	bgPaper := brand.HexBare(bk.Palette.Ground)
	bgTint := brand.HexBare(bk.Palette.Surface)
	bgAlt := brand.HexBare(bk.Palette.SurfaceAlt)
	bgDark := brand.HexBare(bk.Palette.DarkGround)
	inkHex := brand.HexBare(bk.Palette.Ink)
	paperHex := brand.HexBare(bk.Palette.InkOnDark)
	mutedHex := brand.HexBare(bk.Palette.InkMuted)
	mutedDark := brand.HexBare(bk.Palette.MutedOnDark)
	accentHex := brand.HexBare(bk.Palette.Accent)
	accentDeep := brand.HexBare(bk.Palette.AccentDeep)
	accentSoft := brand.HexBare(bk.Palette.AccentSoft)
	ruleHex := brand.HexBare(bk.Palette.Rule)
	greenHex := brand.HexBare(bk.Palette.CrossGreen)
	redHex := brand.HexBare(bk.Palette.ErrRed)

	fDisplay := xmlEscapeAttr(bk.Fonts.Display)
	fBody := xmlEscapeAttr(bk.Fonts.Body)
	fSerif := xmlEscapeAttr(bk.Fonts.Serif)
	fMono := xmlEscapeAttr(bk.Fonts.Mono)

	isCover := room == "cover"
	isDark := room == "cover" || room == "dark"

	bg := bgPaper
	switch room {
	case "tinted", "pillars":
		bg = bgTint
	case "ledger":
		bg = bgAlt
	case "cover":
		bg = accentDeep
		if bgDark != "" {
			bg = bgDark
		}
	case "dark":
		bg = bgDark
	}

	titleCol := inkHex
	bodyCol := inkHex
	subCol := mutedHex
	if isDark {
		titleCol = paperHex
		bodyCol = paperHex
		subCol = mutedDark
	}

	var shapes strings.Builder
	shapeID := 2

	addRect := func(name string, x, y, cx, cy int, fillHex, borderHex string, round bool) {
		geom := "rect"
		av := "<a:avLst/>"
		if round {
			geom = "roundRect"
			av = `<a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst>`
		}
		ln := `<a:ln><a:noFill/></a:ln>`
		if borderHex != "" {
			ln = fmt.Sprintf(`<a:ln w="12700"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>`, borderHex)
		}
		fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="%s">%s</a:prstGeom><a:solidFill><a:srgbClr val="%s"/></a:solidFill>%s</p:spPr>
      </p:sp>`+"\n", shapeID, xmlEscapeAttr(name), x, y, cx, cy, geom, av, fillHex, ln)
		shapeID++
	}

	addPic := func(name, relID string, x, y, maxW, maxH, pw, ph int, borderHex string) {
		cx, cy := maxW, maxH
		if pw > 0 && ph > 0 {
			sw := float64(maxW) / float64(pw)
			sh := float64(maxH) / float64(ph)
			sc := min(sw, sh)
			cx = int(float64(pw) * sc)
			cy = int(float64(ph) * sc)
		}
		px := x + (maxW-cx)/2
		py := y + (maxH-cy)/2
		ln := `<a:ln><a:noFill/></a:ln>`
		if borderHex != "" {
			ln = fmt.Sprintf(`<a:ln w="9525"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>`, borderHex)
		}
		fmt.Fprintf(&shapes, `      <p:pic>
        <p:nvPicPr><p:cNvPr id="%d" name="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>%s</p:spPr>
      </p:pic>`+"\n", shapeID, xmlEscapeAttr(name), relID, px, py, cx, cy, ln)
		shapeID++
	}

	addChartFrame := func(name, relID string, x, y, cx, cy int) {
		fmt.Fprintf(&shapes, `      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="%d" name="%s"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="%s"/></a:graphicData></a:graphic>
      </p:graphicFrame>`+"\n", shapeID, xmlEscapeAttr(name), x, y, cx, cy, relID)
		shapeID++
	}

	// Background Watermark glyph (optional subtle oversized typographic anchor).
	if strings.TrimSpace(sc.Watermark) != "" {
		wmCol := "EDF3FC"
		if isDark {
			wmCol = "11225A"
		}
		fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Watermark"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="6500000" y="1350000"/><a:ext cx="5200000" cy="3600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr algn="r"/><a:r><a:rPr lang="en-US" sz="17600" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, wmCol, fDisplay, xmlEscapeText(sc.Watermark))
		shapeID++
	}

	// Top architectural accent bar + corner monogram badge.
	if isDark {
		addRect("Accent Stripe", 0, 0, 12192000, 76200, accentHex, "", false)
	} else {
		addRect("Top Rule", 762000, 310000, 10668000, 19050, accentHex, "", false)
	}
	if logoRelID != "" {
		logoX, logoY, logoSz := 11070000, 405000, 360000
		if isCover {
			logoX, logoY, logoSz = 762000, 560000, 420000
		}
		addPic("Brand Monogram", logoRelID, logoX, logoY, logoSz, logoSz, 192, 192, "")
	}

	renderReceipt := func(rc *ReceiptSpec, x, y, w, h int) {
		addRect("Receipt Shadow", x+50000, y+60000, w, h, "071132", "", true)
		addRect("Receipt Paper Bg", x, y, w, h, "FFFFFF", ruleHex, false)
		addRect("Receipt Top Accent", x, y, w, 38100, accentHex, "", false)

		var paras strings.Builder
		fmt.Fprintf(&paras, `<a:p><a:pPr algn="ctr"><a:spcAft><a:spcPts val="250"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1100" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
			inkHex, fMono, aTextTag(rc.Header))
		if rc.Subhead != "" {
			fmt.Fprintf(&paras, `<a:p><a:pPr algn="ctr"><a:spcAft><a:spcPts val="300"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="850"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
				mutedHex, fMono, aTextTag(rc.Subhead))
		}
		if rc.Status != "" {
			fmt.Fprintf(&paras, `<a:p><a:pPr algn="ctr"><a:spcAft><a:spcPts val="500"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="850" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
				greenHex, fMono, aTextTag(rc.Status))
		}
		fmt.Fprintf(&paras, `<a:p><a:pPr algn="ctr"><a:spcAft><a:spcPts val="450"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="800"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>- - - - - - - - - - - - - - - - - - - - - -</a:t></a:r></a:p>`,
			mutedHex, fMono)

		for _, it := range rc.Items {
			amtCol := inkHex
			if it.Accent == "green" {
				amtCol = greenHex
			} else if it.Accent == "crimson" {
				amtCol = redHex
			}
			line := it.Label
			pad := 34 - len([]rune(it.Label)) - len([]rune(it.Amount))
			if pad < 2 {
				pad = 2
			}
			dots := strings.Repeat(" ", pad)
			fmt.Fprintf(&paras, `<a:p><a:pPr><a:spcAft><a:spcPts val="340"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="900"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r><a:r><a:rPr lang="en-US" sz="900" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
				inkHex, fMono, aTextTag(line+dots), amtCol, fMono, aTextTag(it.Amount))
		}
		fmt.Fprintf(&paras, `<a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="250"/></a:spcBef><a:spcAft><a:spcPts val="450"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="800"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>- - - - - - - - - - - - - - - - - - - - - -</a:t></a:r></a:p>`,
			mutedHex, fMono)
		if rc.Expected != "" {
			fmt.Fprintf(&paras, `<a:p><a:pPr><a:spcAft><a:spcPts val="350"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1120" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
				greenHex, fMono, aTextTag("EXPECTED CASH     "+rc.Expected))
		}
		if rc.Counted != "" {
			fmt.Fprintf(&paras, `<a:p><a:pPr><a:spcAft><a:spcPts val="300"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="900"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
				inkHex, fMono, aTextTag("Actual counted        "+rc.Counted))
		}
		if rc.Variance != "" {
			fmt.Fprintf(&paras, `<a:p><a:r><a:rPr lang="en-US" sz="950" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
				greenHex, fMono, aTextTag("Variance              "+rc.Variance))
		}

		fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Thermal Receipt"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="160000" tIns="150000" rIns="160000" bIns="140000"/><a:lstStyle/>%s</p:txBody>
      </p:sp>`+"\n", shapeID, x, y, w, h, paras.String())
		shapeID++
	}

	renderTable := func(tbl [][]string, x, y, tableW, availH int) {
		cols := 0
		for _, r := range tbl {
			cols = max(cols, len(r))
		}
		if cols == 0 {
			return
		}
		colWidths := make([]int, cols)
		compactHalf := cols >= 6 && tableW < 6500000
		if cols >= 3 {
			firstRatio := 0.34
			if compactHalf {
				firstRatio = 0.22
			}
			firstW := int(float64(tableW) * firstRatio)
			remW := (tableW - firstW) / (cols - 1)
			colWidths[0] = firstW
			for c := 1; c < cols; c++ {
				colWidths[c] = remW
			}
		} else {
			for c := 0; c < cols; c++ {
				colWidths[c] = tableW / cols
			}
		}
		var grid, rows strings.Builder
		for _, cw := range colWidths {
			fmt.Fprintf(&grid, `<a:gridCol w="%d"/>`, cw)
		}
		rowH := min(410000, availH/len(tbl))
		rowH = max(rowH, 280000)
		fontSz := 1100
		if len(tbl) >= 8 {
			fontSz = 1000
		}
		if compactHalf {
			fontSz = 820
		}
		for rIdx, row := range tbl {
			isHeader := rIdx == 0
			isTotal := !isHeader && len(row) > 0 && isSummaryLabel(row[0])
			fmt.Fprintf(&rows, `<a:tr h="%d">`, rowH)
			for cIdx := 0; cIdx < cols; cIdx++ {
				val := ""
				if cIdx < len(row) {
					val = row[cIdx]
				}
				algn := "l"
				if cIdx > 0 && (isNumericText(val) || (isHeader && len(tbl) > 1 && cIdx < len(tbl[1]) && isNumericText(tbl[1][cIdx]))) {
					algn = "r"
				}
				txtCol := inkHex
				boldAttr := ""
				fillXML := fmt.Sprintf(`<a:solidFill><a:srgbClr val="%s"/></a:solidFill>`, bgPaper)
				lnB := fmt.Sprintf(`<a:lnB w="6350"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:lnB>`, ruleHex)
				lnT := `<a:lnT><a:noFill/></a:lnT>`
				if isHeader {
					txtCol = paperHex
					boldAttr = ` b="1"`
					fillXML = fmt.Sprintf(`<a:solidFill><a:srgbClr val="%s"/></a:solidFill>`, accentDeep)
					lnB = fmt.Sprintf(`<a:lnB w="19050"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:lnB>`, accentHex)
				} else if isTotal {
					boldAttr = ` b="1"`
					fillXML = fmt.Sprintf(`<a:solidFill><a:srgbClr val="%s"/></a:solidFill>`, bgAlt)
					lnT = fmt.Sprintf(`<a:lnT w="12700"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:lnT>`, inkHex)
					lnB = fmt.Sprintf(`<a:lnB w="19050"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:lnB>`, inkHex)
				} else if rIdx%2 == 0 {
					fillXML = fmt.Sprintf(`<a:solidFill><a:srgbClr val="%s"/></a:solidFill>`, bgTint)
				}
				fmt.Fprintf(&rows, `<a:tc><a:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="%s"/><a:r><a:rPr lang="en-US" sz="%d"%s><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></a:txBody><a:tcPr marL="44450" marR="44450" marT="44450" marB="44450" anchor="ctr"><a:lnL><a:noFill/></a:lnL><a:lnR><a:noFill/></a:lnR>%s%s%s</a:tcPr></a:tc>`,
					algn, fontSz, boldAttr, txtCol, fBody, xmlEscapeText(val), lnT, lnB, fillXML)
			}
			rows.WriteString(`</a:tr>`)
		}
		fmt.Fprintf(&shapes, `      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="%d" name="Table %d"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
          <a:tbl><a:tblPr firstRow="1"/><a:tblGrid>%s</a:tblGrid>%s</a:tbl>
        </a:graphicData></a:graphic>
      </p:graphicFrame>`+"\n", shapeID, shapeID, x, y, tableW, len(tbl)*rowH, grid.String(), rows.String())
		shapeID++
	}

	// --- MODE 1: EDITORIAL COVER SLIDE ---
	if isCover {
		hasRightStage := imgRelID != "" || sc.Receipt != nil
		leftW := 10200000
		if hasRightStage {
			leftW = 5820000
		}
		yC := 1120000
		if sc.Kicker != "" {
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Cover Kicker"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="%d"/><a:ext cx="%d" cy="260000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1000" b="1" spc="140"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, yC, leftW, accentSoft, fMono, xmlEscapeText("●  "+strings.ToUpper(sc.Kicker)))
			shapeID++
			yC += 320000
		}
		if sc.Title != "" {
			tSz := 3800
			tH := 1520000
			if hasRightStage {
				tSz = 3400
				tH = 1820000
			}
			runs := buildStyledHeadlineRuns(sc.Title, tSz, titleCol, fDisplay, fSerif)
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Title %d"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr lnSpc="104000"/>%s</a:p></p:txBody>
      </p:sp>`+"\n", shapeID, shapeID, yC, leftW, tH, runs)
			shapeID++
			yC += tH + 110000
		}
		if sc.Subtitle != "" {
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Cover Subtitle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="%d"/><a:ext cx="%d" cy="780000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr lnSpc="118000"/><a:r><a:rPr lang="en-US" sz="1550" i="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, yC, leftW, subCol, fSerif, xmlEscapeText(sc.Subtitle))
			shapeID++
			yC += 840000
		}

		trust := sc.TrustBar
		if trust == "" && sc.Footer != "" {
			trust = sc.Footer
		}
		if trust != "" {
			addRect("Cover Trust Rule", 762000, 5600000, leftW, 9525, "2A438C", "", false)
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Cover Trust"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="5700000"/><a:ext cx="%d" cy="680000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr lnSpc="120000"/><a:r><a:rPr lang="en-US" sz="950"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, leftW, accentSoft, fMono, xmlEscapeText(trust))
			shapeID++
		}

		if imgRelID != "" {
			addPic("Hero Visual", imgRelID, 6920000, 820000, 4510000, 5350000, imgW, imgH, "")
		} else if sc.Receipt != nil {
			renderReceipt(sc.Receipt, 7040000, 960000, 4390000, 5100000)
		}
	} else {
		// --- CONTENT SLIDE HEADER ZONE ---
		headMaxW := 10668000
		if logoRelID != "" {
			headMaxW = 10120000
		}
		yCursor := 440000
		if strings.TrimSpace(sc.Kicker) != "" {
			kickerCol := accentHex
			if isDark {
				kickerCol = accentSoft
			}
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Kicker"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="%d"/><a:ext cx="%d" cy="240000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="950" b="1" spc="140"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, yCursor, headMaxW, kickerCol, fMono, xmlEscapeText("●  "+strings.ToUpper(sc.Kicker)))
			shapeID++
			yCursor += 260000
		}
		if sc.Title != "" {
			tSz := 2300
			tH := 620000
			if len([]rune(sc.Title)) > 62 {
				tSz = 2100
				tH = 680000
			}
			runs := buildStyledHeadlineRuns(sc.Title, tSz, titleCol, fDisplay, fSerif)
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Title %d"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr lnSpc="105000"/>%s</a:p></p:txBody>
      </p:sp>`+"\n", shapeID, shapeID, yCursor, headMaxW, tH, runs)
			shapeID++
			yCursor += tH + 35000
		}
		if strings.TrimSpace(sc.Subtitle) != "" {
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Subtitle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="%d"/><a:ext cx="10400000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1350" i="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, yCursor, subCol, fSerif, xmlEscapeText(sc.Subtitle))
			shapeID++
			yCursor += 400000
		} else {
			yCursor += 80000
		}

		// Optional Top Hairline KPI Strip.
		if len(sc.Cards) > 0 {
			n := min(len(sc.Cards), 4)
			gap := 220000
			totalW := 10668000
			cardW := (totalW - gap*(n-1)) / n
			cardH := 1040000
			valCol, lblCol, deltaCol, rule := inkHex, mutedHex, accentHex, accentHex
			cardBg := bgTint
			if room == "tinted" {
				cardBg = bgPaper
			}
			if isDark {
				valCol, lblCol, deltaCol, rule = paperHex, mutedDark, accentSoft, accentSoft
				cardBg = "10235E"
			}
			for i := 0; i < n; i++ {
				c := sc.Cards[i]
				x := 762000 + i*(cardW+gap)
				addRect(fmt.Sprintf("KPI Bg %d", i+1), x, yCursor, cardW, cardH, cardBg, "", false)
				addRect(fmt.Sprintf("KPI Rule %d", i+1), x, yCursor, cardW, 25400, rule, "", false)
				var cp strings.Builder
				fmt.Fprintf(&cp, `<a:p><a:pPr><a:spcAft><a:spcPts val="350"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="880" b="1" spc="80"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`, lblCol, fMono, xmlEscapeText(strings.ToUpper(c.Label)))
				fmt.Fprintf(&cp, `<a:p><a:pPr><a:spcAft><a:spcPts val="250"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="2400" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`, valCol, fDisplay, xmlEscapeText(c.Value))
				if c.Delta != "" {
					fmt.Fprintf(&cp, `<a:p><a:r><a:rPr lang="en-US" sz="950" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`, deltaCol, fBody, xmlEscapeText(c.Delta))
				}
				fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="KPI %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="120000" tIns="90000" rIns="100000" bIns="60000"/><a:lstStyle/>%s</p:txBody>
      </p:sp>`+"\n", shapeID, i+1, x, yCursor+25400, cardW, cardH-25400, cp.String())
				shapeID++
			}
			yCursor += cardH + 180000
		}

		const yMax = 6150000
		availH := max(1200000, yMax-yCursor)

		// --- SPECIALIZED EDITORIAL STAGE GRAMMARS ---
		switch {
		case sc.Ledger != nil:
			lg := sc.Ledger
			benchH := 0
			if len(lg.Benchmarks) > 0 {
				benchH = 620000
			}
			cardH := availH - benchH
			addRect("Ledger Sheet Bg", 762000, yCursor, 10668000, cardH, bgPaper, ruleHex, false)
			addRect("Ledger Cobalt Spine", 762000, yCursor, 114300, cardH, accentHex, "", false)

			inX := 1100000
			inW := 10040000
			// Shop Name + Right Owner Metadata
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Ledger Shop"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="4800000" cy="380000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1850" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, inX, yCursor+150000, inkHex, fDisplay, xmlEscapeText(lg.Shop))
			shapeID++

			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Ledger Owner"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="6050000" y="%d"/><a:ext cx="5090000" cy="380000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr algn="r"/><a:r><a:rPr lang="en-US" sz="950" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, yCursor+150000, accentHex, fMono, xmlEscapeText(lg.Owner))
			shapeID++

			addRect("Ledger Divider", inX, yCursor+570000, inW, 12700, ruleHex, "", false)

			// Expressive Serif Italic Pull-Quote
			fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Ledger Pull Quote"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="640000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1850" i="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, inX, yCursor+660000, inW, accentDeep, fSerif, xmlEscapeText(lg.Quote))
			shapeID++

			// 3-Column Before / Turning Point / Life Now
			cols := [][2]string{{"01 · BEFORE", lg.Before}, {"02 · TURNING POINT", lg.Turning}, {"03 · LIFE NOW", lg.Now}}
			gap := 280000
			colW := (inW - 2*gap) / 3
			colY := yCursor + 1380000
			colH := max(900000, cardH-1520000)
			for ci, c := range cols {
				cx := inX + ci*(colW+gap)
				addRect(fmt.Sprintf("Ledger Col Rule %d", ci+1), cx, colY, colW, 19050, accentHex, "", false)
				fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Ledger Column %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="70000" rIns="0" bIns="0"/><a:lstStyle/>
          <a:p><a:pPr><a:spcAft><a:spcPts val="500"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="900" b="1" spc="80"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>
          <a:p><a:pPr><a:lnSpc><a:spcPct val="120000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="1150"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>`+"\n", shapeID, ci+1, cx, colY+25000, colW, colH-25000, accentHex, fMono, xmlEscapeText(c[0]), mutedHex, fBody, xmlEscapeText(c[1]))
				shapeID++
			}

			if len(lg.Benchmarks) > 0 {
				by := yCursor + cardH + 100000
				nB := min(len(lg.Benchmarks), 2)
				bw := (10668000 - 240000*(nB-1)) / nB
				for bi := 0; bi < nB; bi++ {
					bx := 762000 + bi*(bw+240000)
					addRect(fmt.Sprintf("Benchmark Bg %d", bi+1), bx, by, bw, 520000, bgPaper, "", false)
					fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Benchmark %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="520000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr" wrap="square" lIns="140000" tIns="20000" rIns="140000" bIns="20000"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="950"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, bi+1, bx, by, bw, inkHex, fBody, xmlEscapeText(lg.Benchmarks[bi]))
					shapeID++
				}
			}

		case len(sc.Tiers) > 0:
			n := min(len(sc.Tiers), 4)
			gap := 240000
			colW := (10668000 - gap*(n-1)) / n
			for ti := 0; ti < n; ti++ {
				tr := sc.Tiers[ti]
				tx := 762000 + ti*(colW+gap)
				cBg, tInk, mInk, tagCol, brd := bgTint, inkHex, mutedHex, accentHex, ruleHex
				if tr.Featured {
					cBg, tInk, mInk, tagCol, brd = accentDeep, paperHex, mutedDark, accentSoft, accentHex
				}
				addRect(fmt.Sprintf("Tier Card Bg %d", ti+1), tx, yCursor, colW, availH, cBg, brd, true)
				if tr.Featured {
					addRect(fmt.Sprintf("Tier Accent Cap %d", ti+1), tx, yCursor, colW, 44450, accentSoft, "", false)
				}

				var tp strings.Builder
				fmt.Fprintf(&tp, `<a:p><a:pPr><a:spcAft><a:spcPts val="400"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="880" b="1" spc="80"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
					tagCol, fMono, xmlEscapeText(strings.ToUpper(tr.Tag)))
				fmt.Fprintf(&tp, `<a:p><a:pPr><a:spcAft><a:spcPts val="250"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1900" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
					tInk, fDisplay, xmlEscapeText(tr.Name))
				fmt.Fprintf(&tp, `<a:p><a:pPr><a:spcAft><a:spcPts val="250"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="2700" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r><a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr>%s</a:r></a:p>`,
					tInk, fDisplay, xmlEscapeText(tr.Price), mInk, fBody, aTextTag(" "+tr.Unit))
				if tr.SaveNote != "" {
					fmt.Fprintf(&tp, `<a:p><a:pPr><a:spcAft><a:spcPts val="800"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="900"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
						tagCol, fMono, xmlEscapeText(tr.SaveNote))
				}
				for _, bl := range tr.Bullets {
					fmt.Fprintf(&tp, `<a:p><a:pPr><a:spcAft><a:spcPts val="550"/></a:spcAft><a:lnSpc><a:spcPct val="115000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="1100" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t xml:space="preserve">→  </a:t></a:r><a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
						tagCol, fMono, tInk, fBody, xmlEscapeText(bl))
				}
				if tr.Addon != "" {
					fmt.Fprintf(&tp, `<a:p><a:pPr><a:spcBef><a:spcPts val="550"/></a:spcBef><a:lnSpc><a:spcPct val="115000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="920" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
						tagCol, fMono, xmlEscapeText(tr.Addon))
				}

				fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Tier %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="180000" tIns="160000" rIns="180000" bIns="120000"/><a:lstStyle/>%s</p:txBody>
      </p:sp>`+"\n", shapeID, ti+1, tx, yCursor+45000, colW, availH-45000, tp.String())
				shapeID++
			}

		case len(sc.Pillars) > 0:
			n := len(sc.Pillars)
			if room == "timeline" || strings.EqualFold(sc.PillarStyle, "columns") {
				gap := 220000
				colW := (10668000 - gap*(n-1)) / n
				for pi, pl := range sc.Pillars {
					px := 762000 + pi*(colW+gap)
					pRule := accentHex
					pTag := accentHex
					pTitle := inkHex
					pBody := mutedHex
					if isDark {
						pRule, pTag, pTitle, pBody = accentSoft, accentSoft, paperHex, mutedDark
					}
					addRect(fmt.Sprintf("Beat Rule %d", pi+1), px, yCursor, colW, 31750, pRule, "", false)
					var pp strings.Builder
					fmt.Fprintf(&pp, `<a:p><a:pPr><a:spcAft><a:spcPts val="650"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1000" b="1" spc="100"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
						pTag, fMono, xmlEscapeText(pl.Num))
					fmt.Fprintf(&pp, `<a:p><a:pPr><a:spcAft><a:spcPts val="600"/></a:spcAft><a:lnSpc><a:spcPct val="108000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="1650" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
						pTitle, fDisplay, xmlEscapeText(pl.Title))
					fmt.Fprintf(&pp, `<a:p><a:pPr><a:spcAft><a:spcPts val="750"/></a:spcAft><a:lnSpc><a:spcPct val="120000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="1150"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
						pBody, fBody, xmlEscapeText(pl.Body))
					if pl.Caption != "" {
						fmt.Fprintf(&pp, `<a:p><a:r><a:rPr lang="en-US" sz="920" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
							pTag, fMono, xmlEscapeText(pl.Caption))
					}
					fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Beat %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="110000" rIns="40000" bIns="0"/><a:lstStyle/>%s</p:txBody>
      </p:sp>`+"\n", shapeID, pi+1, px, yCursor+32000, colW, availH-32000, pp.String())
					shapeID++
				}
			} else {
				// Editorial Swiss 3-column horizontal rows (01 / POS | Title | Description + Caption).
				rowH := availH / n
				rCol := ruleHex
				idxCol := accentHex
				if isDark {
					rCol = "263C7A"
					idxCol = accentSoft
				}
				addRect("Pillar Top Hairline", 762000, yCursor, 10668000, 12700, rCol, "", false)
				for pi, pl := range sc.Pillars {
					ry := yCursor + pi*rowH
					addRect(fmt.Sprintf("Pillar Hairline %d", pi+1), 762000, ry+rowH-12700, 10668000, 12700, rCol, "", false)

					// Col 1: Monospace index
					fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Pillar Num %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="%d"/><a:ext cx="1320000" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1050" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, pi+1, ry+20000, rowH-40000, idxCol, fMono, xmlEscapeText(pl.Num))
					shapeID++

					// Col 2: Grotesque Pillar Title
					fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Pillar Title %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="2240000" y="%d"/><a:ext cx="3320000" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1650" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, pi+1, ry+20000, rowH-40000, titleCol, fDisplay, xmlEscapeText(pl.Title))
					shapeID++

					// Col 3: Description + Mono Proof Tag
					capPara := ""
					if pl.Caption != "" {
						capPara = fmt.Sprintf(`<a:p><a:pPr><a:spcBef><a:spcPts val="250"/></a:spcBef></a:pPr><a:r><a:rPr lang="en-US" sz="920" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
							idxCol, fMono, xmlEscapeText(pl.Caption))
					}
					fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Pillar Desc %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="5760000" y="%d"/><a:ext cx="5670000" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr lnSpc="115000"/><a:r><a:rPr lang="en-US" sz="1120"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>%s</p:txBody>
      </p:sp>`+"\n", shapeID, pi+1, ry+20000, rowH-40000, subCol, fBody, xmlEscapeText(pl.Body), capPara)
					shapeID++
				}
			}

		default:
			// --- GENERAL CONTENT: ASYMMETRIC 2-COLUMN SPLIT OR SIDE-BY-SIDE DATA ---
			hasText := sc.Callout != nil || strings.TrimSpace(sc.Body) != "" || len(sc.Bullets) > 0
			hasArtifact := chartRelID != "" || len(sc.Table) > 0 || imgRelID != "" || sc.Receipt != nil

			renderNarrativeBox := func(nx, ny, nw, nh int) {
				curY := ny
				if sc.Callout != nil {
					ch := min(1320000, nh/2)
					cBg := bgTint
					if room == "tinted" {
						cBg = bgPaper
					}
					kCol := accentHex
					tCol := inkHex
					if isDark {
						cBg = "10235E"
						kCol = accentSoft
						tCol = paperHex
					}
					addRect("Callout Bg", nx, curY, nw, ch, cBg, "", false)
					addRect("Callout Spine", nx, curY, 44450, ch, kCol, "", false)
					ck := sc.Callout.Kicker
					if ck == "" {
						ck = "KEY INSIGHT"
					}
					fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Callout Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr" wrap="square" lIns="120000" tIns="60000" rIns="100000" bIns="60000"/><a:lstStyle/>
          <a:p><a:pPr><a:spcAft><a:spcPts val="350"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="880" b="1" spc="80"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>
          <a:p><a:pPr><a:lnSpc><a:spcPct val="116000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="1120"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>`+"\n", shapeID, nx+45000, curY, nw-45000, ch, kCol, fMono, xmlEscapeText(strings.ToUpper(ck)), tCol, fBody, xmlEscapeText(sc.Callout.Text))
					shapeID++
					curY += ch + 150000
				}

				remH := ny + nh - curY
				if remH < 300000 {
					return
				}
				var paras strings.Builder
				hasP := false
				if strings.TrimSpace(sc.Body) != "" {
					for _, ln := range strings.Split(sc.Body, "\n") {
						if strings.TrimSpace(ln) == "" {
							continue
						}
						hasP = true
						fmt.Fprintf(&paras, `<a:p><a:pPr><a:spcAft><a:spcPts val="750"/></a:spcAft><a:lnSpc><a:spcPct val="120000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="1250"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
							bodyCol, fBody, xmlEscapeText(ln))
					}
				}
				bMarkCol := accentHex
				if isDark {
					bMarkCol = accentSoft
				}
				bSz := 1300
				if nw < 5500000 {
					bSz = 1200
				}
				for _, b := range sc.Bullets {
					hasP = true
					fmt.Fprintf(&paras, `<a:p><a:pPr><a:spcAft><a:spcPts val="800"/></a:spcAft><a:lnSpc><a:spcPct val="118000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="%d" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t xml:space="preserve">—  </a:t></a:r><a:r><a:rPr lang="en-US" sz="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>`,
						bSz, bMarkCol, fMono, bSz, bodyCol, fBody, xmlEscapeText(b))
				}
				if hasP {
					fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Narrative %d"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>%s</p:txBody>
      </p:sp>`+"\n", shapeID, shapeID, nx, curY, nw, remH, paras.String())
					shapeID++
				}
			}

			renderArtifactBox := func(ax, ay, aw, ah int) {
				switch {
				case chartRelID != "" && len(sc.Table) > 0:
					// Side-by-side Chart + Table inside the artifact zone!
					cw := (aw - 260000) / 2
					addChartFrame("Native Chart", chartRelID, ax, ay, cw, ah)
					renderTable(sc.Table, ax+cw+260000, ay, aw-cw-260000, ah)
				case chartRelID != "":
					addChartFrame("Native Chart", chartRelID, ax, ay, aw, ah)
				case sc.Receipt != nil:
					renderReceipt(sc.Receipt, ax, ay, aw, ah)
				case len(sc.Table) > 0:
					renderTable(sc.Table, ax, ay, aw, ah)
				case imgRelID != "":
					brd := ruleHex
					if isDark {
						brd = ""
					}
					addPic("Embedded Visual", imgRelID, ax, ay, aw, ah, imgW, imgH, brd)
				}
			}

			if hasText && hasArtifact {
				// Asymmetric 40 / 60 Split: Left Narrative [762,000 .. 5,022,000], Right Visual/Data [5,320,000 .. 11,430,000].
				renderNarrativeBox(762000, yCursor, 4260000, availH)
				renderArtifactBox(5320000, yCursor, 6110000, availH)
			} else if hasText {
				renderNarrativeBox(762000, yCursor, 10668000, availH)
			} else if hasArtifact {
				renderArtifactBox(762000, yCursor, 10668000, availH)
			}
		}

		// Adaptive Monospace Footer & Slide Counter (strictly disjoint X intervals!).
		if sc.Footer != "" || slideNum > 0 {
			fRule, fInk := ruleHex, mutedHex
			if isDark {
				fRule, fInk = "253A78", mutedDark
			}
			addRect("Footer Rule", 762000, 6340000, 10668000, 9525, fRule, "", false)
			if sc.Footer != "" {
				fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Footer"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="6405000"/><a:ext cx="8600000" cy="260000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="820"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, fInk, fMono, xmlEscapeText(sc.Footer))
				shapeID++
			}
			if slideNum > 0 {
				numTxt := fmt.Sprintf("%02d", slideNum)
				if totalSlides > 0 {
					numTxt = fmt.Sprintf("%02d / %02d", slideNum, totalSlides)
				}
				fmt.Fprintf(&shapes, `      <p:sp>
        <p:nvSpPr><p:cNvPr id="%d" name="Slide Number"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="9600000" y="6405000"/><a:ext cx="1830000" cy="260000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr algn="r"/><a:r><a:rPr lang="en-US" sz="850" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody>
      </p:sp>`+"\n", shapeID, fInk, fMono, numTxt)
			}
		}
	}

	return []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
%s    </p:spTree>
  </p:cSld>
</p:sld>`, bg, shapes.String()))
}

// ReplaceText replaces occurrences of query with replacement across the given
// slides (1-based; empty means all slides).
func ReplaceText(deckPath string, slides []int, query, replacement string, useRegex, preview bool) ([]ReplaceMatch, error) {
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
	parts, pkg, slideParts, err := loadZipParts(deckPath)
	if err != nil {
		return nil, err
	}
	selected := slideSelectionSet(slides, len(slideParts))
	var matches []ReplaceMatch
	changed := false

	for idx, sp := range slideParts {
		slideNum := idx + 1
		if !selected[slideNum] {
			continue
		}
		updated, found := replaceInDrawingXML(parts[sp], query, replacement, re, slideNum, "slide")
		if len(found) > 0 {
			matches = append(matches, found...)
			parts[sp] = updated
			changed = true
		}
		if nr, ok := pkg.relOfType(sp, relNotesSlide); ok && !nr.External {
			if nBytes, exists := parts[nr.Target]; exists {
				nUpdated, nFound := replaceInDrawingXML(nBytes, query, replacement, re, slideNum, "notes")
				if len(nFound) > 0 {
					matches = append(matches, nFound...)
					parts[nr.Target] = nUpdated
					changed = true
				}
			}
		}
	}
	if changed && !preview {
		if err := writeZipAtomically(deckPath, parts); err != nil {
			return nil, err
		}
	}
	return matches, nil
}

// SetTable updates cells of a table on slide (1-based) starting at (startRow, startCol).
func SetTable(deckPath string, slide, tableIndex int, tableName string, startRow, startCol int, values [][]string) (int, error) {
	parts, _, slideParts, err := loadZipParts(deckPath)
	if err != nil {
		return 0, err
	}
	if slide < 1 || slide > len(slideParts) {
		return 0, fmt.Errorf("slide %d out of range (deck has %d slides)", slide, len(slideParts))
	}
	sp := slideParts[slide-1]
	updated, cellsChanged, err := updateTableInSlideXML(parts[sp], tableIndex, tableName, startRow, startCol, values)
	if err != nil {
		return 0, err
	}
	parts[sp] = updated
	if err := writeZipAtomically(deckPath, parts); err != nil {
		return 0, err
	}
	return cellsChanged, nil
}

// SetNotes sets or replaces speaker notes on slide (1-based).
func SetNotes(deckPath string, slide int, notes string) error {
	parts, pkg, slideParts, err := loadZipParts(deckPath)
	if err != nil {
		return err
	}
	if slide < 1 || slide > len(slideParts) {
		return fmt.Errorf("slide %d out of range (deck has %d slides)", slide, len(slideParts))
	}
	sp := slideParts[slide-1]
	if nr, ok := pkg.relOfType(sp, relNotesSlide); ok && !nr.External {
		parts[nr.Target] = buildNotesXML(notes)
		return writeZipAtomically(deckPath, parts)
	}
	nextNum := nextPartNumber(parts, "ppt/notesSlides/notesSlide", ".xml")
	notesPart := fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", nextNum)
	parts[notesPart] = buildNotesXML(notes)
	parts[fmt.Sprintf("ppt/notesSlides/_rels/notesSlide%d.xml.rels", nextNum)] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/%s"/>
</Relationships>`, path.Base(sp)))

	dir, base := path.Split(sp)
	relsPart := dir + "_rels/" + base + ".rels"
	parts[relsPart] = appendRelationship(parts[relsPart], relNotesSlide, fmt.Sprintf("../notesSlides/notesSlide%d.xml", nextNum))
	parts["[Content_Types].xml"] = addContentTypeOverride(parts["[Content_Types].xml"], "/"+notesPart, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
	return writeZipAtomically(deckPath, parts)
}

// AddSlide appends a new slide with sc to an existing .pptx deck.
func AddSlide(deckPath string, sc SlideContent) (int, error) {
	parts, pkg, slideParts, err := loadZipParts(deckPath)
	if err != nil {
		return 0, err
	}
	layoutTarget := "../slideLayouts/slideLayout1.xml"
	if len(slideParts) > 0 {
		if lr, ok := pkg.relOfType(slideParts[len(slideParts)-1], relSlideLayout); ok && !lr.External {
			layoutTarget = "../slideLayouts/" + path.Base(lr.Target)
		}
	} else {
		for name := range parts {
			if strings.HasPrefix(name, "ppt/slideLayouts/") && strings.HasSuffix(name, ".xml") {
				layoutTarget = "../slideLayouts/" + path.Base(name)
				break
			}
		}
	}

	bk, bErr := brand.Discover(deckPath)
	if bErr != nil {
		bk = brand.Preset("editorial")
	}

	nextNum := nextPartNumber(parts, "ppt/slides/slide", ".xml")
	slidePart := fmt.Sprintf("ppt/slides/slide%d.xml", nextNum)
	slideRelsPart := fmt.Sprintf("ppt/slides/_rels/slide%d.xml.rels", nextNum)
	_, room := selectLayoutIndex(sc, len(slideParts))
	parts[slidePart] = buildEditorialSlideXML(sc, bk, len(slideParts)+1, len(slideParts)+1, room, "", "", "", 0, 0)

	var sRels strings.Builder
	sRels.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n")
	sRels.WriteString(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` + "\n")
	fmt.Fprintf(&sRels, `  <Relationship Id="rId1" Type="%s" Target="%s"/>`+"\n", relSlideLayout, xmlEscapeAttr(layoutTarget))
	if strings.TrimSpace(sc.Notes) != "" {
		nNum := nextPartNumber(parts, "ppt/notesSlides/notesSlide", ".xml")
		notesPart := fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", nNum)
		parts[notesPart] = buildNotesXML(sc.Notes)
		parts[fmt.Sprintf("ppt/notesSlides/_rels/notesSlide%d.xml.rels", nNum)] = []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide%d.xml"/>
</Relationships>`, nextNum))
		fmt.Fprintf(&sRels, `  <Relationship Id="rId2" Type="%s" Target="../notesSlides/notesSlide%d.xml"/>`+"\n", relNotesSlide, nNum)
		parts["[Content_Types].xml"] = addContentTypeOverride(parts["[Content_Types].xml"], "/"+notesPart, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
	}
	sRels.WriteString(`</Relationships>`)
	parts[slideRelsPart] = []byte(sRels.String())

	presPart := "ppt/presentation.xml"
	if r, ok := pkg.relOfType("", relOfficeDocument); ok {
		presPart = r.Target
	}
	dir, base := path.Split(presPart)
	presRelsPart := dir + "_rels/" + base + ".rels"
	newRId := nextRelID(parts[presRelsPart])
	parts[presRelsPart] = appendRelationshipWithID(parts[presRelsPart], newRId, relSlide, fmt.Sprintf("slides/slide%d.xml", nextNum))
	parts[presPart] = appendSlideID(parts[presPart], newRId)
	parts["[Content_Types].xml"] = addContentTypeOverride(parts["[Content_Types].xml"], "/"+slidePart, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")

	if err := writeZipAtomically(deckPath, parts); err != nil {
		return 0, err
	}
	return len(slideParts) + 1, nil
}

// DeleteSlides removes the given 1-based slide numbers from presentation.xml.
func DeleteSlides(deckPath string, slides []int) (int, error) {
	parts, pkg, slideParts, err := loadZipParts(deckPath)
	if err != nil {
		return 0, err
	}
	if len(slides) == 0 {
		return 0, fmt.Errorf("slides is required for delete_slide")
	}
	toDelete := map[int]bool{}
	for _, n := range slides {
		if n < 1 || n > len(slideParts) {
			return 0, fmt.Errorf("slide %d out of range (deck has %d slides)", n, len(slideParts))
		}
		toDelete[n] = true
	}
	if len(toDelete) >= len(slideParts) {
		return 0, fmt.Errorf("cannot delete all slides from a presentation")
	}

	presPart := "ppt/presentation.xml"
	if r, ok := pkg.relOfType("", relOfficeDocument); ok {
		presPart = r.Target
	}
	updated, removed := removeSlideIDs(parts[presPart], toDelete)
	parts[presPart] = updated
	if err := writeZipAtomically(deckPath, parts); err != nil {
		return 0, err
	}
	return removed, nil
}

func loadZipParts(deckPath string) (map[string][]byte, *opc, []string, error) {
	raw, err := os.ReadFile(deckPath)
	if err != nil {
		return nil, nil, nil, err
	}
	pkg, err := openOPC(raw)
	if err != nil {
		return nil, nil, nil, err
	}
	parts := make(map[string][]byte, len(pkg.files))
	for name, f := range pkg.files {
		rc, err := f.Open()
		if err != nil {
			return nil, nil, nil, err
		}
		b, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			return nil, nil, nil, err
		}
		parts[name] = b
	}
	presPart := "ppt/presentation.xml"
	if r, ok := pkg.relOfType("", relOfficeDocument); ok {
		presPart = r.Target
	}
	presDoc, err := pkg.xml(presPart)
	if err != nil {
		return nil, nil, nil, err
	}
	presRels, err := pkg.relsOf(presPart)
	if err != nil {
		return nil, nil, nil, err
	}
	var slideParts []string
	if lst := presDoc.child("sldIdLst"); lst != nil {
		for _, id := range lst.children("sldId") {
			for _, at := range id.Attr {
				if at.Name.Local == "id" && at.Name.Space != "" {
					if r, ok := presRels[at.Value]; ok {
						slideParts = append(slideParts, r.Target)
					}
				}
			}
		}
	}
	return parts, pkg, slideParts, nil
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

func slideSelectionSet(slides []int, total int) map[int]bool {
	m := map[int]bool{}
	if len(slides) == 0 {
		for i := 1; i <= total; i++ {
			m[i] = true
		}
		return m
	}
	for _, s := range slides {
		m[s] = true
	}
	return m
}

var (
	reDrawingParagraph = regexp.MustCompile(`(?s)<a:p(?:\s[^>]*)?>.*?</a:p>`)
	reDrawingTextRun   = regexp.MustCompile(`(?s)(<a:t(?:\s[^>]*)?>)(.*?)(</a:t>)`)
)

func replaceInDrawingXML(data []byte, query, replacement string, re *regexp.Regexp, slideNum int, where string) ([]byte, []ReplaceMatch) {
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
	updated := reDrawingParagraph.ReplaceAllStringFunc(string(data), func(para string) string {
		subs := reDrawingTextRun.FindAllStringSubmatchIndex(para, -1)
		if len(subs) == 0 {
			return para
		}
		anyRunChanged := false
		var out strings.Builder
		last := 0
		for _, loc := range subs {
			inner := xmlUnescapeText(para[loc[4]:loc[5]])
			if rep, ok := apply(inner); ok {
				anyRunChanged = true
				matches = append(matches, ReplaceMatch{Slide: slideNum, Where: where, Before: inner, After: rep})
				out.WriteString(para[last:loc[4]])
				out.WriteString(xmlEscapeText(rep))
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
			full.WriteString(xmlUnescapeText(para[loc[4]:loc[5]]))
		}
		orig := full.String()
		rep, ok := apply(orig)
		if !ok {
			return para
		}
		matches = append(matches, ReplaceMatch{Slide: slideNum, Where: where, Before: orig, After: rep})
		var rebuilt strings.Builder
		pos := 0
		for i, loc := range subs {
			rebuilt.WriteString(para[pos:loc[4]])
			if i == 0 {
				rebuilt.WriteString(xmlEscapeText(rep))
			}
			pos = loc[5]
		}
		rebuilt.WriteString(para[pos:])
		return rebuilt.String()
	})
	return []byte(updated), matches
}

var (
	reGraphicFrame = regexp.MustCompile(`(?s)<p:graphicFrame\b[^>]*>.*?</p:graphicFrame>`)
	reTableTag     = regexp.MustCompile(`(?s)<a:tbl\b[^>]*>.*?</a:tbl>`)
	reTableRow     = regexp.MustCompile(`(?s)<a:tr\b[^>]*>.*?</a:tr>`)
	reTableCell    = regexp.MustCompile(`(?s)<a:tc\b[^>]*>.*?</a:tc>`)
	reCNvPrName    = regexp.MustCompile(`<p:cNvPr\b[^>]*\bname="([^"]*)"`)
)

func updateTableInSlideXML(data []byte, tableIndex int, tableName string, startRow, startCol int, values [][]string) ([]byte, int, error) {
	if tableIndex <= 0 {
		tableIndex = 1
	}
	foundIdx := 0
	matched := false
	cellsChanged := 0

	updated := reGraphicFrame.ReplaceAllStringFunc(string(data), func(frame string) string {
		if !reTableTag.MatchString(frame) {
			return frame
		}
		foundIdx++
		if matched {
			return frame
		}
		if tableName != "" {
			m := reCNvPrName.FindStringSubmatch(frame)
			if m == nil || !strings.EqualFold(xmlUnescapeText(m[1]), tableName) {
				return frame
			}
		} else if foundIdx != tableIndex {
			return frame
		}
		matched = true
		return reTableTag.ReplaceAllStringFunc(frame, func(tbl string) string {
			rIdx := 0
			return reTableRow.ReplaceAllStringFunc(tbl, func(row string) string {
				curRow := rIdx
				rIdx++
				vi := curRow - startRow
				if vi < 0 || vi >= len(values) {
					return row
				}
				cIdx := 0
				return reTableCell.ReplaceAllStringFunc(row, func(cell string) string {
					curCol := cIdx
					cIdx++
					vj := curCol - startCol
					if vj < 0 || vj >= len(values[vi]) {
						return cell
					}
					cellsChanged++
					return setCellTextXML(cell, values[vi][vj])
				})
			})
		})
	})
	if !matched {
		if foundIdx == 0 {
			return nil, 0, fmt.Errorf("slide has no tables")
		}
		if tableName != "" {
			return nil, 0, fmt.Errorf("table %q not found on slide", tableName)
		}
		return nil, 0, fmt.Errorf("tableIndex %d out of range (slide has %d table(s))", tableIndex, foundIdx)
	}
	return []byte(updated), cellsChanged, nil
}

func setCellTextXML(cellXML, text string) string {
	locs := reDrawingTextRun.FindAllStringSubmatchIndex(cellXML, -1)
	if len(locs) > 0 {
		var b strings.Builder
		pos := 0
		for i, loc := range locs {
			b.WriteString(cellXML[pos:loc[4]])
			if i == 0 {
				b.WriteString(xmlEscapeText(text))
			}
			pos = loc[5]
		}
		b.WriteString(cellXML[pos:])
		return b.String()
	}
	if idx := strings.Index(cellXML, "<a:p/>"); idx >= 0 {
		return cellXML[:idx] + "<a:p><a:r><a:t>" + xmlEscapeText(text) + "</a:t></a:r></a:p>" + cellXML[idx+6:]
	}
	if idx := strings.Index(cellXML, "</a:p>"); idx >= 0 {
		return cellXML[:idx] + "<a:r><a:t>" + xmlEscapeText(text) + "</a:t></a:r>" + cellXML[idx:]
	}
	return cellXML
}

func isSummaryLabel(s string) bool {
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

func isNumericText(s string) bool {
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

func buildNotesXML(notes string) []byte {
	var paras strings.Builder
	for _, line := range strings.Split(notes, "\n") {
		fmt.Fprintf(&paras, `<a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>%s</a:t></a:r></a:p>`, xmlEscapeText(line))
	}
	return []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`, paras.String()))
}

func nextPartNumber(parts map[string][]byte, prefix, suffix string) int {
	best := 0
	for name := range parts {
		if strings.HasPrefix(name, prefix) && strings.HasSuffix(name, suffix) {
			mid := strings.TrimSuffix(strings.TrimPrefix(name, prefix), suffix)
			if n, err := strconv.Atoi(mid); err == nil && n > best {
				best = n
			}
		}
	}
	return best + 1
}

var reRelIDNum = regexp.MustCompile(`\bId="rId(\d+)"`)

func nextRelID(relsXML []byte) string {
	best := 0
	for _, m := range reRelIDNum.FindAllSubmatch(relsXML, -1) {
		if n, err := strconv.Atoi(string(m[1])); err == nil && n > best {
			best = n
		}
	}
	return fmt.Sprintf("rId%d", best+1)
}

func appendRelationship(relsXML []byte, relType, target string) []byte {
	return appendRelationshipWithID(relsXML, nextRelID(relsXML), relType, target)
}

func appendRelationshipWithID(relsXML []byte, id, relType, target string) []byte {
	entry := fmt.Sprintf(`  <Relationship Id="%s" Type="%s" Target="%s"/>`+"\n", id, xmlEscapeAttr(relType), xmlEscapeAttr(target))
	s := string(relsXML)
	if idx := strings.LastIndex(s, "</Relationships>"); idx >= 0 {
		return []byte(s[:idx] + entry + s[idx:])
	}
	return []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
` + entry + `</Relationships>`)
}

func addContentTypeOverride(ctXML []byte, partName, contentType string) []byte {
	s := string(ctXML)
	if strings.Contains(s, `PartName="`+partName+`"`) {
		return ctXML
	}
	entry := fmt.Sprintf(`  <Override PartName="%s" ContentType="%s"/>`+"\n", xmlEscapeAttr(partName), xmlEscapeAttr(contentType))
	if idx := strings.LastIndex(s, "</Types>"); idx >= 0 {
		return []byte(s[:idx] + entry + s[idx:])
	}
	return ctXML
}

var reSlideIDAttr = regexp.MustCompile(`<p:sldId\b[^>]*\bid="(\d+)"`)

func appendSlideID(presXML []byte, rId string) []byte {
	s := string(presXML)
	maxID := 255
	for _, m := range reSlideIDAttr.FindAllStringSubmatch(s, -1) {
		if n, err := strconv.Atoi(m[1]); err == nil && n > maxID {
			maxID = n
		}
	}
	tag := fmt.Sprintf(`    <p:sldId id="%d" r:id="%s"/>`+"\n", maxID+1, rId)
	if idx := strings.LastIndex(s, "</p:sldIdLst>"); idx >= 0 {
		return []byte(s[:idx] + tag + s[idx:])
	}
	if idx := strings.Index(s, "</p:presentation>"); idx >= 0 {
		return []byte(s[:idx] + "<p:sldIdLst>\n" + tag + "</p:sldIdLst>\n" + s[idx:])
	}
	return presXML
}

var reSldIDElement = regexp.MustCompile(`<p:sldId\b[^>]*/>`)

func removeSlideIDs(presXML []byte, toDelete map[int]bool) ([]byte, int) {
	n := 0
	removed := 0
	out := reSldIDElement.ReplaceAllStringFunc(string(presXML), func(elem string) string {
		n++
		if toDelete[n] {
			removed++
			return ""
		}
		return elem
	})
	return []byte(out), removed
}

func xmlEscapeText(s string) string {
	var b bytes.Buffer
	_ = xml.EscapeText(&b, []byte(s))
	return b.String()
}

func xmlEscapeAttr(s string) string { return xmlEscapeText(s) }

func xmlUnescapeText(s string) string {
	var out string
	dec := xml.NewDecoder(strings.NewReader("<x>" + s + "</x>"))
	if err := dec.Decode(&out); err != nil {
		return s
	}
	return out
}
