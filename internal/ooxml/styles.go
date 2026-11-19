package ooxml

import (
	"fmt"
	"io"
	"strconv"
	"strings"
	"sync"

	"office-mcp/internal/excel"
)

// StyleSheet is styles.xml resolved for drawing: one CellFormat per cellXfs
// entry (the s attribute of a cell), with every theme, tinted and indexed
// colour already turned into #RRGGBB.
type StyleSheet struct {
	// Formats is indexed by xf; Formats[0] is the workbook default.
	Formats []excel.CellFormat
}

// Format returns the format of xf index i, falling back to the default for an
// index styles.xml does not define.
func (s *StyleSheet) Format(i int) excel.CellFormat {
	if i >= 0 && i < len(s.Formats) {
		return s.Formats[i]
	}
	return s.Formats[0]
}

type styleCache struct {
	once  sync.Once
	sheet *StyleSheet
	err   error
}

// StyleSheet reads and resolves styles.xml and the theme, once per package.
func (p *Package) StyleSheet() (*StyleSheet, error) {
	c := &p.styles
	c.once.Do(func() { c.sheet, c.err = p.readStyleSheet() })
	return c.sheet, c.err
}

type xmlFlag struct {
	Val *string `xml:"val,attr"`
}

// on reads a boolean property element such as <b/>, which is true when present
// unless val says otherwise.
func (f *xmlFlag) on() bool { return f != nil && (f.Val == nil || attrTrue(*f.Val)) }

type xmlFont struct {
	Name struct {
		Val string `xml:"val,attr"`
	} `xml:"name"`
	Size struct {
		Val float64 `xml:"val,attr"`
	} `xml:"sz"`
	Color     *xmlColor `xml:"color"`
	Bold      *xmlFlag  `xml:"b"`
	Italic    *xmlFlag  `xml:"i"`
	Strike    *xmlFlag  `xml:"strike"`
	Underline *xmlFlag  `xml:"u"`
}

type xmlFill struct {
	Pattern *struct {
		Type string    `xml:"patternType,attr"`
		Fg   *xmlColor `xml:"fgColor"`
		Bg   *xmlColor `xml:"bgColor"`
	} `xml:"patternFill"`
	Gradient *struct {
		Stops []struct {
			Color xmlColor `xml:"color"`
		} `xml:"stop"`
	} `xml:"gradientFill"`
}

type xmlEdge struct {
	Style string    `xml:"style,attr"`
	Color *xmlColor `xml:"color"`
}

type xmlBorder struct {
	Left   *xmlEdge `xml:"left"`
	Start  *xmlEdge `xml:"start"`
	Top    *xmlEdge `xml:"top"`
	Right  *xmlEdge `xml:"right"`
	End    *xmlEdge `xml:"end"`
	Bottom *xmlEdge `xml:"bottom"`
}

type xmlXf struct {
	FontID    int `xml:"fontId,attr"`
	FillID    int `xml:"fillId,attr"`
	BorderID  int `xml:"borderId,attr"`
	Alignment *struct {
		Horizontal string `xml:"horizontal,attr"`
		Vertical   string `xml:"vertical,attr"`
		Wrap       string `xml:"wrapText,attr"`
		Indent     int    `xml:"indent,attr"`
	} `xml:"alignment"`
}

type xmlStyleSheet struct {
	Fonts   []xmlFont   `xml:"fonts>font"`
	Fills   []xmlFill   `xml:"fills>fill"`
	Borders []xmlBorder `xml:"borders>border"`
	CellXfs []xmlXf     `xml:"cellXfs>xf"`
	Indexed []struct {
		RGB string `xml:"rgb,attr"`
	} `xml:"colors>indexedColors>rgbColor"`
}

func (p *Package) readStyleSheet() (*StyleSheet, error) {
	pal := &palette{theme: defaultTheme, indexed: defaultIndexed}
	if data, err := p.readPart(p.themePart()); err == nil {
		pal.theme, _ = readTheme(data)
	}
	var doc xmlStyleSheet
	if err := unmarshalPart(p.files, "xl/styles.xml", &doc); err != nil {
		if _, ok := p.files["xl/styles.xml"]; ok {
			return nil, fmt.Errorf("styles.xml: %w", err)
		}
	}
	if len(doc.Indexed) > 0 {
		pal.indexed = make([]string, len(doc.Indexed))
		for i, c := range doc.Indexed {
			pal.indexed[i] = c.RGB
			if len(c.RGB) == 8 {
				pal.indexed[i] = c.RGB[2:]
			}
		}
	}
	formats := make([]excel.CellFormat, max(1, len(doc.CellXfs)))
	for i, xf := range doc.CellXfs {
		formats[i] = resolveXf(&doc, xf, pal)
	}
	if len(doc.CellXfs) == 0 {
		formats[0] = excel.CellFormat{FontName: "Calibri", FontSize: 11, HAlign: "general", VAlign: "bottom"}
	}
	return &StyleSheet{Formats: formats}, nil
}

// themePart finds the theme through the workbook's relationships, falling back
// to the conventional name.
func (p *Package) themePart() string {
	if rels, err := readRels(p.files, "xl/_rels/workbook.xml.rels"); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/theme") {
				return resolveRelativePath("xl/workbook.xml", r.Target)
			}
		}
	}
	return "xl/theme/theme1.xml"
}

func (p *Package) readPart(part string) ([]byte, error) {
	rc, err := p.open(part)
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	return io.ReadAll(rc)
}

func resolveXf(doc *xmlStyleSheet, xf xmlXf, pal *palette) excel.CellFormat {
	f := excel.CellFormat{HAlign: "general", VAlign: "bottom"}
	if xf.FontID >= 0 && xf.FontID < len(doc.Fonts) {
		font := &doc.Fonts[xf.FontID]
		f.FontName = font.Name.Val
		f.FontSize = font.Size.Val
		f.FontColor = pal.resolve(font.Color)
		f.Bold, f.Italic, f.Strike = font.Bold.on(), font.Italic.on(), font.Strike.on()
		f.Underline = font.Underline != nil && (font.Underline.Val == nil || *font.Underline.Val != "none")
	}
	if xf.FillID >= 0 && xf.FillID < len(doc.Fills) {
		f.Fill = fillColor(&doc.Fills[xf.FillID], pal)
	}
	if xf.BorderID >= 0 && xf.BorderID < len(doc.Borders) {
		b := &doc.Borders[xf.BorderID]
		f.Borders = [4]excel.Edge{
			edge(firstEdge(b.Left, b.Start), pal),
			edge(b.Top, pal),
			edge(firstEdge(b.Right, b.End), pal),
			edge(b.Bottom, pal),
		}
	}
	if a := xf.Alignment; a != nil {
		f.HAlign = horizontal(a.Horizontal)
		f.VAlign = vertical(a.Vertical)
		f.Wrap = attrTrue(a.Wrap)
		f.Indent = a.Indent
	}
	return f
}

// fillColor reduces a fill to the one colour a renderer paints. Patterned
// fills other than solid are drawn as their foreground at half strength,
// which is what they average to on screen.
func fillColor(fill *xmlFill, pal *palette) string {
	if g := fill.Gradient; g != nil && len(g.Stops) > 0 {
		return pal.resolve(&g.Stops[0].Color)
	}
	pf := fill.Pattern
	if pf == nil || pf.Type == "" || pf.Type == "none" {
		return ""
	}
	fg := pal.resolve(pf.Fg)
	if pf.Type == "solid" || fg == "" {
		return fg
	}
	bg := pal.resolve(pf.Bg)
	if bg == "" {
		bg = "#FFFFFF"
	}
	return mixHex(fg, bg)
}

func mixHex(a, b string) string {
	pa, err1 := strconv.ParseUint(a[1:], 16, 32)
	pb, err2 := strconv.ParseUint(b[1:], 16, 32)
	if err1 != nil || err2 != nil {
		return a
	}
	var out uint64
	for shift := 0; shift <= 16; shift += 8 {
		out |= (((pa>>shift)&0xFF + (pb>>shift)&0xFF) / 2) << shift
	}
	return fmt.Sprintf("#%06X", out)
}

func firstEdge(a, b *xmlEdge) *xmlEdge {
	if a != nil && a.Style != "" {
		return a
	}
	return b
}

func edge(e *xmlEdge, pal *palette) excel.Edge {
	if e == nil || e.Style == "" || e.Style == "none" {
		return excel.Edge{}
	}
	return excel.Edge{Style: e.Style, Color: pal.resolve(e.Color)}
}

func horizontal(h string) string {
	switch h {
	case "", "general":
		return "general"
	case "centerContinuous", "distributed":
		return "center"
	}
	return h
}

func vertical(v string) string {
	switch v {
	case "", "bottom":
		return "bottom"
	case "top":
		return "top"
	}
	return "center" // center, justify, distributed
}
