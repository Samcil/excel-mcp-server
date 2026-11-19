package ooxml

import (
	"encoding/xml"
	"fmt"
	"math"
	"strings"
)

// xmlColor is a CT_Color: a colour given as ARGB, a theme slot, a legacy
// palette index or "automatic", optionally lightened or darkened by tint.
type xmlColor struct {
	RGB     string  `xml:"rgb,attr"`
	Theme   *int    `xml:"theme,attr"`
	Indexed *int    `xml:"indexed,attr"`
	Auto    string  `xml:"auto,attr"`
	Tint    float64 `xml:"tint,attr"`
}

// palette resolves colour references to "#RRGGBB" for one workbook.
type palette struct {
	theme   [12]string // by theme index, already in Excel's index order
	indexed []string
}

// resolve returns c as "#RRGGBB", or "" when c is absent or automatic.
func (p *palette) resolve(c *xmlColor) string {
	if c == nil || attrTrue(c.Auto) {
		return ""
	}
	var hex string
	switch {
	case c.RGB != "":
		hex = c.RGB
		if len(hex) == 8 { // ARGB; Excel ignores the alpha byte for cells
			hex = hex[2:]
		}
	case c.Theme != nil:
		if *c.Theme < 0 || *c.Theme >= len(p.theme) {
			return ""
		}
		hex = p.theme[*c.Theme]
	case c.Indexed != nil:
		i := *c.Indexed
		if i < 0 || i >= len(p.indexed) {
			return "" // 64 and 65 are the system foreground and background
		}
		hex = p.indexed[i]
	default:
		return ""
	}
	if len(hex) != 6 {
		return ""
	}
	hex = strings.ToUpper(hex)
	if c.Tint != 0 {
		hex = applyTint(hex, c.Tint)
	}
	return "#" + hex
}

// applyTint lightens (tint > 0) or darkens (tint < 0) an RRGGBB colour the way
// Excel does: in HLS space, moving luminance towards white or black.
func applyTint(hex string, tint float64) string {
	var r, g, b uint8
	if _, err := fmt.Sscanf(hex, "%02X%02X%02X", &r, &g, &b); err != nil {
		return hex
	}
	h, l, s := rgbToHLS(float64(r)/255, float64(g)/255, float64(b)/255)
	if tint < 0 {
		l *= 1 + tint
	} else {
		l = l*(1-tint) + tint
	}
	rf, gf, bf := hlsToRGB(h, l, s)
	return fmt.Sprintf("%02X%02X%02X", to255(rf), to255(gf), to255(bf))
}

func to255(v float64) uint8 { return uint8(math.Round(math.Max(0, math.Min(1, v)) * 255)) }

func rgbToHLS(r, g, b float64) (h, l, s float64) {
	hi, lo := math.Max(r, math.Max(g, b)), math.Min(r, math.Min(g, b))
	l = (hi + lo) / 2
	if hi == lo {
		return 0, l, 0
	}
	d := hi - lo
	if l > 0.5 {
		s = d / (2 - hi - lo)
	} else {
		s = d / (hi + lo)
	}
	switch hi {
	case r:
		h = (g - b) / d
		if g < b {
			h += 6
		}
	case g:
		h = (b-r)/d + 2
	default:
		h = (r-g)/d + 4
	}
	return h / 6, l, s
}

func hlsToRGB(h, l, s float64) (r, g, b float64) {
	if s == 0 {
		return l, l, l
	}
	var q float64
	if l < 0.5 {
		q = l * (1 + s)
	} else {
		q = l + s - l*s
	}
	p := 2*l - q
	return hueToRGB(p, q, h+1.0/3), hueToRGB(p, q, h), hueToRGB(p, q, h-1.0/3)
}

func hueToRGB(p, q, t float64) float64 {
	if t < 0 {
		t++
	}
	if t > 1 {
		t--
	}
	switch {
	case t < 1.0/6:
		return p + (q-p)*6*t
	case t < 0.5:
		return q
	case t < 2.0/3:
		return p + (q-p)*(2.0/3-t)*6
	}
	return p
}

// defaultTheme is the Office 2013-2022 colour scheme, for a package without a
// theme part, in Excel's theme-index order (see readTheme).
var defaultTheme = [12]string{
	"FFFFFF", "000000", "E7E6E6", "44546A",
	"4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47",
	"0563C1", "954F72",
}

// defaultIndexed is the legacy 64-colour palette that indexed="n" refers to
// unless styles.xml overrides it with <indexedColors>.
var defaultIndexed = []string{
	"000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
	"000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
	"800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
	"9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
	"000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
	"00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
	"3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
	"003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
}

type xmlSchemeColor struct {
	SRGB *struct {
		Val string `xml:"val,attr"`
	} `xml:"srgbClr"`
	Sys *struct {
		LastClr string `xml:"lastClr,attr"`
	} `xml:"sysClr"`
}

func (c xmlSchemeColor) hex() string {
	switch {
	case c.SRGB != nil:
		return c.SRGB.Val
	case c.Sys != nil:
		return c.Sys.LastClr
	}
	return ""
}

// readTheme returns the theme's colours by SpreadsheetML theme index.
//
// The index order is not the order of <a:clrScheme>: Excel swaps the first two
// pairs, so theme="0" is lt1 (white, "Background 1") and theme="1" is dk1
// (black, "Text 1"). That is why default fonts say theme="1" and are black.
func readTheme(data []byte) ([12]string, error) {
	var doc struct {
		Elements struct {
			Scheme struct {
				Dk1      xmlSchemeColor `xml:"dk1"`
				Lt1      xmlSchemeColor `xml:"lt1"`
				Dk2      xmlSchemeColor `xml:"dk2"`
				Lt2      xmlSchemeColor `xml:"lt2"`
				Accent1  xmlSchemeColor `xml:"accent1"`
				Accent2  xmlSchemeColor `xml:"accent2"`
				Accent3  xmlSchemeColor `xml:"accent3"`
				Accent4  xmlSchemeColor `xml:"accent4"`
				Accent5  xmlSchemeColor `xml:"accent5"`
				Accent6  xmlSchemeColor `xml:"accent6"`
				Hlink    xmlSchemeColor `xml:"hlink"`
				FolHlink xmlSchemeColor `xml:"folHlink"`
			} `xml:"clrScheme"`
		} `xml:"themeElements"`
	}
	if err := xml.Unmarshal(data, &doc); err != nil {
		return defaultTheme, err
	}
	s := doc.Elements.Scheme
	out := [12]string{
		s.Lt1.hex(), s.Dk1.hex(), s.Lt2.hex(), s.Dk2.hex(),
		s.Accent1.hex(), s.Accent2.hex(), s.Accent3.hex(), s.Accent4.hex(), s.Accent5.hex(), s.Accent6.hex(),
		s.Hlink.hex(), s.FolHlink.hex(),
	}
	for i, h := range out {
		if len(h) != 6 {
			out[i] = defaultTheme[i]
		}
	}
	return out, nil
}
