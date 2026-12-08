// Package kit creates a company template kit from a brand specification: a
// PowerPoint template with a real slide master and named, slotted layouts; a
// Word template with a full style sheet, table styles, numbering, header and
// footer; and an Excel template with named cell styles. All three share one
// DrawingML theme and one brand mark, so a colour or font changed in the
// theme changes everywhere.
//
// It also fills templates by semantic slot name. Slot names come from package
// dna's audit of the template, so filling works on any company template, not
// only on ones this package made.
package kit

import (
	"encoding/xml"
	"fmt"
	"strings"

	"office-mcp/internal/dna"
)

// Tokens is the brand spec flattened into what the builders need.
type Tokens struct {
	Name, Tagline, Footer                                      string
	Ground, Surface, SurfaceAlt, Rule, Ink, Muted              string
	Accent, AccentDeep, AccentSoft, Dark, OnDark, AccentOnDark string
	Positive, Warning, Negative, Input                         string
	Display, Body, Serif, Mono                                 string
	Spec                                                       dna.Spec
}

func bare(hex string) string { return strings.ToUpper(strings.TrimPrefix(hex, "#")) }

// NewTokens flattens a spec. Colours are stored without the leading '#'.
func NewTokens(s dna.Spec) Tokens {
	c := func(role, fallback string) string {
		if h := s.Color(role); h != "" {
			return bare(h)
		}
		return fallback
	}
	t := Tokens{Name: s.Name, Tagline: s.Tagline, Footer: s.Footer, Spec: s,
		Ground: c("ground", "FFFFFF"), Surface: c("surface", "F3F7FD"), SurfaceAlt: c("surfaceAlt", "E6EEFC"), Rule: c("rule", "CED9F3"),
		Ink: c("ink", "0F172A"), Muted: c("inkMuted", "475569"), Accent: c("accent", "1E40AF"), AccentDeep: c("accentDeep", "0D1F59"),
		AccentSoft: c("accentSoft", "3B82F6"), Dark: c("darkGround", "09153D"), OnDark: c("inkOnDark", "FFFFFF"), AccentOnDark: c("accentOnDark", "93C5FD"),
		Positive: c("positive", "16A34A"), Warning: c("warning", "D97706"), Negative: c("negative", "DC2626"), Input: c("input", "1E40AF"),
		Display: s.Font("display").Office, Body: s.Font("body").Office, Serif: s.Font("serif").Office, Mono: s.Font("mono").Office,
	}
	if t.Name == "" {
		t.Name = "Company"
	}
	if t.Footer == "" {
		t.Footer = t.Name
	}
	return t
}

func esc(s string) string {
	var b strings.Builder
	_ = xml.EscapeText(&b, []byte(s))
	return b.String()
}

// colorName turns an evidence string such as "--cobalt-night, referenced..."
// into "Cobalt Night" for the theme's custom colour list.
func colorName(c dna.ColorToken) string {
	if len(c.Evidence) > 0 && strings.HasPrefix(c.Evidence[0], "--") {
		raw := strings.TrimPrefix(strings.SplitN(c.Evidence[0], ",", 2)[0], "--")
		words := strings.Fields(strings.ReplaceAll(raw, "-", " "))
		for i, w := range words {
			words[i] = strings.ToUpper(w[:1]) + w[1:]
		}
		return strings.Join(words, " ")
	}
	return strings.ToUpper(c.Role[:1]) + c.Role[1:]
}

// themeXML is the DrawingML theme shared by all three templates. The twelve
// scheme slots carry the brand so that charts, SmartArt and the colour picker
// are on-brand without any direct formatting.
func themeXML(t Tokens) string {
	var cust strings.Builder
	for _, c := range t.Spec.Colors {
		fmt.Fprintf(&cust, `<a:custClr name="%s"><a:srgbClr val="%s"/></a:custClr>`, esc(colorName(c)), bare(c.Hex))
	}
	custLst := ""
	if cust.Len() > 0 {
		custLst = "<a:custClrLst>" + cust.String() + "</a:custClrLst>"
	}
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="` + esc(t.Name) + `"><a:themeElements>` +
		`<a:clrScheme name="` + esc(t.Name) + `">` +
		`<a:dk1><a:srgbClr val="` + t.Ink + `"/></a:dk1><a:lt1><a:srgbClr val="` + t.Ground + `"/></a:lt1>` +
		`<a:dk2><a:srgbClr val="` + t.AccentDeep + `"/></a:dk2><a:lt2><a:srgbClr val="` + t.Surface + `"/></a:lt2>` +
		`<a:accent1><a:srgbClr val="` + t.Accent + `"/></a:accent1><a:accent2><a:srgbClr val="` + t.AccentSoft + `"/></a:accent2>` +
		`<a:accent3><a:srgbClr val="` + t.AccentOnDark + `"/></a:accent3><a:accent4><a:srgbClr val="` + t.Positive + `"/></a:accent4>` +
		`<a:accent5><a:srgbClr val="` + t.Warning + `"/></a:accent5><a:accent6><a:srgbClr val="` + t.Negative + `"/></a:accent6>` +
		`<a:hlink><a:srgbClr val="` + t.Accent + `"/></a:hlink><a:folHlink><a:srgbClr val="` + t.Muted + `"/></a:folHlink></a:clrScheme>` +
		`<a:fontScheme name="` + esc(t.Name) + `"><a:majorFont><a:latin typeface="` + esc(t.Display) + `"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
		`<a:minorFont><a:latin typeface="` + esc(t.Body) + `"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
		`<a:fmtScheme name="Flat"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
		`<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>` +
		`<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>` +
		`<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:lnStyleLst>` +
		`<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
		`<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>` +
		`</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/>` + custLst + `</a:theme>`
}
