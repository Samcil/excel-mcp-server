package docx

import (
	"fmt"
	"strconv"
	"strings"

	"office-mcp/internal/brand"
)

// ChartSeries describes one data series for a native editable Word OOXML chart.
type ChartSeries struct {
	Name   string    `json:"name"`
	Values []float64 `json:"values"`
	Color  string    `json:"color,omitempty"` // optional #RRGGBB override
}

// ChartSpec describes a native editable OOXML chart (<c:chartSpace>) embedded
// in a Word (.docx) document as word/charts/chartN.xml.
type ChartSpec struct {
	Type        string        `json:"type"` // column, stacked_column, bar, line
	Title       string        `json:"title,omitempty"`
	Categories  []string      `json:"categories"`
	Series      []ChartSeries `json:"series"`
	ValueFormat string        `json:"valueFormat,omitempty"`
	ShowLegend  *bool         `json:"showLegend,omitempty"`
	ShowLabels  *bool         `json:"showLabels,omitempty"`
}

func buildWordChartXML(ch *ChartSpec, bk brand.BrandKit) []byte {
	bk.Normalize()
	inkHex := brand.HexBare(bk.Palette.Ink)
	mutedHex := brand.HexBare(bk.Palette.InkMuted)
	gridHex := brand.HexBare(bk.Palette.Rule)
	fDisplay := xmlEscape(bk.EffectiveFont("display", false))
	fBody := xmlEscape(bk.EffectiveFont("body", false))

	palette := []string{
		brand.HexBare(bk.Palette.Accent),
		brand.HexBare(bk.Palette.AccentDeep),
		brand.HexBare(bk.Palette.AccentSoft),
		brand.HexBare(bk.Palette.CrossGreen),
		brand.HexBare(bk.Palette.WarnAmber),
	}
	valFmt := ch.ValueFormat
	if strings.TrimSpace(valFmt) == "" {
		valFmt = "#,##0.0"
	}
	showLegend := len(ch.Series) > 1
	if ch.ShowLegend != nil {
		showLegend = *ch.ShowLegend
	}
	showLabels := len(ch.Series) == 1
	if ch.ShowLabels != nil {
		showLabels = *ch.ShowLabels
	}

	var b strings.Builder
	b.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n")
	b.WriteString(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`)
	b.WriteString(`<c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/>`)
	b.WriteString(`<c:chart>`)
	if strings.TrimSpace(ch.Title) != "" {
		fmt.Fprintf(&b, `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1100" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr><a:r><a:rPr lang="en-US" sz="1100" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`,
			inkHex, fDisplay, inkHex, fDisplay, xmlEscape(ch.Title))
	} else {
		b.WriteString(`<c:autoTitleDeleted val="1"/>`)
	}
	b.WriteString(`<c:plotArea><c:layout/>`)

	catXML := func() string {
		var cb strings.Builder
		fmt.Fprintf(&cb, `<c:cat><c:strRef><c:strCache><c:ptCount val="%d"/>`, len(ch.Categories))
		for i, c := range ch.Categories {
			fmt.Fprintf(&cb, `<c:pt idx="%d"><c:v>%s</c:v></c:pt>`, i, xmlEscape(c))
		}
		cb.WriteString(`</c:strCache></c:strRef></c:cat>`)
		return cb.String()
	}()

	writeSeries := func(idx int, ser ChartSeries, isLine bool) {
		colHex := palette[idx%len(palette)]
		if strings.TrimSpace(ser.Color) != "" {
			colHex = brand.HexBare(ser.Color)
		}
		fmt.Fprintf(&b, `<c:ser><c:idx val="%d"/><c:order val="%d"/><c:tx><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>%s</c:v></c:pt></c:strCache></c:strRef></c:tx>`,
			idx, idx, xmlEscape(ser.Name))
		if isLine {
			fmt.Fprintf(&b, `<c:spPr><a:ln w="25400" cap="rnd"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr>`, colHex)
			fmt.Fprintf(&b, `<c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:marker>`, colHex)
		} else {
			fmt.Fprintf(&b, `<c:spPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>`, colHex)
		}
		if showLabels {
			fmt.Fprintf(&b, `<c:dLbls><c:numFmt formatCode="%s" sourceLinked="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr></a:p></c:txPr><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>`,
				xmlEscape(valFmt), inkHex, fBody)
		}
		b.WriteString(catXML)
		fmt.Fprintf(&b, `<c:val><c:numRef><c:numCache><c:formatCode>%s</c:formatCode><c:ptCount val="%d"/>`, xmlEscape(valFmt), len(ser.Values))
		for i, v := range ser.Values {
			fmt.Fprintf(&b, `<c:pt idx="%d"><c:v>%s</c:v></c:pt>`, i, strconv.FormatFloat(v, 'f', -1, 64))
		}
		b.WriteString(`</c:numCache></c:numRef></c:val></c:ser>`)
	}

	catAxID, valAxID := 1001, 1002
	kind := strings.ToLower(strings.TrimSpace(ch.Type))
	switch kind {
	case "line":
		b.WriteString(`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>`)
		for i, ser := range ch.Series {
			writeSeries(i, ser, true)
		}
		fmt.Fprintf(&b, `<c:marker val="1"/><c:smooth val="0"/><c:axId val="%d"/><c:axId val="%d"/></c:lineChart>`, catAxID, valAxID)
	case "bar":
		b.WriteString(`<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>`)
		for i, ser := range ch.Series {
			writeSeries(i, ser, false)
		}
		fmt.Fprintf(&b, `<c:gapWidth val="85"/><c:axId val="%d"/><c:axId val="%d"/></c:barChart>`, catAxID, valAxID)
	case "stacked_column":
		b.WriteString(`<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors val="0"/>`)
		for i, ser := range ch.Series {
			writeSeries(i, ser, false)
		}
		fmt.Fprintf(&b, `<c:gapWidth val="80"/><c:overlap val="100"/><c:axId val="%d"/><c:axId val="%d"/></c:barChart>`, catAxID, valAxID)
	default:
		b.WriteString(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>`)
		for i, ser := range ch.Series {
			writeSeries(i, ser, false)
		}
		fmt.Fprintf(&b, `<c:gapWidth val="90"/><c:axId val="%d"/><c:axId val="%d"/></c:barChart>`, catAxID, valAxID)
	}

	catPos, valPos := "b", "l"
	if kind == "bar" {
		catPos, valPos = "l", "b"
	}
	fmt.Fprintf(&b, `<c:catAx><c:axId val="%d"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr></a:p></c:txPr><c:crossAx val="%d"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/></c:catAx>`,
		catAxID, catPos, gridHex, mutedHex, fBody, valAxID)
	fmt.Fprintf(&b, `<c:valAx><c:axId val="%d"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/><c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="%s" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr></a:p></c:txPr><c:crossAx val="%d"/><c:crosses val="autoZero"/></c:valAx>`,
		valAxID, valPos, gridHex, xmlEscape(valFmt), mutedHex, fBody, catAxID)

	b.WriteString(`<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>`)
	if showLegend {
		fmt.Fprintf(&b, `<c:legend><c:legendPos val="t"/><c:overlay val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr></a:p></c:txPr></c:legend>`,
			mutedHex, fBody)
	}
	b.WriteString(`<c:plotVisOnly val="1"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>`)
	return []byte(b.String())
}

func renderChartDrawingXML(rId string, chartNum int, caption string, bk brand.BrandKit) string {
	// 6.3 in wide x 3.15 in tall (matching clean editorial body width).
	const cx = 5760720 // 6.3 in in EMUs
	const cy = 2880360 // 3.15 in in EMUs
	docPrID := 500 + chartNum
	var b strings.Builder
	fmt.Fprintf(&b, `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="140" w:after="60"/></w:pPr><w:r><w:drawing>`+
		`<wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">`+
		`<wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`+
		`<wp:docPr id="%d" name="Chart %d"/>`+
		`<wp:cNvGraphicFramePr/>`+
		`<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">`+
		`<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">`+
		`<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="%s"/>`+
		`</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`+"\n",
		cx, cy, docPrID, chartNum, rId)
	if strings.TrimSpace(caption) != "" {
		fmt.Fprintf(&b, `<w:p><w:pPr><w:pStyle w:val="FigureCaption"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:i/><w:color w:val="%s"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>`+"\n",
			xmlEscape(bk.Fonts.Serif), xmlEscape(bk.Fonts.Serif), brand.HexBare(bk.Palette.InkMuted), xmlEscape(caption))
	}
	return b.String()
}
