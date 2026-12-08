package pptx

import (
	"fmt"
	"strconv"
	"strings"

	"office-mcp/internal/brand"
)

// ChartSeriesSpec describes one data series for a native OOXML PowerPoint chart.
type ChartSeriesSpec struct {
	Name   string    `json:"name"`
	Values []float64 `json:"values"`
	Color  string    `json:"color,omitempty"` // optional #RRGGBB override
}

// ChartSpec describes a native editable OOXML chart (<c:chartSpace>) embedded on a slide.
type ChartSpec struct {
	Type        string            `json:"type"` // column, stacked_column, bar, line, doughnut
	Title       string            `json:"title,omitempty"`
	Categories  []string          `json:"categories"`
	Series      []ChartSeriesSpec `json:"series"`
	ValueFormat string            `json:"valueFormat,omitempty"` // e.g. "\"GH₵\"#,##0.0" or "0.0%"
	ShowLegend  *bool             `json:"showLegend,omitempty"`
	ShowLabels  *bool             `json:"showLabels,omitempty"`
}

// PillarSpec describes one architectural pillar or timeline beat on a slide.
type PillarSpec struct {
	Num     string `json:"num"`               // e.g. "01 / POS" or "11:15 AM"
	Title   string `json:"title"`             // e.g. "Every sale starts correctly."
	Body    string `json:"body"`              // concise editorial explanation
	Caption string `json:"caption,omitempty"` // optional mono proof tag
}

// LedgerSpec describes an Open Ledger customer proof spread (Room 04 motif).
type LedgerSpec struct {
	Shop       string   `json:"shop"`
	Owner      string   `json:"owner"`
	Quote      string   `json:"quote"`
	Before     string   `json:"before"`
	Turning    string   `json:"turning"`
	Now        string   `json:"now"`
	Benchmarks []string `json:"benchmarks,omitempty"` // secondary merchant proof strip
}

// ReceiptItem is one line item on a vector thermal receipt component.
type ReceiptItem struct {
	Label  string `json:"label"`
	Amount string `json:"amount"`
	Accent string `json:"accent,omitempty"` // "green" or "crimson"
}

// ReceiptSpec renders a crisp sculptural thermal receipt (TillFlow Close-Shift motif).
type ReceiptSpec struct {
	Header   string        `json:"header"`   // e.g. "TILLFLOW · CLOSE SHIFT"
	Subhead  string        `json:"subhead"`  // e.g. "EL-SHADDAI · Opening Float GH₵3,046"
	Status   string        `json:"status"`   // e.g. "● SHIFT ACTIVE · OFFLINE SAFE"
	Items    []ReceiptItem `json:"items"`    // receipt line items
	Expected string        `json:"expected"` // e.g. "GH₵ 3,185.00"
	Counted  string        `json:"counted"`  // e.g. "GH₵ 3,185.00"
	Variance string        `json:"variance"` // e.g. "GH₵ 0.00 (Matched!)"
}

// TierSpec describes one pricing or product stage column.
type TierSpec struct {
	Tag      string   `json:"tag"`
	Name     string   `json:"name"`
	Price    string   `json:"price"`
	Unit     string   `json:"unit,omitempty"`
	SaveNote string   `json:"saveNote,omitempty"`
	Bullets  []string `json:"bullets"`
	Addon    string   `json:"addon,omitempty"`
	Featured bool     `json:"featured,omitempty"`
}

// CalloutSpec describes a highlighted editorial insight box on a slide.
type CalloutSpec struct {
	Kicker string `json:"kicker"`
	Text   string `json:"text"`
}

func buildNativeChartXML(ch *ChartSpec, bk brand.BrandKit, isDark bool) []byte {
	bk.Normalize()
	inkHex := brand.HexBare(bk.Palette.Ink)
	mutedHex := brand.HexBare(bk.Palette.InkMuted)
	gridHex := brand.HexBare(bk.Palette.Rule)
	if isDark {
		inkHex = brand.HexBare(bk.Palette.InkOnDark)
		mutedHex = brand.HexBare(bk.Palette.MutedOnDark)
		gridHex = "243B7A"
	}
	fDisplay := xmlEscapeAttr(bk.EffectiveFont("display", false))
	fBody := xmlEscapeAttr(bk.EffectiveFont("body", false))

	seriesPalette := []string{
		brand.HexBare(bk.Palette.Accent),
		brand.HexBare(bk.Palette.AccentDeep),
		brand.HexBare(bk.Palette.AccentSoft),
		brand.HexBare(bk.Palette.CrossGreen),
		brand.HexBare(bk.Palette.WarnAmber),
	}
	if isDark {
		seriesPalette = []string{
			brand.HexBare(bk.Palette.AccentSoft),
			"60A5FA",
			brand.HexBare(bk.Palette.CrossGreen),
			brand.HexBare(bk.Palette.WarnAmber),
			"FFFFFF",
		}
	}

	valFmt := ch.ValueFormat
	if strings.TrimSpace(valFmt) == "" {
		valFmt = "#,##0.0"
	}
	showLegend := len(ch.Series) > 1
	if ch.ShowLegend != nil {
		showLegend = *ch.ShowLegend
	}
	showLabels := len(ch.Series) <= 2
	if ch.ShowLabels != nil {
		showLabels = *ch.ShowLabels
	}

	kind := strings.ToLower(strings.TrimSpace(ch.Type))
	if kind == "" {
		kind = "column"
	}

	var serXML strings.Builder
	for idx, sr := range ch.Series {
		col := seriesPalette[idx%len(seriesPalette)]
		if strings.TrimSpace(sr.Color) != "" {
			col = brand.HexBare(sr.Color)
		}
		var catPts, valPts strings.Builder
		for cIdx, cat := range ch.Categories {
			fmt.Fprintf(&catPts, `<c:pt idx="%d"><c:v>%s</c:v></c:pt>`, cIdx, xmlEscapeText(cat))
		}
		for vIdx, v := range sr.Values {
			fmt.Fprintf(&valPts, `<c:pt idx="%d"><c:v>%s</c:v></c:pt>`, vIdx, strconv.FormatFloat(v, 'f', -1, 64))
		}

		spPr := fmt.Sprintf(`<c:spPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>`, col)
		markerXML := ""
		if kind == "line" {
			spPr = fmt.Sprintf(`<c:spPr><a:ln w="31750" cap="rnd"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr>`, col)
			markerXML = fmt.Sprintf(`<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:marker>`, col)
		}

		fmt.Fprintf(&serXML, `<c:ser>
          <c:idx val="%d"/><c:order val="%d"/>
          <c:tx><c:v>%s</c:v></c:tx>
          %s%s
          <c:cat><c:strLit><c:ptCount val="%d"/>%s</c:strLit></c:cat>
          <c:val><c:numLit><c:formatCode>%s</c:formatCode><c:ptCount val="%d"/>%s</c:numLit></c:val>
        </c:ser>`,
			idx, idx, xmlEscapeText(sr.Name), spPr, markerXML,
			len(ch.Categories), catPts.String(),
			xmlEscapeText(valFmt), len(sr.Values), valPts.String(),
		)
	}

	dLblVal := "0"
	if showLabels {
		dLblVal = "1"
	}
	dLbls := fmt.Sprintf(`<c:dLbls>
          <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
          <c:showLegendKey val="0"/><c:showVal val="%s"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>
        </c:dLbls>`, inkHex, fBody, dLblVal)

	var plotInner string
	needAxes := true
	switch kind {
	case "doughnut":
		needAxes = false
		plotInner = fmt.Sprintf(`<c:doughnutChart><c:varyColors val="1"/>%s%s<c:firstSliceAng val="0"/><c:holeSize val="62"/></c:doughnutChart>`, serXML.String(), dLbls)
	case "line":
		plotInner = fmt.Sprintf(`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s<c:axId val="101"/><c:axId val="102"/></c:lineChart>`, serXML.String(), dLbls)
	case "bar":
		plotInner = fmt.Sprintf(`<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s%s<c:gapWidth val="75"/><c:axId val="101"/><c:axId val="102"/></c:barChart>`, serXML.String(), dLbls)
	case "stacked_column":
		plotInner = fmt.Sprintf(`<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors val="0"/>%s%s<c:gapWidth val="85"/><c:overlap val="100"/><c:axId val="101"/><c:axId val="102"/></c:barChart>`, serXML.String(), dLbls)
	default: // column
		plotInner = fmt.Sprintf(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s%s<c:gapWidth val="85"/><c:overlap val="-15"/><c:axId val="101"/><c:axId val="102"/></c:barChart>`, serXML.String(), dLbls)
	}

	axesXML := ""
	if needAxes {
		catPos, valPos := "b", "l"
		if kind == "bar" {
			catPos, valPos = "l", "b"
		}
		axesXML = fmt.Sprintf(`
        <c:catAx>
          <c:axId val="101"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/>
          <c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>
          <c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr>
          <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="950" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
          <c:crossAx val="102"/><c:crosses val="autoZero"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>
        </c:catAx>
        <c:valAx>
          <c:axId val="102"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/>
          <c:majorGridlines><c:spPr><a:ln w="6350" prstDash="dash"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>
          <c:numFmt formatCode="%s" sourceLinked="0"/>
          <c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>
          <c:spPr><a:ln><a:noFill/></a:ln></c:spPr>
          <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
          <c:crossAx val="101"/><c:crosses val="autoZero"/><c:crossBetween val="between"/>
        </c:valAx>`,
			catPos, gridHex, mutedHex, fBody,
			valPos, gridHex, xmlEscapeAttr(valFmt), mutedHex, fBody,
		)
	}

	titleXML := `<c:autoTitleDeleted val="1"/>`
	if strings.TrimSpace(ch.Title) != "" {
		titleXML = fmt.Sprintf(`<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1150" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1150" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`,
			inkHex, fDisplay, xmlEscapeText(ch.Title))
	}

	legendXML := ""
	if showLegend {
		legendXML = fmt.Sprintf(`<c:legend><c:legendPos val="t"/><c:overlay val="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:legend>`,
			mutedHex, fBody)
	}

	return []byte(fmt.Sprintf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:roundedCorners val="0"/>
  <c:chart>
    %s
    <c:plotArea>
      <c:layout/>
      %s%s
    </c:plotArea>
    %s
    <c:plotVisOnly val="1"/>
  </c:chart>
  <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
</c:chartSpace>`, titleXML, plotInner, axesXML, legendXML))
}
