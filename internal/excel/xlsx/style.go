package xlsx

import (
	"slices"
	"strings"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

// overlayStyle returns base with every part s sets replaced and the rest
// kept, so formatting one aspect of a cell never wipes the others.
func overlayStyle(base *excelize.Style, s *excel.CellStyle) *excelize.Style {
	out := &excelize.Style{}
	if base != nil {
		*out = *base
		out.Border = slices.Clone(base.Border)
		if base.Font != nil {
			font := *base.Font
			out.Font = &font
		}
		if base.Alignment != nil {
			a := *base.Alignment
			out.Alignment = &a
		}
	}
	for _, b := range s.Border {
		eb := excelize.Border{Type: b.Type.String(), Color: hexColor(b.Color), Style: borderStyleNameToInt(b.Style)}
		if i := slices.IndexFunc(out.Border, func(x excelize.Border) bool { return x.Type == eb.Type }); i >= 0 {
			out.Border[i] = eb
		} else {
			out.Border = append(out.Border, eb)
		}
	}
	if s.Font != nil {
		if out.Font == nil {
			out.Font = &excelize.Font{}
		}
		overlayFont(out.Font, s.Font)
	}
	if s.Fill != nil {
		out.Fill = toExcelizeFill(s.Fill)
	}
	if s.NumFmt != nil {
		if *s.NumFmt == "" || strings.EqualFold(*s.NumFmt, "General") {
			out.NumFmt, out.CustomNumFmt = 0, nil
		} else {
			code := *s.NumFmt
			out.NumFmt, out.CustomNumFmt = 0, &code
		}
		out.DecimalPlaces, out.NegRed = nil, false
	}
	if s.DecimalPlaces != nil {
		dp := *s.DecimalPlaces
		out.DecimalPlaces = &dp
	}
	if s.Alignment != nil {
		if out.Alignment == nil {
			out.Alignment = &excelize.Alignment{}
		}
		a := s.Alignment
		if a.Horizontal != nil {
			out.Alignment.Horizontal = *a.Horizontal
		}
		if a.Vertical != nil {
			out.Alignment.Vertical = *a.Vertical
		}
		if a.WrapText != nil {
			out.Alignment.WrapText = *a.WrapText
		}
		if a.Indent != nil {
			out.Alignment.Indent = *a.Indent
		}
	}
	return out
}

func overlayFont(dst *excelize.Font, f *excel.FontStyle) {
	if f.Family != nil && *f.Family != "" {
		dst.Family = *f.Family
	}
	if f.Bold != nil {
		dst.Bold = *f.Bold
	}
	if f.Italic != nil {
		dst.Italic = *f.Italic
	}
	if f.Underline != nil {
		dst.Underline = f.Underline.String()
		if *f.Underline == excel.FontUnderlineNone {
			dst.Underline = ""
		}
	}
	if f.Size != nil && *f.Size > 0 {
		dst.Size = float64(*f.Size)
	}
	if f.Strike != nil {
		dst.Strike = *f.Strike
	}
	if f.Color != nil && *f.Color != "" {
		dst.Color = hexColor(*f.Color)
	}
	if f.VertAlign != nil {
		dst.VertAlign = f.VertAlign.String()
	}
}

func toExcelizeFill(f *excel.FillStyle) excelize.Fill {
	fill := excelize.Fill{Type: f.Type.String(), Pattern: fillPatternNameToInt(f.Pattern)}
	if fill.Type == "" {
		fill.Type = "pattern"
	}
	for _, c := range f.Color {
		fill.Color = append(fill.Color, hexColor(c))
	}
	if f.Shading != nil {
		fill.Shading = fillShadingNameToInt(*f.Shading)
	}
	// A colour with no pattern would be invisible; solid is what is meant.
	if fill.Type == "pattern" && fill.Pattern == 0 && len(fill.Color) > 0 && f.Pattern == "" {
		fill.Pattern = 1
	}
	return fill
}

func hexColor(c string) string { return strings.ToUpper(strings.TrimPrefix(c, "#")) }

func fromExcelizeStyle(style *excelize.Style) *excel.CellStyle {
	result := &excel.CellStyle{}

	for _, border := range style.Border {
		b := excel.Border{Type: excel.BorderType(border.Type)}
		if border.Color != "" {
			b.Color = "#" + strings.ToUpper(border.Color)
		}
		if border.Style != 0 {
			b.Style = intToBorderStyleName(border.Style)
		}
		result.Border = append(result.Border, b)
	}

	if style.Font != nil {
		font := &excel.FontStyle{}
		if style.Font.Bold {
			font.Bold = &style.Font.Bold
		}
		if style.Font.Italic {
			font.Italic = &style.Font.Italic
		}
		if style.Font.Underline != "" {
			underline := excel.FontUnderline(style.Font.Underline)
			font.Underline = &underline
		}
		if style.Font.Size > 0 {
			size := int(style.Font.Size)
			font.Size = &size
		}
		if style.Font.Strike {
			font.Strike = &style.Font.Strike
		}
		if style.Font.Color != "" {
			color := "#" + strings.ToUpper(style.Font.Color)
			font.Color = &color
		}
		if style.Font.VertAlign != "" {
			vertAlign := excel.FontVertAlign(style.Font.VertAlign)
			font.VertAlign = &vertAlign
		}
		if *font != (excel.FontStyle{}) {
			result.Font = font
		}
	}

	if style.Fill.Pattern != 0 || len(style.Fill.Color) > 0 {
		fill := &excel.FillStyle{Type: excel.FillType(style.Fill.Type), Pattern: intToFillPatternName(style.Fill.Pattern)}
		for _, color := range style.Fill.Color {
			if color != "" {
				fill.Color = append(fill.Color, "#"+strings.ToUpper(color))
			}
		}
		if style.Fill.Shading != 0 {
			shading := intToFillShadingName(style.Fill.Shading)
			fill.Shading = &shading
		}
		result.Fill = fill
	}

	if style.CustomNumFmt != nil && *style.CustomNumFmt != "" {
		result.NumFmt = style.CustomNumFmt
	}
	if style.DecimalPlaces != nil && *style.DecimalPlaces != 0 {
		result.DecimalPlaces = style.DecimalPlaces
	}
	if a := style.Alignment; a != nil {
		al := &excel.Alignment{}
		if a.Horizontal != "" {
			al.Horizontal = &a.Horizontal
		}
		if a.Vertical != "" {
			al.Vertical = &a.Vertical
		}
		if a.WrapText {
			al.WrapText = &a.WrapText
		}
		if a.Indent != 0 {
			al.Indent = &a.Indent
		}
		if *al != (excel.Alignment{}) {
			result.Alignment = al
		}
	}
	return result
}

// borderStyles is excelize's border style index (styleBorders in excelize):
// the position in this list is the integer excelize.Border.Style takes.
var borderStyles = []excel.BorderStyle{
	excel.BorderStyleNone,
	excel.BorderStyleContinuous, // thin
	excel.BorderStyleMedium,
	excel.BorderStyleDash,
	excel.BorderStyleDot,
	excel.BorderStyleThick,
	excel.BorderStyleDouble,
	excel.BorderStyleHair,
	excel.BorderStyleMediumDash,
	excel.BorderStyleDashDot,
	excel.BorderStyleMediumDashDot,
	excel.BorderStyleDashDotDot,
	excel.BorderStyleMediumDashDotDot,
	excel.BorderStyleSlantDashDot,
}

func intToBorderStyleName(style int) excel.BorderStyle {
	if style >= 0 && style < len(borderStyles) {
		return borderStyles[style]
	}
	return excel.BorderStyleContinuous
}

// borderStyleNameToInt maps a style name to excelize's index; an unset
// style means a thin line, which is what a border without a style looks like.
func borderStyleNameToInt(style excel.BorderStyle) int {
	if i := slices.Index(borderStyles, style); i >= 0 {
		return i
	}
	return 1
}

var fillPatterns = []excel.FillPattern{
	excel.FillPatternNone,
	excel.FillPatternSolid,
	excel.FillPatternMediumGray,
	excel.FillPatternDarkGray,
	excel.FillPatternLightGray,
	excel.FillPatternDarkHorizontal,
	excel.FillPatternDarkVertical,
	excel.FillPatternDarkDown,
	excel.FillPatternDarkUp,
	excel.FillPatternDarkGrid,
	excel.FillPatternDarkTrellis,
	excel.FillPatternLightHorizontal,
	excel.FillPatternLightVertical,
	excel.FillPatternLightDown,
	excel.FillPatternLightUp,
	excel.FillPatternLightGrid,
	excel.FillPatternLightTrellis,
	excel.FillPatternGray125,
	excel.FillPatternGray0625,
}

func intToFillPatternName(pattern int) excel.FillPattern {
	if pattern >= 0 && pattern < len(fillPatterns) {
		return fillPatterns[pattern]
	}
	return excel.FillPatternNone
}

func fillPatternNameToInt(pattern excel.FillPattern) int {
	return max(0, slices.Index(fillPatterns, pattern))
}

var fillShadings = []excel.FillShading{
	excel.FillShadingHorizontal,
	excel.FillShadingVertical,
	excel.FillShadingDiagonalDown,
	excel.FillShadingDiagonalUp,
	excel.FillShadingFromCenter,
	excel.FillShadingFromCorner,
}

func intToFillShadingName(shading int) excel.FillShading {
	if shading >= 0 && shading < len(fillShadings) {
		return fillShadings[shading]
	}
	return excel.FillShadingHorizontal
}

func fillShadingNameToInt(shading excel.FillShading) int {
	return max(0, slices.Index(fillShadings, shading))
}
