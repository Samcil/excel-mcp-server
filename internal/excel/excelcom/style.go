//go:build windows

package excelcom

import (
	"context"
	"fmt"
	"strconv"
	"strings"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
)

// SetStyle applies s to the whole of r at once: each property is one call on
// the range's Font, Interior or Borders object, whatever the range's size.
func (sh *Sheet) SetStyle(ctx context.Context, r excel.Rect, s *excel.CellStyle) error {
	if s == nil {
		return nil
	}
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		return withRange(ws, r.String(), func(rng *ole.IDispatch) error {
			if s.Font != nil {
				if err := withObj(rng, "Font", nil, func(f *ole.IDispatch) error { return applyFont(f, s.Font) }); err != nil {
					return err
				}
			}
			if s.Fill != nil {
				if err := withObj(rng, "Interior", nil, func(in *ole.IDispatch) error { return applyFill(in, s.Fill) }); err != nil {
					return err
				}
			}
			if len(s.Border) > 0 {
				if err := withObj(rng, "Borders", nil, func(b *ole.IDispatch) error { return applyBorders(b, s.Border) }); err != nil {
					return err
				}
			}
			if f := numberFormat(s); f != "" {
				return put(rng, "NumberFormat", f)
			}
			return nil
		})
	})
}

func numberFormat(s *excel.CellStyle) string {
	if s.NumFmt != nil && *s.NumFmt != "" {
		return *s.NumFmt
	}
	if s.DecimalPlaces != nil && *s.DecimalPlaces > 0 {
		return "0." + strings.Repeat("0", *s.DecimalPlaces)
	}
	return ""
}

// Excel's XlUnderlineStyle values.
var underlines = map[excel.FontUnderline]int{
	excel.FontUnderlineNone: -4142, excel.FontUnderlineSingle: 2, excel.FontUnderlineDouble: -4119,
	excel.FontUnderlineSingleAccounting: 4, excel.FontUnderlineDoubleAccounting: 5,
}

func applyFont(f *ole.IDispatch, s *excel.FontStyle) error {
	type prop struct {
		name  string
		value any
	}
	var props []prop
	if s.Bold != nil {
		props = append(props, prop{"Bold", *s.Bold})
	}
	if s.Italic != nil {
		props = append(props, prop{"Italic", *s.Italic})
	}
	if s.Underline != nil {
		u, ok := underlines[*s.Underline]
		if !ok {
			return fmt.Errorf("unknown underline %q", *s.Underline)
		}
		props = append(props, prop{"Underline", u})
	}
	if s.Size != nil && *s.Size > 0 {
		props = append(props, prop{"Size", *s.Size})
	}
	if s.Strike != nil {
		props = append(props, prop{"Strikethrough", *s.Strike})
	}
	if s.Color != nil && *s.Color != "" {
		c, err := colorBGR(*s.Color)
		if err != nil {
			return err
		}
		props = append(props, prop{"Color", c})
	}
	if s.VertAlign != nil {
		props = append(props,
			prop{"Superscript", *s.VertAlign == excel.FontVertAlignSuperscript},
			prop{"Subscript", *s.VertAlign == excel.FontVertAlignSubscript})
	}
	for _, p := range props {
		if err := put(f, p.name, p.value); err != nil {
			return err
		}
	}
	return nil
}

// Excel's XlPattern values.
var patterns = map[excel.FillPattern]int{
	excel.FillPatternNone: -4142, excel.FillPatternSolid: 1,
	excel.FillPatternMediumGray: -4125, excel.FillPatternDarkGray: -4126, excel.FillPatternLightGray: -4124,
	excel.FillPatternGray125: 17, excel.FillPatternGray0625: 18,
	excel.FillPatternDarkHorizontal: -4128, excel.FillPatternDarkVertical: -4166,
	excel.FillPatternDarkDown: -4121, excel.FillPatternDarkUp: -4162,
	excel.FillPatternDarkGrid: 9, excel.FillPatternDarkTrellis: 10,
	excel.FillPatternLightHorizontal: 11, excel.FillPatternLightVertical: 12,
	excel.FillPatternLightDown: 13, excel.FillPatternLightUp: 14,
	excel.FillPatternLightGrid: 15, excel.FillPatternLightTrellis: 16,
}

func applyFill(in *ole.IDispatch, s *excel.FillStyle) error {
	if s.Type == excel.FillTypeGradient {
		return fmt.Errorf("gradient fills are not supported through Excel automation: %w", excel.ErrUnsupported)
	}
	pattern := s.Pattern
	if pattern == "" && len(s.Color) > 0 {
		pattern = excel.FillPatternSolid
	}
	if pattern != "" {
		p, ok := patterns[pattern]
		if !ok {
			return fmt.Errorf("unknown fill pattern %q", pattern)
		}
		if err := put(in, "Pattern", p); err != nil {
			return err
		}
	}
	if len(s.Color) > 0 && s.Color[0] != "" {
		c, err := colorBGR(s.Color[0])
		if err != nil {
			return err
		}
		// The colour is the pattern's foreground, as OOXML's fgColor is; for a
		// solid fill that is the cell colour, which Excel calls Color.
		prop := "Color"
		if pattern != excel.FillPatternSolid {
			prop = "PatternColor"
		}
		if err := put(in, prop, c); err != nil {
			return err
		}
	}
	return nil
}

// Excel's XlBordersIndex and XlLineStyle/XlBorderWeight values.
var (
	borderEdges = map[excel.BorderType]int{
		excel.BorderTypeLeft: 7, excel.BorderTypeTop: 8, excel.BorderTypeBottom: 9, excel.BorderTypeRight: 10,
		excel.BorderTypeDiagonalDown: 5, excel.BorderTypeDiagonalUp: 6,
	}
	borderLines = map[excel.BorderStyle]struct{ line, weight int }{
		excel.BorderStyleNone:             {-4142, 0},
		excel.BorderStyleContinuous:       {1, 2},
		excel.BorderStyleDash:             {-4115, 2},
		excel.BorderStyleDot:              {-4118, 2},
		excel.BorderStyleDouble:           {-4119, 0},
		excel.BorderStyleDashDot:          {4, 2},
		excel.BorderStyleDashDotDot:       {5, 2},
		excel.BorderStyleSlantDashDot:     {13, -4138},
		excel.BorderStyleMediumDashDot:    {4, -4138},
		excel.BorderStyleMediumDashDotDot: {5, -4138},
	}
)

func applyBorders(borders *ole.IDispatch, list []excel.Border) error {
	for _, b := range list {
		edge, ok := borderEdges[b.Type]
		if !ok {
			return fmt.Errorf("unknown border side %q", b.Type)
		}
		style := b.Style
		if style == "" {
			style = excel.BorderStyleContinuous
		}
		line, ok := borderLines[style]
		if !ok {
			return fmt.Errorf("unknown border style %q", style)
		}
		err := withObj(borders, "Item", []any{edge}, func(e *ole.IDispatch) error {
			if err := put(e, "LineStyle", line.line); err != nil {
				return err
			}
			if line.weight != 0 {
				if err := put(e, "Weight", line.weight); err != nil {
					return err
				}
			}
			if b.Color != "" {
				c, err := colorBGR(b.Color)
				if err != nil {
					return err
				}
				return put(e, "Color", c)
			}
			return nil
		})
		if err != nil {
			return err
		}
	}
	return nil
}

// colorBGR converts "#RRGGBB" (or "RRGGBB") to the BGR integer Excel uses.
func colorBGR(hex string) (int, error) {
	h := strings.TrimPrefix(hex, "#")
	if len(h) == 8 { // ARGB, as excelize writes
		h = h[2:]
	}
	v, err := strconv.ParseUint(h, 16, 32)
	if err != nil || len(h) != 6 {
		return 0, fmt.Errorf("colour %q is not #RRGGBB", hex)
	}
	r, g, b := int(v>>16&0xFF), int(v>>8&0xFF), int(v&0xFF)
	return r | g<<8 | b<<16, nil
}
