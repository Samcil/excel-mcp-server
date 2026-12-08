package exceledit

import (
	"context"
	"encoding/json"
	"fmt"
	"regexp"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

type formatArgs struct {
	tool.Workbook
	SheetArg
	RangeArg
	Style        *styleArg     `json:"style,omitempty" jsonschema:"One format for every cell of range. Only the parts given change; everything else about each cell is kept"`
	Styles       [][]*styleArg `json:"styles,omitempty" jsonschema:"Per-cell formats instead of style: rows of style objects from range's top-left; null leaves a cell as it is"`
	NumberFormat string        `json:"numberFormat,omitempty" jsonschema_description:"Number format code for every cell of range, e.g. 0.00%, #,##0, yyyy-mm-dd or General"`
	ColumnWidth  float64       `json:"columnWidth,omitempty" jsonschema:"Width of range's columns, in characters (0-255)"`
	RowHeight    float64       `json:"rowHeight,omitempty" jsonschema:"Height of range's rows, in points (0-409)"`

	parsed *parsedFormat
}

// styleArg is the caller's view of excel.CellStyle: JSON names, one fill
// colour rather than gradient stops, and "all" for the four cell edges.
type styleArg struct {
	Font         *fontArg    `json:"font,omitempty"`
	Fill         *fillArg    `json:"fill,omitempty"`
	Border       []borderArg `json:"border,omitempty" jsonschema:"Edges to draw; a later entry for the same edge wins"`
	Alignment    *alignArg   `json:"alignment,omitempty"`
	NumberFormat *string     `json:"numberFormat,omitempty" jsonschema_description:"Number format code, e.g. 0.00%, #,##0 or General"`
}

type fontArg struct {
	Family    *string `json:"family,omitempty" jsonschema:"Font family name, e.g. Aptos, Calibri, Segoe UI or Consolas"`
	Bold      *bool   `json:"bold,omitempty" jsonschema:"Bold"`
	Italic    *bool   `json:"italic,omitempty" jsonschema:"Italic"`
	Underline *string `json:"underline,omitempty" jsonschema:"Underline style,enum=none,enum=single,enum=double,enum=singleAccounting,enum=doubleAccounting"`
	Strike    *bool   `json:"strike,omitempty" jsonschema:"Strikethrough"`
	Size      *int    `json:"size,omitempty" jsonschema:"Points (1-409)"`
	Color     *string `json:"color,omitempty" jsonschema:"#RRGGBB"`
	VertAlign *string `json:"vertAlign,omitempty" jsonschema:"Superscript or subscript,enum=baseline,enum=superscript,enum=subscript"`
}

type fillArg struct {
	Color   string `json:"color,omitempty" jsonschema:"Background colour #RRGGBB"`
	Pattern string `json:"pattern,omitempty" jsonschema:"solid (default with a colour) or a hatch; none removes the fill"`
}

type borderArg struct {
	Edge  string `json:"edge" jsonschema:"Which edge of each cell: all (left+right+top+bottom) or left or right or top or bottom or diagonalUp or diagonalDown"`
	Style string `json:"style,omitempty" jsonschema:"continuous (thin; default) or hair or medium or thick or double or dot or dash or mediumDash or dashDot or mediumDashDot or dashDotDot or mediumDashDotDot or slantDashDot or none (removes it)"`
	Color string `json:"color,omitempty" jsonschema:"#RRGGBB (default black)"`
}

type alignArg struct {
	Horizontal *string `json:"horizontal,omitempty" jsonschema:"Horizontal alignment,enum=general,enum=left,enum=center,enum=right,enum=fill,enum=justify,enum=centerContinuous,enum=distributed"`
	Vertical   *string `json:"vertical,omitempty" jsonschema:"Vertical alignment,enum=top,enum=center,enum=bottom,enum=justify,enum=distributed"`
	WrapText   *bool   `json:"wrapText,omitempty" jsonschema:"Wrap long text onto several lines"`
	Indent     *int    `json:"indent,omitempty" jsonschema:"Indent level"`
}

var hexColour = regexp.MustCompile(`^#[0-9A-Fa-f]{6}$`)

func checkColour(arg string, c *string) error {
	if c == nil || hexColour.MatchString(*c) {
		return nil
	}
	return fmt.Errorf("%s must be a colour as #RRGGBB (e.g. #1F4E79), not %q", arg, *c)
}

func names[T ~string](values []T) []string {
	out := make([]string, len(values))
	for i, v := range values {
		out[i] = string(v)
	}
	return out
}

// cellStyle validates s and converts it; at names it in error messages.
func (s *styleArg) cellStyle(at string) (*excel.CellStyle, error) {
	out := &excel.CellStyle{NumFmt: s.NumberFormat}
	if f := s.Font; f != nil {
		if err := tool.First(
			tool.OneOf(at+".font.underline", deref(f.Underline), names(excel.FontUnderlineValues())...),
			tool.OneOf(at+".font.vertAlign", deref(f.VertAlign), names(excel.FontVertAlignValues())...),
			checkColour(at+".font.color", f.Color),
		); err != nil {
			return nil, err
		}
		if f.Size != nil && (*f.Size < 1 || *f.Size > 409) {
			return nil, fmt.Errorf("%s.font.size must be 1-409 points, not %d", at, *f.Size)
		}
		out.Font = &excel.FontStyle{Family: f.Family, Bold: f.Bold, Italic: f.Italic, Strike: f.Strike, Size: f.Size, Color: f.Color,
			Underline: (*excel.FontUnderline)(f.Underline), VertAlign: (*excel.FontVertAlign)(f.VertAlign)}
	}
	if f := s.Fill; f != nil {
		if err := tool.OneOf(at+".fill.pattern", f.Pattern, names(excel.FillPatternValues())...); err != nil {
			return nil, err
		}
		if f.Color == "" && f.Pattern != string(excel.FillPatternNone) {
			return nil, fmt.Errorf("%s.fill needs a color, or pattern none to remove the fill", at)
		}
		if f.Color != "" {
			if err := checkColour(at+".fill.color", &f.Color); err != nil {
				return nil, err
			}
		}
		fill := &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPattern(f.Pattern)}
		if f.Color != "" {
			fill.Color = []string{f.Color}
		}
		out.Fill = fill
	}
	for i, b := range s.Border {
		where := fmt.Sprintf("%s.border[%d]", at, i)
		edges := []string{b.Edge}
		if b.Edge == "all" {
			edges = []string{"left", "right", "top", "bottom"}
		}
		if err := tool.First(
			requireArgs("border", need{where + ".edge", b.Edge != "", "all, left, right, top, bottom, diagonalUp or diagonalDown"}),
			tool.OneOf(where+".edge", b.Edge, append(names(excel.BorderTypeValues()), "all")...),
			tool.OneOf(where+".style", b.Style, names(excel.BorderStyleValues())...),
			checkColour(where+".color", ptrIf(b.Color)),
		); err != nil {
			return nil, err
		}
		for _, e := range edges {
			out.Border = append(out.Border, excel.Border{Type: excel.BorderType(e), Style: excel.BorderStyle(cmpOr(b.Style, "continuous")), Color: cmpOr(b.Color, "#000000")})
		}
	}
	if a := s.Alignment; a != nil {
		if err := tool.First(
			tool.OneOf(at+".alignment.horizontal", deref(a.Horizontal), "general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"),
			tool.OneOf(at+".alignment.vertical", deref(a.Vertical), "top", "center", "bottom", "justify", "distributed"),
		); err != nil {
			return nil, err
		}
		out.Alignment = &excel.Alignment{Horizontal: a.Horizontal, Vertical: a.Vertical, WrapText: a.WrapText, Indent: a.Indent}
	}
	if out.Font == nil && out.Fill == nil && out.Border == nil && out.Alignment == nil && out.NumFmt == nil {
		return nil, fmt.Errorf("%s is empty; give font, fill, border, alignment or numberFormat", at)
	}
	return out, nil
}

func deref(s *string) string {
	if s == nil {
		return ""
	}
	return *s
}

func ptrIf(s string) *string {
	if s == "" {
		return nil
	}
	return &s
}

// parsedFormat holds the styles converted by Normalize, ready to apply.
type parsedFormat struct {
	style  *excel.CellStyle
	styles [][]*excel.CellStyle
}

func (a *formatArgs) Normalize() error {
	if err := a.ResolvePath(); err != nil {
		return err
	}
	if a.Range == "" {
		return fmt.Errorf("range is required: the cells (or, for widths and heights, the columns and rows) to format")
	}
	if a.Style == nil && a.Styles == nil && a.NumberFormat == "" && a.ColumnWidth == 0 && a.RowHeight == 0 {
		return fmt.Errorf("nothing to do: give style, styles, numberFormat, columnWidth or rowHeight")
	}
	if a.Style != nil && a.Styles != nil {
		return fmt.Errorf("give style (one format for the whole range) or styles (one per cell), not both")
	}
	if a.ColumnWidth < 0 || a.ColumnWidth > 255 {
		return fmt.Errorf("columnWidth must be 0-255 characters, not %g", a.ColumnWidth)
	}
	if a.RowHeight < 0 || a.RowHeight > 409 {
		return fmt.Errorf("rowHeight must be 0-409 points, not %g", a.RowHeight)
	}
	p, err := a.parse()
	a.parsed = p
	return err
}

func (a *formatArgs) parse() (*parsedFormat, error) {
	p := &parsedFormat{}
	if a.Style != nil || a.NumberFormat != "" {
		s := a.Style
		if s == nil {
			s = &styleArg{}
		}
		if a.NumberFormat != "" {
			if s.NumberFormat != nil && *s.NumberFormat != a.NumberFormat {
				return nil, fmt.Errorf("numberFormat %q and style.numberFormat %q disagree; give one", a.NumberFormat, *s.NumberFormat)
			}
			s.NumberFormat = &a.NumberFormat
		}
		cs, err := s.cellStyle("style")
		if err != nil {
			return nil, err
		}
		p.style = cs
	}
	for i, row := range a.Styles {
		p.styles = append(p.styles, make([]*excel.CellStyle, len(row)))
		for j, s := range row {
			if s == nil {
				continue
			}
			cs, err := s.cellStyle(fmt.Sprintf("styles[%d][%d]", i, j))
			if err != nil {
				return nil, err
			}
			p.styles[i][j] = cs
		}
	}
	return p, nil
}

var formatSpec = tool.Spec[formatArgs]{
	Name:   "excel_format",
	Title:  "Format cells",
	Effect: tool.Destroys,
	Description: `Format a range: font, fill, borders, alignment and number format, plus column widths and row heights.

style applies one format to every cell; only the parts given change, so {"font":{"bold":true}} keeps each cell's fill, borders and number format. styles gives one style per cell instead (rows from range's top-left; null skips a cell). numberFormat is shorthand for a style with only a number format.

Colours are #RRGGBB. Borders are per cell edge; edge "all" draws all four sides of every cell.

Example: {"range":"A1:F1","style":{"font":{"bold":true,"color":"#FFFFFF"},"fill":{"color":"#1F4E79"},"border":[{"edge":"bottom","style":"medium"}]},"columnWidth":14}`,
	Run: runFormat,
}

func runFormat(ctx context.Context, env *tool.Env, a *formatArgs) (*tool.Result, error) {
	p := a.parsed
	res := tool.New()
	err := editCells(ctx, env, a.Path, a.Sheet, a.Range, res, func(t *target) error {
		r := t.rect
		if r.IsZero() {
			return fmt.Errorf("range is required")
		}
		var done []string
		if p.style != nil {
			if r.Cells() > maxEditCells {
				return fmt.Errorf("%s has %d cells; format at most %d at a time", r, r.Cells(), maxEditCells)
			}
			if err := t.editor.SetStyle(ctx, r, p.style); err != nil {
				return err
			}
			done = append(done, "style "+compactJSON(a.Style, a.NumberFormat))
		}
		if p.styles != nil {
			n, err := applyStyleGrid(ctx, t, p.styles)
			if err != nil {
				return err
			}
			done = append(done, fmt.Sprintf("%d per-cell styles", n))
		}
		if a.ColumnWidth > 0 {
			if err := t.editor.SetColumnWidth(ctx, r.Col1, r.Col2, a.ColumnWidth); err != nil {
				return err
			}
			done = append(done, fmt.Sprintf("column width %g (%s:%s)", a.ColumnWidth, excel.ColumnName(r.Col1), excel.ColumnName(r.Col2)))
		}
		if a.RowHeight > 0 {
			if err := t.editor.SetRowHeight(ctx, r.Row1, r.Row2, a.RowHeight); err != nil {
				return err
			}
			done = append(done, fmt.Sprintf("row height %g (%d:%d)", a.RowHeight, r.Row1, r.Row2))
		}
		res.Linef("Formatted %s: %s.", t.ref(r), strings.Join(done, "; "))
		return nil
	})
	return res, err
}

func applyStyleGrid(ctx context.Context, t *target, grid [][]*excel.CellStyle) (int, error) {
	r := t.rect
	n := 0
	for i, row := range grid {
		for j, s := range row {
			col, rowN := r.Col1+j, r.Row1+i
			if r.Cells() > 1 && !r.Contains(col, rowN) {
				return n, fmt.Errorf("styles[%d][%d] falls at %s, outside range %s", i, j, excel.CellName(col, rowN), r)
			}
			if s == nil {
				continue
			}
			if err := t.editor.SetStyle(ctx, excel.Rect{Col1: col, Row1: rowN, Col2: col, Row2: rowN}, s); err != nil {
				return n, fmt.Errorf("%s: %w", excel.CellName(col, rowN), err)
			}
			n++
		}
	}
	return n, nil
}

func compactJSON(s *styleArg, numberFormat string) string {
	if s == nil {
		s = &styleArg{NumberFormat: &numberFormat}
	}
	b, _ := json.Marshal(s)
	return string(b)
}
