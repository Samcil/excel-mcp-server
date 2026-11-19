package render

import (
	"image"
	"image/color"
	"strconv"
	"strings"

	"golang.org/x/image/font"
	"office-mcp/internal/excel"
)

// Pixel geometry of Excel at 100% zoom on a 96 dpi screen. Column widths are
// stored in characters of the default font's widest digit (7 px for Calibri
// 11 and Arial 10, the defaults this approximates), padding included.
const (
	digitPx    = 7.0
	pxPerPoint = 96.0 / 72.0
	appHeadH   = 20
	defaultPt  = 11.0
)

var (
	sheetGridColor = rgb(0xD4D4D4)
	headerFill     = rgb(0xF2F2F2)
	headerLine     = rgb(0xBFBFBF)
	frozenLine     = rgb(0x6E6E6E)
)

// AppearanceOptions configures Appearance.
type AppearanceOptions struct {
	// MaxPixels is advisory here: use FitAppearance to choose the range.
	MaxPixels int
}

// ColumnPixels converts a width in characters to screen pixels.
func ColumnPixels(width float64) int {
	if width <= 0 {
		return 0
	}
	return int(width*digitPx + 0.5)
}

// RowPixels converts a height in points to screen pixels.
func RowPixels(height float64) int {
	if height <= 0 {
		return 0
	}
	return int(height*pxPerPoint + 0.5)
}

func appGutter(fs faces, lastRow int) int {
	return max(30, textWidth(fs.get(regular, 11), strconv.Itoa(lastRow))+12)
}

// FitAppearance returns the top-left part of app.Rect that fits in maxPixels
// on each side when drawn at 100% zoom, always at least one cell.
func FitAppearance(app *excel.Appearance, maxPixels int) excel.Rect {
	if maxPixels <= 0 {
		maxPixels = 2000
	}
	r := app.Rect
	x := appGutter(faces{}, r.Row2)
	out := excel.Rect{Col1: r.Col1, Row1: r.Row1, Col2: r.Col1, Row2: r.Row1}
	for j, w := range app.ColWidths {
		if x += ColumnPixels(w); x > maxPixels && j > 0 {
			break
		}
		out.Col2 = r.Col1 + j
	}
	y := appHeadH
	for i, h := range app.RowHeights {
		if y += RowPixels(h); y > maxPixels && i > 0 {
			break
		}
		out.Row2 = r.Row1 + i
	}
	return out
}

// sheetPainter draws one grid at 100% zoom.
type sheetPainter struct {
	cv     *canvas
	fs     faces
	g      *excel.Grid
	app    *excel.Appearance
	xs, ys []int // pixel edges: cell j spans [xs[j], xs[j+1])
	merge  []int32
	merges []excel.Rect
}

// Appearance draws g as Excel shows it: fills, gridlines, fonts, alignment,
// wrapping, borders, merges and frozen panes, with row and column headers.
// g.Rect must lie inside app.Rect; cells should carry Display text.
func Appearance(g *excel.Grid, app *excel.Appearance, _ AppearanceOptions) *image.RGBA {
	r := g.Rect
	p := &sheetPainter{fs: faces{}, g: g, app: app}
	p.xs = make([]int, r.Cols()+1)
	p.xs[0] = appGutter(p.fs, r.Row2)
	for j := 0; j < r.Cols(); j++ {
		p.xs[j+1] = p.xs[j] + ColumnPixels(app.ColWidths[r.Col1+j-app.Rect.Col1])
	}
	p.ys = make([]int, r.Rows()+1)
	p.ys[0] = appHeadH
	for i := 0; i < r.Rows(); i++ {
		p.ys[i+1] = p.ys[i] + RowPixels(app.RowHeights[r.Row1+i-app.Rect.Row1])
	}
	p.cv = newCanvas(p.xs[r.Cols()]+1, p.ys[r.Rows()]+1, rgb(0xFFFFFF))
	p.indexMerges()
	if app.ShowGridlines {
		p.gridlines()
	}
	p.fills()
	p.paintMerges()
	p.texts()
	p.borders()
	p.frozen()
	p.headers()
	return p.cv.img
}

func (p *sheetPainter) format(col, row int) *excel.CellFormat {
	if p.app.Rect.Contains(col, row) && len(p.app.Formats) > 0 {
		return p.app.FormatAt(col, row)
	}
	return &excel.CellFormat{HAlign: "general", VAlign: "bottom"}
}

func (p *sheetPainter) indexMerges() {
	r := p.g.Rect
	p.merge = make([]int32, r.Cells())
	for i := range p.merge {
		p.merge[i] = -1
	}
	for _, m := range p.app.Merges {
		in, ok := m.Intersect(r)
		if !ok {
			continue
		}
		p.merges = append(p.merges, m)
		k := int32(len(p.merges) - 1)
		for row := in.Row1; row <= in.Row2; row++ {
			for col := in.Col1; col <= in.Col2; col++ {
				p.merge[(row-r.Row1)*r.Cols()+col-r.Col1] = k
			}
		}
	}
}

func (p *sheetPainter) mergeAt(col, row int) (excel.Rect, bool) {
	r := p.g.Rect
	if k := p.merge[(row-r.Row1)*r.Cols()+col-r.Col1]; k >= 0 {
		return p.merges[k], true
	}
	return excel.Rect{}, false
}

// box is the pixel rectangle of the cells in rr, clipped to the grid.
func (p *sheetPainter) box(rr excel.Rect) image.Rectangle {
	r := p.g.Rect
	in, ok := rr.Intersect(r)
	if !ok {
		return image.Rectangle{}
	}
	return image.Rect(p.xs[in.Col1-r.Col1], p.ys[in.Row1-r.Row1], p.xs[in.Col2-r.Col1+1], p.ys[in.Row2-r.Row1+1])
}

func (p *sheetPainter) cellBox(col, row int) image.Rectangle {
	r := p.g.Rect
	return image.Rect(p.xs[col-r.Col1], p.ys[row-r.Row1], p.xs[col-r.Col1+1], p.ys[row-r.Row1+1])
}

func (p *sheetPainter) gridlines() {
	right, bottom := p.xs[len(p.xs)-1], p.ys[len(p.ys)-1]
	for j := 1; j < len(p.xs); j++ {
		if p.xs[j] > p.xs[j-1] {
			p.cv.vline(p.xs[j]-1, p.ys[0], bottom, sheetGridColor)
		}
	}
	for i := 1; i < len(p.ys); i++ {
		if p.ys[i] > p.ys[i-1] {
			p.cv.hline(p.xs[0], right, p.ys[i]-1, sheetGridColor)
		}
	}
}

func (p *sheetPainter) fills() {
	r := p.g.Rect
	for row := r.Row1; row <= r.Row2; row++ {
		for col := r.Col1; col <= r.Col2; col++ {
			if _, merged := p.mergeAt(col, row); merged {
				continue
			}
			if c, ok := hexColor(p.format(col, row).Fill); ok {
				p.cv.fill(p.cellBox(col, row), c)
			}
		}
	}
}

// paintMerges paints each merge as one cell in its anchor's fill, which also
// removes the gridlines inside it.
func (p *sheetPainter) paintMerges() {
	for _, m := range p.merges {
		b := p.box(m)
		if c, ok := hexColor(p.format(m.Col1, m.Row1).Fill); ok {
			p.cv.fill(b, c)
			continue
		}
		p.cv.fill(image.Rect(b.Min.X, b.Min.Y, b.Max.X-1, b.Max.Y-1), rgb(0xFFFFFF))
	}
}

func cellIsBlank(c *excel.Cell) bool { return c.Kind == excel.Empty && c.Formula == "" }

func (p *sheetPainter) texts() {
	g := p.g
	for i := range g.Cells {
		c := &g.Cells[i]
		if c.Kind == excel.Empty {
			continue
		}
		col, row := g.Rect.Col1+i%g.Rect.Cols(), g.Rect.Row1+i/g.Rect.Cols()
		box := p.cellBox(col, row)
		merged := false
		if m, ok := p.mergeAt(col, row); ok {
			if col != m.Col1 || row != m.Row1 {
				continue
			}
			box, merged = p.box(m), true
		}
		if box.Dx() <= 0 || box.Dy() <= 0 {
			continue
		}
		p.text(c, col, row, box, merged)
	}
}

// halign resolves "general" the way Excel does: numbers and dates right,
// booleans and errors centred, text left.
func halign(f *excel.CellFormat, k excel.Kind) string {
	if f.HAlign != "general" && f.HAlign != "" {
		switch f.HAlign {
		case "fill", "justify":
			return "left"
		}
		return f.HAlign
	}
	switch k {
	case excel.Number, excel.Date:
		return "right"
	case excel.Bool, excel.Error:
		return "center"
	}
	return "left"
}

func (p *sheetPainter) face(f *excel.CellFormat) font.Face {
	size := f.FontSize
	if size <= 0 {
		size = defaultPt
	}
	return p.fs.get(variantOf(f.Bold, f.Italic), size*pxPerPoint)
}

func (p *sheetPainter) text(c *excel.Cell, col, row int, box image.Rectangle, merged bool) {
	f := p.format(col, row)
	face := p.face(f)
	ink, ok := hexColor(f.FontColor)
	if !ok {
		ink = rgb(0x000000)
	}
	s := c.Display
	if s == "" {
		s = c.Value
	}
	align := halign(f, c.Kind)
	indent := f.Indent * 9
	inner := image.Rect(box.Min.X+3, box.Min.Y, box.Max.X-4, box.Max.Y-1)
	if align == "left" {
		inner.Min.X += indent
	} else if align == "right" {
		inner.Max.X -= indent
	}
	if f.Wrap && c.Kind == excel.Text {
		p.wrapped(face, f, s, align, inner, box, ink)
		return
	}
	s = strings.NewReplacer("\r\n", " ", "\n", " ", "\r", " ").Replace(s)
	w := textWidth(face, s)
	clip := box
	if c.Kind == excel.Number || c.Kind == excel.Date {
		if w > inner.Dx() {
			s = shrinkNumber(face, c, s, inner.Dx())
			w = textWidth(face, s)
		}
	} else if !merged && w > inner.Dx() {
		clip = p.overflow(col, row, align, w-inner.Dx(), box)
	}
	x := inner.Min.X
	switch align {
	case "right":
		x = inner.Max.X - w
	case "center":
		x = (inner.Min.X + inner.Max.X - w) / 2
	}
	y := baseline(face, f.VAlign, box, 1)
	p.cv.text(face, x, y, s, ink, clip)
	p.decorate(face, f, x, y, w, ink, clip)
}

// overflow widens clip across blank neighbours, as Excel lets unwrapped text
// spill into empty cells: rightwards for left-aligned text, leftwards for
// right-aligned, both ways for centred.
func (p *sheetPainter) overflow(col, row int, align string, need int, box image.Rectangle) image.Rectangle {
	r := p.g.Rect
	free := func(c int) bool {
		_, merged := p.mergeAt(c, row)
		return !merged && cellIsBlank(p.g.At(c, row))
	}
	clip := box
	if align == "left" || align == "center" {
		for c := col + 1; c <= r.Col2 && clip.Max.X-box.Max.X < need && free(c); c++ {
			clip.Max.X = p.xs[c-r.Col1+1]
		}
	}
	if align == "right" || align == "center" {
		for c := col - 1; c >= r.Col1 && box.Min.X-clip.Min.X < need && free(c); c-- {
			clip.Min.X = p.xs[c-r.Col1]
		}
	}
	return clip
}

// shrinkNumber makes a number fit as Excel does: a General number (display
// text that is itself a plain number) loses significant digits, going to
// scientific notation if need be; anything with a number format becomes ####.
func shrinkNumber(face font.Face, c *excel.Cell, s string, width int) string {
	if c.Kind == excel.Number {
		if _, err := strconv.ParseFloat(s, 64); err == nil {
			v, _ := strconv.ParseFloat(c.Value, 64)
			for prec := 10; prec >= 1; prec-- {
				t := strings.ToUpper(strconv.FormatFloat(v, 'g', prec, 64))
				if textWidth(face, t) <= width {
					return t
				}
			}
		}
	}
	hash := textWidth(face, "#")
	return strings.Repeat("#", max(1, width/max(1, hash)))
}

// baseline places one line of text vertically in box.
func baseline(face font.Face, valign string, box image.Rectangle, lines int) int {
	ascent, descent := metrics(face)
	lh := ascent + descent
	block := lh * lines
	switch valign {
	case "top":
		return box.Min.Y + 1 + ascent
	case "center":
		return box.Min.Y + (box.Dy()-1-block)/2 + ascent
	}
	return box.Max.Y - 2 - descent - (lines-1)*lh
}

func (p *sheetPainter) decorate(face font.Face, f *excel.CellFormat, x, y, w int, ink color.RGBA, clip image.Rectangle) {
	if !f.Underline && !f.Strike {
		return
	}
	ascent, _ := metrics(face)
	if f.Underline {
		p.cv.fill(image.Rect(x, y+2, x+w, y+3).Intersect(clip), ink)
	}
	if f.Strike {
		p.cv.fill(image.Rect(x, y-ascent/3, x+w, y-ascent/3+1).Intersect(clip), ink)
	}
}

func (p *sheetPainter) wrapped(face font.Face, f *excel.CellFormat, s, align string, inner, box image.Rectangle, ink color.RGBA) {
	lines := wrapLines(face, s, inner.Dx())
	ascent, descent := metrics(face)
	y := baseline(face, f.VAlign, box, len(lines))
	if f.VAlign == "bottom" && y-ascent < box.Min.Y {
		y = box.Min.Y + 1 + ascent // Excel shows the top of an overfull cell
	}
	for _, line := range lines {
		w := textWidth(face, line)
		x := inner.Min.X
		switch align {
		case "right":
			x = inner.Max.X - w
		case "center":
			x = (inner.Min.X + inner.Max.X - w) / 2
		}
		p.cv.text(face, x, y, line, ink, box)
		p.decorate(face, f, x, y, w, ink, box)
		y += ascent + descent
	}
}

// wrapLines breaks s at spaces (and its own line breaks) into lines no wider
// than width; a word longer than a line is broken where it overflows.
func wrapLines(face font.Face, s string, width int) []string {
	var out []string
	for _, para := range strings.Split(strings.ReplaceAll(s, "\r\n", "\n"), "\n") {
		line := ""
		for _, word := range strings.Fields(para) {
			next := word
			if line != "" {
				next = line + " " + word
			}
			if textWidth(face, next) <= width || line == "" && textWidth(face, word) <= width {
				line = next
				continue
			}
			if line != "" {
				out = append(out, line)
			}
			for textWidth(face, word) > width {
				head := fit(face, word, width)
				if head == "" {
					head = word[:1]
				}
				out = append(out, head)
				word = word[len(head):]
			}
			line = word
		}
		out = append(out, line)
	}
	return out
}

// edgeWidth maps an Excel border style to a line thickness and dash pattern
// (on, off pixels; 0 off means solid).
func edgeWidth(style string) (thick, on, off int) {
	switch style {
	case "thin":
		return 1, 1, 0
	case "hair", "dotted":
		return 1, 1, 1
	case "dashed", "dashDot", "dashDotDot":
		return 1, 3, 1
	case "medium":
		return 2, 1, 0
	case "mediumDashed", "mediumDashDot", "mediumDashDotDot", "slantDashDot":
		return 2, 6, 2
	case "thick", "double":
		return 3, 1, 0
	}
	return 1, 1, 0
}

func (p *sheetPainter) borders() {
	r := p.g.Rect
	for row := r.Row1; row <= r.Row2; row++ {
		for col := r.Col1; col <= r.Col2; col++ {
			f := p.format(col, row)
			if f.Borders == [4]excel.Edge{} {
				continue
			}
			b := p.cellBox(col, row)
			if b.Dx() == 0 || b.Dy() == 0 {
				continue
			}
			p.edge(f.Borders[0], b.Min.X-1, b.Min.Y-1, b.Max.Y, true)
			p.edge(f.Borders[1], b.Min.Y-1, b.Min.X-1, b.Max.X, false)
			p.edge(f.Borders[2], b.Max.X-1, b.Min.Y-1, b.Max.Y, true)
			p.edge(f.Borders[3], b.Max.Y-1, b.Min.X-1, b.Max.X, false)
		}
	}
}

// edge draws one border line on the pixel line at, from lo to hi.
func (p *sheetPainter) edge(e excel.Edge, at, lo, hi int, vertical bool) {
	if e.Style == "" {
		return
	}
	ink, ok := hexColor(e.Color)
	if !ok {
		ink = rgb(0x000000)
	}
	thick, on, off := edgeWidth(e.Style)
	offsets := []int{at - (thick-1)/2}
	if e.Style == "double" {
		offsets = []int{at - 1, at + 1}
		thick = 1
	}
	for _, o := range offsets {
		switch {
		case vertical && off == 0:
			p.cv.fill(image.Rect(o, lo, o+thick, hi), ink)
		case vertical:
			p.cv.dashV(o, lo, hi, thick, on, off, ink)
		case off == 0:
			p.cv.fill(image.Rect(lo, o, hi, o+thick), ink)
		default:
			p.cv.dashH(lo, hi, o, thick, on, off, ink)
		}
	}
}

func (p *sheetPainter) frozen() {
	r := p.g.Rect
	if fr := p.app.FrozenRows; fr >= r.Row1 && fr < r.Row2 {
		p.cv.hline(p.xs[0], p.xs[len(p.xs)-1], p.ys[fr-r.Row1+1]-1, frozenLine)
	}
	if fc := p.app.FrozenCols; fc >= r.Col1 && fc < r.Col2 {
		p.cv.vline(p.xs[fc-r.Col1+1]-1, p.ys[0], p.ys[len(p.ys)-1], frozenLine)
	}
}

func (p *sheetPainter) headers() {
	r := p.g.Rect
	face := p.fs.get(regular, 11)
	ascent, descent := metrics(face)
	right, bottom := p.xs[len(p.xs)-1], p.ys[len(p.ys)-1]
	p.cv.fill(image.Rect(0, 0, right+1, appHeadH), headerFill)
	p.cv.fill(image.Rect(0, 0, p.xs[0], bottom+1), headerFill)
	p.cv.hline(0, right+1, appHeadH-1, headerLine)
	p.cv.vline(p.xs[0]-1, 0, bottom+1, headerLine)
	ink := rgb(0x404040)
	for j := 0; j < r.Cols(); j++ {
		x0, x1 := p.xs[j], p.xs[j+1]
		if x1 == x0 {
			continue
		}
		name := excel.ColumnName(r.Col1 + j)
		p.cv.vline(x1-1, 0, appHeadH, headerLine)
		p.cv.text(face, (x0+x1-textWidth(face, name))/2, (appHeadH+ascent-descent)/2, name, ink, image.Rect(x0, 0, x1-1, appHeadH))
	}
	for i := 0; i < r.Rows(); i++ {
		y0, y1 := p.ys[i], p.ys[i+1]
		if y1 == y0 {
			continue
		}
		label := strconv.Itoa(r.Row1 + i)
		p.cv.hline(0, p.xs[0], y1-1, headerLine)
		p.cv.text(face, (p.xs[0]-textWidth(face, label))/2, (y0+y1+ascent-descent)/2, label, ink, image.Rect(0, y0, p.xs[0]-1, y1-1))
	}
}
