// Package render draws pictures of worksheets in pure Go, with the embedded
// Go fonts: a structural layout map (Layout) and a picture of what a person
// sees (Appearance).
package render

import (
	"fmt"
	"image"
	"image/color"
	"strconv"
	"strings"

	"golang.org/x/image/font"
	"office-mcp/internal/excel"
)

// Region is a named rectangle outlined on a layout, such as a table.
type Region struct {
	Kind string // "table" or "pivot"
	Name string
	Rect excel.Rect
}

// LayoutOptions configures Layout.
type LayoutOptions struct {
	// Title is drawn above the map, e.g. "Data!A1:BC7160".
	Title string
	// MaxPixels bounds the longer side of the image; default 2000.
	MaxPixels  int
	Regions    []Region
	Classifier *Classifier
}

// LayoutResult is the picture and the facts a caption needs.
type LayoutResult struct {
	Image *image.RGBA
	// RowsPerPixel and ColsPerPixel exceed 1 when blocks of cells share a
	// pixel; CellWidth and CellHeight are then 1.
	RowsPerPixel, ColsPerPixel int
	CellWidth, CellHeight      int
	Counts                     Counts
	HiddenRows, HiddenCols     int
	// TextShown reports whether cells were large enough to carry their text.
	TextShown bool
}

// Scale describes the cell-to-pixel scale in words.
func (r *LayoutResult) Scale() string {
	part := func(per, px int, unit string) string {
		if per > 1 {
			return fmt.Sprintf("1 px = %d %ss", per, unit)
		}
		return fmt.Sprintf("1 %s = %d px", unit, px)
	}
	return part(r.RowsPerPixel, r.CellHeight, "row") + ", " + part(r.ColsPerPixel, r.CellWidth, "column")
}

var (
	gridColor    = rgb(0xE5E7EB)
	headerInk    = rgb(0x4B5563)
	mergeColor   = rgb(0x374151)
	frozenColor  = rgb(0xC026D3)
	hiddenColor  = rgb(0x9F1239)
	regionColors = map[string]color.RGBA{"table": rgb(0x0F766E), "pivot": rgb(0x9D174D)}
)

const (
	layoutFont = 10.0
	titleH     = 22
	headH      = 16
	pad        = 8
	minWidth   = 520
)

// axis maps cell indices along one direction to pixels: per cells share each
// band of px pixels, starting at origin.
type axis struct {
	n, per, px, origin int
}

func (a axis) bands() int      { return (a.n + a.per - 1) / a.per }
func (a axis) length() int     { return a.bands() * a.px }
func (a axis) start(i int) int { return a.origin + (i/a.per)*a.px }
func (a axis) end(i int) int   { return a.origin + (i/a.per+1)*a.px }

// fitAxis picks the largest pixel size from ladder (descending) that is at
// most maxPx and fits n cells into avail pixels, aggregating cells when even
// one pixel each is too many.
func fitAxis(n, avail, maxPx int, ladder []int) axis {
	for _, px := range ladder {
		if px <= maxPx && n*px <= avail {
			return axis{n: n, per: 1, px: px}
		}
	}
	return axis{n: n, per: (n + avail - 1) / max(1, avail), px: 1}
}

var (
	rowLadder = []int{20, 18, 16, 14, 12, 10, 8, 6, 5, 4, 3, 2, 1}
	colLadder = []int{80, 64, 48, 40, 32, 24, 20, 16, 12, 10, 8, 6, 5, 4, 3, 2, 1}
)

// Layout draws a structural map of g: every cell coloured by Class, merges and
// regions outlined, frozen panes marked, row and column headers, a legend.
// app may be nil; it supplies merges, frozen panes and hidden rows/columns.
func Layout(g *excel.Grid, app *excel.Appearance, opt LayoutOptions) *LayoutResult {
	if opt.MaxPixels <= 0 {
		opt.MaxPixels = 2000
	}
	opt.MaxPixels = max(opt.MaxPixels, 400)
	fs := faces{}
	face := fs.get(regular, layoutFont)
	r := g.Rect
	R, C := r.Rows(), r.Cols()

	classes := make([]Class, len(g.Cells))
	res := &LayoutResult{}
	for i := range g.Cells {
		k := opt.Classifier.Classify(&g.Cells[i])
		classes[i] = k
		res.Counts[k]++
	}

	gutter := textWidth(face, strconv.Itoa(r.Row2)) + pad
	legend := newLegend(fs, res, app, opt.Regions)
	availW := opt.MaxPixels - gutter - pad
	availH := opt.MaxPixels - titleH - headH - 2*pad - legend.height(min(opt.MaxPixels, minWidth))
	rows := fitAxis(R, availH, 20, rowLadder)
	cols := fitAxis(C, availW, max(4*rows.px, 24), colLadder)
	rows.origin, cols.origin = titleH+headH, gutter
	res.RowsPerPixel, res.ColsPerPixel = rows.per, cols.per
	res.CellHeight, res.CellWidth = rows.px, cols.px

	width := min(max(gutter+cols.length()+pad, minWidth), max(opt.MaxPixels, gutter+cols.length()+pad))
	plotBottom := rows.origin + rows.length()
	height := plotBottom + pad + legend.height(width) + pad
	cv := newCanvas(width, height, classColors[Empty])
	plot := image.Rect(cols.origin, rows.origin, cols.origin+cols.length(), plotBottom)

	paintCells(cv, classes, rows, cols)
	merges := mergesIn(app, r)
	paintMerges(cv, g, classes, merges, rows, cols)
	if rows.per == 1 && cols.per == 1 && rows.px >= 14 && cols.px >= 32 {
		res.TextShown = true
		paintLayoutText(cv, fs, g, classes, merges, rows, cols)
	}
	paintRegions(cv, fs, opt.Regions, r, rows, cols, plot)
	if app != nil {
		paintFrozen(cv, app, r, rows, cols, plot)
		res.HiddenRows, res.HiddenCols = paintHidden(cv, app, rows, cols)
	}
	paintHeaders(cv, face, r, rows, cols)
	title := opt.Title
	if title != "" {
		title += "   ·   "
	}
	cv.text(fs.get(bold, 12), pad, 15, title+"layout   ·   "+res.Scale(), rgb(0x111111), image.Rect(0, 0, width, titleH))
	legend.draw(cv, pad, plotBottom+pad, width-pad)
	res.Image = cv.img
	return res
}

func mergesIn(app *excel.Appearance, r excel.Rect) []excel.Rect {
	if app == nil {
		return nil
	}
	var out []excel.Rect
	for _, m := range app.Merges {
		if _, ok := m.Intersect(r); ok {
			out = append(out, m)
		}
	}
	return out
}

// paintCells fills every band of cells with its class colour, or for an
// aggregated band, its Counts.Shade. Each cell is visited once.
func paintCells(cv *canvas, classes []Class, rows, cols axis) {
	// A 1 px separator between cells, along each axis where cells are big
	// enough to spare it, keeps column and row boundaries visible.
	insetX, insetY := 0, 0
	if cols.px >= 6 {
		insetX = 1
	}
	if rows.px >= 6 {
		insetY = 1
	}
	if insetX+insetY > 0 {
		cv.fill(image.Rect(cols.origin, rows.origin, cols.origin+cols.length(), rows.origin+rows.length()), gridColor)
	}
	C := cols.n
	for by := 0; by < rows.bands(); by++ {
		r0, r1 := by*rows.per, min(rows.n, (by+1)*rows.per)
		y := rows.origin + by*rows.px
		for bx := 0; bx < cols.bands(); bx++ {
			c0, c1 := bx*cols.per, min(C, (bx+1)*cols.per)
			var col color.RGBA
			if r1-r0 == 1 && c1-c0 == 1 {
				col = classColors[classes[r0*C+c0]]
			} else {
				var n Counts
				for i := r0; i < r1; i++ {
					for _, k := range classes[i*C+c0 : i*C+c1] {
						n[k]++
					}
				}
				col = n.Shade()
			}
			x := cols.origin + bx*cols.px
			cv.fill(image.Rect(x, y, x+cols.px-insetX, y+rows.px-insetY), col)
		}
	}
}

// cellBox is the pixel rectangle of the cells [c0..c1]×[r0..r1] (indices
// relative to the grid).
func cellBox(rows, cols axis, c0, r0, c1, r1 int) image.Rectangle {
	return image.Rect(cols.start(c0), rows.start(r0), cols.end(c1), rows.end(r1))
}

func paintMerges(cv *canvas, g *excel.Grid, classes []Class, merges []excel.Rect, rows, cols axis) {
	r := g.Rect
	for _, m := range merges {
		in, _ := m.Intersect(r)
		box := cellBox(rows, cols, in.Col1-r.Col1, in.Row1-r.Row1, in.Col2-r.Col1, in.Row2-r.Row1)
		if box.Dx() < 4 || box.Dy() < 4 {
			continue
		}
		if rows.per == 1 && cols.per == 1 && r.Contains(m.Col1, m.Row1) {
			k := classes[(m.Row1-r.Row1)*r.Cols()+(m.Col1-r.Col1)]
			cv.fill(box, classColors[k])
		}
		cv.outline(box, 1, mergeColor)
	}
}

// paintLayoutText writes each cell's value into it. Text overflows into empty
// cells to its right, as in Excel, so headings stay readable.
func paintLayoutText(cv *canvas, fs faces, g *excel.Grid, classes []Class, merges []excel.Rect, rows, cols axis) {
	r := g.Rect
	C := r.Cols()
	face := fs.get(regular, layoutFont)
	if rows.px >= 18 {
		face = fs.get(regular, 11)
	}
	ascent, descent := metrics(face)
	covered := func(col, row int) (excel.Rect, bool) {
		for _, m := range merges {
			if m.Contains(col, row) {
				return m, true
			}
		}
		return excel.Rect{}, false
	}
	for i := 0; i < r.Rows(); i++ {
		for j := 0; j < C; j++ {
			k := classes[i*C+j]
			if k == Empty {
				continue
			}
			cell := &g.Cells[i*C+j]
			s := layoutText(cell)
			if s == "" {
				continue
			}
			box := cellBox(rows, cols, j, i, j, i)
			if m, ok := covered(r.Col1+j, r.Row1+i); ok {
				in, _ := m.Intersect(r)
				box = cellBox(rows, cols, in.Col1-r.Col1, in.Row1-r.Row1, in.Col2-r.Col1, in.Row2-r.Row1)
			} else if k == Label {
				for e := j + 1; e < C && classes[i*C+e] == Empty && textWidth(face, s) > box.Dx()-4; e++ {
					if _, merged := covered(r.Col1+e, r.Row1+i); merged {
						break
					}
					box.Max.X = cols.end(e)
				}
			}
			inner := box.Inset(2)
			if inner.Dx() <= 2 {
				continue
			}
			s = fit(face, s, inner.Dx())
			x := inner.Min.X
			if k != Label {
				x = inner.Max.X - textWidth(face, s)
			}
			y := box.Min.Y + (box.Dy()+ascent-descent)/2
			cv.text(face, x, y, s, inkOn(classColors[k]), inner)
		}
	}
}

// layoutText is a cell's value, numbers shortened to four significant digits:
// the map shows magnitude and sign, not precision.
func layoutText(c *excel.Cell) string {
	if c.Kind != excel.Number {
		return c.Value
	}
	v, err := strconv.ParseFloat(c.Value, 64)
	if err != nil {
		return c.Value
	}
	s := strconv.FormatFloat(v, 'g', 4, 64)
	if strings.Contains(s, "e") {
		s = strings.Replace(strings.Replace(s, "e+0", "e", 1), "e-0", "e-", 1)
		s = strings.Replace(s, "e+", "e", 1)
	}
	return s
}

func paintRegions(cv *canvas, fs faces, regions []Region, r excel.Rect, rows, cols axis, plot image.Rectangle) {
	face := fs.get(bold, layoutFont)
	ascent, descent := metrics(face)
	for _, reg := range regions {
		in, ok := reg.Rect.Intersect(r)
		if !ok {
			continue
		}
		col, ok := regionColors[reg.Kind]
		if !ok {
			col = regionColors["table"]
		}
		box := cellBox(rows, cols, in.Col1-r.Col1, in.Row1-r.Row1, in.Col2-r.Col1, in.Row2-r.Row1)
		cv.outline(box, 2, col)
		label := reg.Kind + " " + reg.Name
		tag := image.Rect(box.Min.X, box.Min.Y, box.Min.X+textWidth(face, label)+6, box.Min.Y+ascent+descent+3).Intersect(plot)
		cv.fill(tag, col)
		cv.text(face, tag.Min.X+3, tag.Min.Y+ascent+1, label, rgb(0xFFFFFF), tag)
	}
}

// paintFrozen draws a dashed line under the frozen rows and right of the
// frozen columns, where they fall inside the picture.
func paintFrozen(cv *canvas, app *excel.Appearance, r excel.Rect, rows, cols axis, plot image.Rectangle) {
	if fr := app.FrozenRows; fr >= r.Row1 && fr < r.Row2 {
		y := rows.end(fr - r.Row1)
		cv.dashH(plot.Min.X, plot.Max.X, y-1, 2, 6, 3, frozenColor)
	}
	if fc := app.FrozenCols; fc >= r.Col1 && fc < r.Col2 {
		x := cols.end(fc - r.Col1)
		cv.dashV(x-1, plot.Min.Y, plot.Max.Y, 2, 6, 3, frozenColor)
	}
}

// paintHidden marks hidden rows and columns in the header gutters and returns
// how many there are inside the picture.
func paintHidden(cv *canvas, app *excel.Appearance, rows, cols axis) (hiddenRows, hiddenCols int) {
	for i, h := range app.RowHeights {
		if h == 0 && i < rows.n {
			hiddenRows++
			cv.fill(image.Rect(cols.origin-4, rows.start(i), cols.origin-1, rows.end(i)), hiddenColor)
		}
	}
	for j, w := range app.ColWidths {
		if w == 0 && j < cols.n {
			hiddenCols++
			cv.fill(image.Rect(cols.start(j), rows.origin-4, cols.end(j), rows.origin-1), hiddenColor)
		}
	}
	return hiddenRows, hiddenCols
}

// niceStep is the smallest of 1, 2, 5, 10, 20, 50, ... that is at least n.
func niceStep(n float64) int {
	for step := 1; ; step *= 10 {
		for _, m := range []int{1, 2, 5} {
			if float64(step*m) >= n {
				return step * m
			}
		}
	}
}

func paintHeaders(cv *canvas, face font.Face, r excel.Rect, rows, cols axis) {
	ascent, _ := metrics(face)
	// Columns: label every step-th column so labels never collide.
	colPx := float64(cols.px) / float64(cols.per)
	labelW := float64(textWidth(face, excel.ColumnName(r.Col2)) + 6)
	step := niceStep(labelW / colPx)
	headTop := rows.origin - headH
	for c := r.Col1; c <= r.Col2; c++ {
		if (c-r.Col1)%step != 0 {
			continue
		}
		name := excel.ColumnName(c)
		x0, x1 := cols.start(c-r.Col1), cols.end(c-r.Col1)
		x := x0 + 1
		if step == 1 && cols.per == 1 {
			x = (x0 + x1 - textWidth(face, name)) / 2
		} else {
			cv.vline(x0, rows.origin-4, rows.origin, headerInk)
		}
		cv.text(face, x, headTop+ascent+1, name, headerInk, image.Rect(x0, headTop, x0+int(float64(step)*colPx), rows.origin))
	}
	// Rows: label multiples of step, and the first row.
	rowPx := float64(rows.px) / float64(rows.per)
	step = niceStep(13 / rowPx)
	for row := r.Row1; row <= r.Row2; row++ {
		first := row == r.Row1
		if !first && row%step != 0 {
			continue
		}
		if first && step > 1 && (row/step+1)*step-row < step/2 {
			continue // too close to the next labelled row
		}
		label := strconv.Itoa(row)
		y0, y1 := rows.start(row-r.Row1), rows.end(row-r.Row1)
		y := (y0+y1+ascent)/2 - 1
		if step > 1 || rows.per > 1 {
			y = y0 + ascent/2
			cv.hline(cols.origin-4, cols.origin, y0, headerInk)
		}
		cv.text(face, cols.origin-6-textWidth(face, label), y, label, headerInk, image.Rect(0, y-ascent-1, cols.origin, y+4))
	}
}
