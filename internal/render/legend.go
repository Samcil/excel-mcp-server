package render

import (
	"image"
	"image/color"
	"strconv"

	"golang.org/x/image/font"
	"office-mcp/internal/excel"
)

type swatchKind uint8

const (
	swatchFill swatchKind = iota
	swatchOutline
	swatchDash
)

type legendItem struct {
	kind  swatchKind
	color color.RGBA
	label string
}

type legend struct {
	face  font.Face
	items []legendItem
}

const (
	swatch    = 12
	legendRow = 17
)

// newLegend lists every cell class with its count (absent classes too, so
// the key is the same on every picture), then the outline marks that appear.
func newLegend(fs faces, res *LayoutResult, app *excel.Appearance, regions []Region) *legend {
	l := &legend{face: fs.get(regular, layoutFont)}
	for k := Label; k < NumClasses; k++ {
		l.items = append(l.items, legendItem{swatchFill, classColors[k], k.String() + " " + Thousands(res.Counts[k])})
	}
	l.items = append(l.items, legendItem{swatchFill, classColors[Empty], "empty " + Thousands(res.Counts[Empty])})
	if app != nil && len(app.Merges) > 0 {
		l.items = append(l.items, legendItem{swatchOutline, mergeColor, "merged cells"})
	}
	seen := map[string]bool{}
	for _, r := range regions {
		if !seen[r.Kind] {
			seen[r.Kind] = true
			col, ok := regionColors[r.Kind]
			if !ok {
				col = regionColors["table"]
			}
			l.items = append(l.items, legendItem{swatchOutline, col, r.Kind})
		}
	}
	if app != nil && (app.FrozenRows > 0 || app.FrozenCols > 0) {
		l.items = append(l.items, legendItem{swatchDash, frozenColor, "frozen pane edge"})
	}
	if app != nil && hasZero(app.RowHeights, app.ColWidths) {
		l.items = append(l.items, legendItem{swatchFill, hiddenColor, "hidden rows/columns (edge marks)"})
	}
	return l
}

func hasZero(lists ...[]float64) bool {
	for _, list := range lists {
		for _, v := range list {
			if v == 0 {
				return true
			}
		}
	}
	return false
}

func (l *legend) itemWidth(it legendItem) int { return swatch + 4 + textWidth(l.face, it.label) + 14 }

// height is the legend's height when wrapped into width pixels.
func (l *legend) height(width int) int {
	lines, x := 1, 0
	for _, it := range l.items {
		w := l.itemWidth(it)
		if x > 0 && x+w > width-2*pad {
			lines++
			x = 0
		}
		x += w
	}
	return lines * legendRow
}

func (l *legend) draw(cv *canvas, x0, y0, maxX int) {
	ascent, _ := metrics(l.face)
	x, y := x0, y0
	for _, it := range l.items {
		w := l.itemWidth(it)
		if x > x0 && x+w > maxX {
			x, y = x0, y+legendRow
		}
		box := image.Rect(x, y+2, x+swatch, y+2+swatch)
		switch it.kind {
		case swatchFill:
			cv.fill(box, it.color)
			cv.outline(box, 1, rgb(0x9CA3AF))
		case swatchOutline:
			cv.outline(box, 2, it.color)
		case swatchDash:
			cv.dashH(box.Min.X, box.Max.X, box.Min.Y+swatch/2-1, 2, 4, 2, it.color)
		}
		cv.text(l.face, x+swatch+4, y+2+(swatch+ascent)/2-1, it.label, rgb(0x111111), image.Rect(x, y, x+w, y+legendRow))
		x += w
	}
}

// Thousands formats n with comma separators.
func Thousands(n int) string {
	s := strconv.Itoa(n)
	if n < 0 {
		return "-" + Thousands(-n)
	}
	for i := len(s) - 3; i > 0; i -= 3 {
		s = s[:i] + "," + s[i:]
	}
	return s
}
