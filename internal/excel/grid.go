package excel

// Kind classifies what a cell holds.
type Kind uint8

const (
	Empty Kind = iota
	Number
	Text
	Bool
	Date // stored as a serial, reported as ISO-8601 in Cell.Value
	Error
)

func (k Kind) String() string {
	return [...]string{"empty", "number", "text", "bool", "date", "error"}[k]
}

// Cell is one cell's content as read from a backend.
//
// Value is the stored value, never the number-format-applied text: a rate
// stored as 0.0219745 and shown as "2.20%" has Value "0.0219745". Reporting the
// display text would force every reader to guess whether a number is a
// fraction or a percentage. Dates are the one exception: their serial (46142)
// is meaningless, so Value carries ISO-8601 ("2026-04-30") instead.
type Cell struct {
	Value   string
	Formula string // with its leading "=", or "" for a constant
	Display string // number-format-applied text; filled only when Want includes Display
	Kind    Kind
}

// Want selects which parts of each cell a read fills in. Reading only what is
// needed matters on COM, where every part is a separate cross-process call.
type Want uint8

const (
	Values Want = 1 << iota
	Formulas
	Display
)

// Has reports whether w includes every part in part.
func (w Want) Has(part Want) bool { return w&part == part }

// Grid is a rectangle of cells stored row-major in one flat slice, so a scan
// walks memory in order and the whole grid is a single allocation.
type Grid struct {
	Rect  Rect
	Cells []Cell
}

// NewGrid allocates an empty grid covering r.
func NewGrid(r Rect) *Grid {
	return &Grid{Rect: r, Cells: make([]Cell, r.Cells())}
}

// At returns the cell at absolute sheet coordinates (col, row), which must lie
// inside g.Rect.
func (g *Grid) At(col, row int) *Cell {
	return &g.Cells[(row-g.Rect.Row1)*g.Rect.Cols()+(col-g.Rect.Col1)]
}

// Row returns the i-th row of the grid (0-based, relative to g.Rect).
func (g *Grid) Row(i int) []Cell {
	cols := g.Rect.Cols()
	return g.Cells[i*cols : (i+1)*cols]
}

// Each calls fn for every non-empty cell in reading order, with absolute
// coordinates. Cells holding only a formula that evaluated to "" are visited.
func (g *Grid) Each(fn func(col, row int, c *Cell)) {
	cols := g.Rect.Cols()
	for i := range g.Cells {
		c := &g.Cells[i]
		if c.Kind == Empty && c.Formula == "" {
			continue
		}
		fn(g.Rect.Col1+i%cols, g.Rect.Row1+i/cols, c)
	}
}
