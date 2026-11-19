package analysis

import (
	"cmp"
	"errors"
	"slices"

	"office-mcp/internal/excel"
)

// The dependency graph is built at two levels.
//
// Blocks are the rectangles of one formula family. A block's precedents are
// computed once from its pattern, not per cell: a relative reference
// translated over a rectangle of cells covers a rectangle, so the union is
// exact. Ordering blocks gives the calculation order a port follows, and a
// block that reads itself (B3:B100 = B2*x) is a recurrence: a loop over rows.
//
// Cells are ordered too, for exactness and for finding true circular
// references, with range references expanded only to the formula cells they
// contain.

// Block is one rectangle of one formula family.
type Block struct {
	Sheet  *Sheet
	Family *Family
	Rect   excel.Rect
	// Reads are the areas the block's formulas read.
	Reads []Area
	// Deps are indices of the blocks this one reads, itself included when it
	// is a recurrence.
	Deps []int
}

// Step is one unit of the calculation order: one block, or several that
// depend on each other and must be computed together.
type Step struct {
	Blocks []int // indices into Graph.Blocks
	// Recurrent is true when the step's blocks read their own cells, so they
	// are computed cell by cell (a loop) rather than as one vector operation.
	Recurrent bool
}

// Graph is a workbook's formula dependency graph.
type Graph struct {
	Model  *Model
	Blocks []*Block

	cells   []*cellIndex // per Model.Sheets index
	offsets []int        // first global node id per sheet
	sheetIx map[*Sheet]int
}

// Graph builds the block-level dependency graph of the sheets read.
func (m *Model) Graph() *Graph {
	g := &Graph{Model: m, sheetIx: map[*Sheet]int{}}
	bySheet := map[string][]int{}
	for si, s := range m.Sheets {
		g.sheetIx[s] = si
		for _, f := range s.Families() {
			for _, r := range f.Rects {
				b := &Block{Sheet: s, Family: f, Rect: r, Reads: m.AreasOver(s, f.Pattern, r)}
				bySheet[s.Name()] = append(bySheet[s.Name()], len(g.Blocks))
				g.Blocks = append(g.Blocks, b)
			}
		}
	}
	for _, b := range g.Blocks {
		for _, a := range b.Reads {
			for _, j := range bySheet[a.Sheet] {
				if _, ok := a.Rect.Intersect(g.Blocks[j].Rect); ok && !slices.Contains(b.Deps, j) {
					b.Deps = append(b.Deps, j)
				}
			}
		}
	}
	return g
}

// Steps orders the blocks so that every block comes after the blocks it
// reads (Tarjan's algorithm over the block graph; it emits each strongly
// connected component after everything it depends on).
func (g *Graph) Steps() []Step {
	n := len(g.Blocks)
	index := make([]int, n)
	low := make([]int, n)
	onStack := make([]bool, n)
	for i := range index {
		index[i] = -1
	}
	var stack []int
	var steps []Step
	next := 0
	var visit func(v int)
	visit = func(v int) {
		index[v], low[v] = next, next
		next++
		stack = append(stack, v)
		onStack[v] = true
		for _, w := range g.Blocks[v].Deps {
			if index[w] < 0 {
				visit(w)
				low[v] = min(low[v], low[w])
			} else if onStack[w] {
				low[v] = min(low[v], index[w])
			}
		}
		if low[v] != index[v] {
			return
		}
		var st Step
		for {
			w := stack[len(stack)-1]
			stack = stack[:len(stack)-1]
			onStack[w] = false
			st.Blocks = append(st.Blocks, w)
			if w == v {
				break
			}
		}
		slices.Reverse(st.Blocks)
		st.Recurrent = len(st.Blocks) > 1 || slices.Contains(g.Blocks[v].Deps, v)
		steps = append(steps, st)
	}
	for v := range n {
		if index[v] < 0 {
			visit(v)
		}
	}
	return steps
}

// Coverage marks which cells some formula reads.
type Coverage struct {
	// FormulaRead[si][i] is true when formula cell i of Model.Sheets[si] is
	// read by another formula or by extra areas.
	FormulaRead [][]bool
	// ConstantRead[si][i] likewise for constant cell i.
	ConstantRead [][]bool
}

// Coverage computes which cells are read by any block, plus extra areas
// (defined names, chart series). It is linear in cells plus areas: each area
// adds +1/-1 to a per-column difference array instead of visiting cells.
func (g *Graph) Coverage(extra []Area) *Coverage {
	m := g.Model
	byName := map[string]int{}
	for si, s := range m.Sheets {
		byName[s.Name()] = si
	}
	diffs := make([]map[int32][]int32, len(m.Sheets))
	cols := make([][]int32, len(m.Sheets))
	for si, s := range m.Sheets {
		diffs[si] = map[int32][]int32{}
		for _, c := range s.Formulas {
			cols[si] = append(cols[si], c.Col)
		}
		for _, c := range s.Constants {
			cols[si] = append(cols[si], c.Col)
		}
		slices.Sort(cols[si])
		cols[si] = slices.Compact(cols[si])
	}
	mark := func(a Area) {
		si, ok := byName[a.Sheet]
		if !ok {
			return
		}
		s := m.Sheets[si]
		r, ok := a.Rect.Intersect(s.Read)
		if !ok {
			return
		}
		lo, _ := slices.BinarySearch(cols[si], int32(r.Col1))
		for _, col := range cols[si][lo:] {
			if int(col) > r.Col2 {
				break
			}
			d := diffs[si][col]
			if d == nil {
				d = make([]int32, s.Read.Row2+2)
				diffs[si][col] = d
			}
			d[r.Row1]++
			d[r.Row2+1]--
		}
	}
	for _, b := range g.Blocks {
		for _, a := range b.Reads {
			mark(a)
		}
	}
	for _, a := range extra {
		mark(a)
	}
	for si := range diffs {
		for _, d := range diffs[si] {
			for i := 1; i < len(d); i++ {
				d[i] += d[i-1]
			}
		}
	}
	cov := &Coverage{FormulaRead: make([][]bool, len(m.Sheets)), ConstantRead: make([][]bool, len(m.Sheets))}
	for si, s := range m.Sheets {
		read := func(col, row int32) bool {
			d := diffs[si][col]
			return d != nil && d[row] > 0
		}
		cov.FormulaRead[si] = make([]bool, len(s.Formulas))
		for i, c := range s.Formulas {
			cov.FormulaRead[si][i] = read(c.Col, c.Row)
		}
		cov.ConstantRead[si] = make([]bool, len(s.Constants))
		for i, c := range s.Constants {
			cov.ConstantRead[si][i] = read(c.Col, c.Row)
		}
	}
	return cov
}

// --- Cell-level order ---------------------------------------------------

// ErrBudget reports that cell-level ordering was abandoned because the
// workbook's range references would take too long to expand.
var ErrBudget = errors.New("cell-level ordering exceeded its work budget")

// CellRef identifies one formula cell in the graph.
type CellRef struct {
	Sheet *Sheet
	Index int // into Sheet.Formulas
}

// Cell returns the formula cell referred to.
func (c CellRef) Cell() *FormulaCell { return &c.Sheet.Formulas[c.Index] }

// cellIndex finds a sheet's formula cells by column and row.
type cellIndex struct {
	cols []int32   // sorted distinct columns
	rows [][]int32 // per column, sorted rows
	idx  [][]int32 // per column, index into Sheet.Formulas
}

func newCellIndex(s *Sheet) *cellIndex {
	ix := &cellIndex{}
	pos := map[int32]int{}
	for i, c := range s.Formulas {
		p, ok := pos[c.Col]
		if !ok {
			p = len(ix.cols)
			pos[c.Col] = p
			ix.cols = append(ix.cols, c.Col)
			ix.rows = append(ix.rows, nil)
			ix.idx = append(ix.idx, nil)
		}
		ix.rows[p] = append(ix.rows[p], c.Row) // reading order keeps rows sorted
		ix.idx[p] = append(ix.idx[p], int32(i))
	}
	order := make([]int, len(ix.cols))
	for i := range order {
		order[i] = i
	}
	slices.SortFunc(order, func(a, b int) int { return cmp.Compare(ix.cols[a], ix.cols[b]) })
	sorted := &cellIndex{}
	for _, i := range order {
		sorted.cols = append(sorted.cols, ix.cols[i])
		sorted.rows = append(sorted.rows, ix.rows[i])
		sorted.idx = append(sorted.idx, ix.idx[i])
	}
	return sorted
}

// each calls fn for every formula cell inside r, stopping when fn returns false.
func (ix *cellIndex) each(r excel.Rect, fn func(i int32) bool) bool {
	lo, _ := slices.BinarySearch(ix.cols, int32(r.Col1))
	for p := lo; p < len(ix.cols) && int(ix.cols[p]) <= r.Col2; p++ {
		rows := ix.rows[p]
		start, _ := slices.BinarySearch(rows, int32(r.Row1))
		for k := start; k < len(rows) && int(rows[k]) <= r.Row2; k++ {
			if !fn(ix.idx[p][k]) {
				return false
			}
		}
	}
	return true
}

func (g *Graph) prepareCells() {
	if g.cells != nil {
		return
	}
	g.cells = make([]*cellIndex, len(g.Model.Sheets))
	g.offsets = make([]int, len(g.Model.Sheets)+1)
	for si, s := range g.Model.Sheets {
		g.cells[si] = newCellIndex(s)
		g.offsets[si+1] = g.offsets[si] + len(s.Formulas)
	}
}

func (g *Graph) ref(id int) CellRef {
	si, _ := slices.BinarySearch(g.offsets, id+1)
	si--
	return CellRef{Sheet: g.Model.Sheets[si], Index: id - g.offsets[si]}
}

// CellOrder orders every formula cell after the cells it reads and returns
// the circular references found: groups of cells that read each other, or a
// cell that reads itself. budget caps the number of edges examined; past it
// ErrBudget is returned.
//
// Cells are started block by block in calculation order, so cells of one
// family stay together in the order unless a recurrence interleaves them.
func (g *Graph) CellOrder(steps []Step, budget int) (order []CellRef, cycles [][]CellRef, err error) {
	g.prepareCells()
	m := g.Model
	total := g.offsets[len(g.offsets)-1]
	index := make([]int32, total)
	low := make([]int32, total)
	onStack := make([]bool, total)
	for i := range index {
		index[i] = -1
	}
	type areaKey struct {
		si   int
		rect excel.Rect
	}
	done := map[areaKey]bool{}
	sheetOf := map[string]int{}
	for si, s := range m.Sheets {
		sheetOf[s.Name()] = si
	}
	neighbours := func(id int) (out []int32, self bool, keys []areaKey) {
		cr := g.ref(id)
		fc := cr.Cell()
		si := g.sheetIx[cr.Sheet]
		for _, a := range m.AreasAt(cr.Sheet, cr.Sheet.Patterns.Get(fc.Pattern), int(fc.Col), int(fc.Row)) {
			tsi, ok := sheetOf[a.Sheet]
			if !ok {
				continue
			}
			k := areaKey{tsi, a.Rect}
			keys = append(keys, k)
			if done[k] {
				continue
			}
			base := int32(g.offsets[tsi])
			g.cells[tsi].each(a.Rect, func(i int32) bool {
				budget--
				w := base + i
				if int(w) == id && tsi == si {
					self = true
				} else {
					out = append(out, w)
				}
				return budget > 0
			})
		}
		return out, self, keys
	}

	type frame struct {
		v    int
		nbrs []int32
		k    int
		self bool
		keys []areaKey
	}
	var next int32
	var stack []int32
	var calls []frame
	start := func(v int) {
		index[v], low[v] = next, next
		next++
		stack = append(stack, int32(v))
		onStack[v] = true
		nb, self, keys := neighbours(v)
		calls = append(calls, frame{v: v, nbrs: nb, self: self, keys: keys})
	}
	run := func(root int) error {
		start(root)
		for len(calls) > 0 {
			if budget <= 0 {
				return ErrBudget
			}
			f := &calls[len(calls)-1]
			if f.k < len(f.nbrs) {
				w := f.nbrs[f.k]
				f.k++
				if index[w] < 0 {
					start(int(w))
				} else if onStack[w] {
					low[f.v] = min(low[f.v], index[w])
				}
				continue
			}
			v, self, keys := f.v, f.self, f.keys
			calls = calls[:len(calls)-1]
			if len(calls) > 0 {
				p := &calls[len(calls)-1]
				low[p.v] = min(low[p.v], low[v])
			}
			if low[v] != index[v] {
				continue
			}
			var scc []CellRef
			for {
				w := stack[len(stack)-1]
				stack = stack[:len(stack)-1]
				onStack[w] = false
				scc = append(scc, g.ref(int(w)))
				if int(w) == v {
					break
				}
			}
			slices.Reverse(scc)
			order = append(order, scc...)
			if len(scc) > 1 || self {
				cycles = append(cycles, scc)
			}
			for _, k := range keys {
				done[k] = true
			}
		}
		return nil
	}
	for _, st := range steps {
		for _, bi := range st.Blocks {
			b := g.Blocks[bi]
			si := g.sheetIx[b.Sheet]
			var roots []int32
			g.cells[si].each(b.Rect, func(i int32) bool {
				roots = append(roots, int32(g.offsets[si])+i)
				return true
			})
			for _, v := range roots {
				if index[v] >= 0 {
					continue
				}
				if err := run(int(v)); err != nil {
					return nil, nil, err
				}
			}
		}
	}
	return order, cycles, nil
}

// Run is a stretch of the cell order: consecutive cells of one family on one
// sheet forming a line down a column or along a row.
type Run struct {
	Sheet   *Sheet
	Pattern int32
	Rect    excel.Rect
}

// Runs compresses a cell order into runs, per sheet, keeping the order.
func Runs(order []CellRef) []Run {
	var out []Run
	last := map[*Sheet]int{} // index in out of the sheet's latest run
	for _, cr := range order {
		fc := cr.Cell()
		col, row := int(fc.Col), int(fc.Row)
		if i, ok := last[cr.Sheet]; ok {
			r := &out[i]
			if r.Pattern == fc.Pattern && extends(r.Rect, col, row) {
				r.Rect = r.Rect.Union(excel.Rect{Col1: col, Row1: row, Col2: col, Row2: row})
				continue
			}
		}
		last[cr.Sheet] = len(out)
		out = append(out, Run{Sheet: cr.Sheet, Pattern: fc.Pattern, Rect: excel.Rect{Col1: col, Row1: row, Col2: col, Row2: row}})
	}
	return out
}

// extends reports whether (col, row) continues r as a line: the next cell
// down a single column, or the next cell along a single row.
func extends(r excel.Rect, col, row int) bool {
	down := r.Col1 == r.Col2 && col == r.Col1 && row == r.Row2+1
	right := r.Row1 == r.Row2 && row == r.Row1 && col == r.Col2+1
	return down || right
}
