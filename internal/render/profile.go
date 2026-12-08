package render

import (
	"slices"

	"office-mcp/internal/excel"
)

// Run is a stretch of consecutive columns that share a dominant class, as
// Counts.Dominant decides it.
type Run struct {
	From, To int // absolute column numbers
	Class    Class
}

// Band is a stretch of consecutive rows whose cells have the same class
// column by column: a heading row, then a block of rows filled down.
type Band struct {
	From, To int // absolute row numbers
	// Kinds are the distinct non-empty classes of the band's rows, in the
	// order they first appear left to right.
	Kinds []Class
}

// Columns summarises g, for a reader who cannot see the picture, as runs of
// columns with the same dominant class.
func Columns(g *excel.Grid) []Run { return ColumnsWith(g, nil) }

// ColumnsWith summarises g using cl to classify each cell.
func ColumnsWith(g *excel.Grid, cl *Classifier) []Run {
	r := g.Rect
	C := r.Cols()
	counts := make([]Counts, C)
	for i := range g.Cells {
		counts[i%C][cl.Classify(&g.Cells[i])]++
	}
	var runs []Run
	for j := range counts {
		k := counts[j].Dominant()
		if n := len(runs); n > 0 && runs[n-1].Class == k {
			runs[n-1].To = r.Col1 + j
			continue
		}
		runs = append(runs, Run{From: r.Col1 + j, To: r.Col1 + j, Class: k})
	}
	return runs
}

// Rows summarises g as bands of rows with an identical class pattern.
func Rows(g *excel.Grid) []Band { return RowsWith(g, nil) }

// RowsWith summarises g as bands of rows using cl to classify each cell.
func RowsWith(g *excel.Grid, cl *Classifier) []Band {
	r := g.Rect
	C := r.Cols()
	prev := make([]Class, C)
	cur := make([]Class, C)
	var bands []Band
	for i := 0; i < r.Rows(); i++ {
		for j := range cur {
			cur[j] = cl.Classify(&g.Cells[i*C+j])
		}
		if n := len(bands); n > 0 && slices.Equal(cur, prev) {
			bands[n-1].To = r.Row1 + i
			continue
		}
		b := Band{From: r.Row1 + i, To: r.Row1 + i}
		for _, k := range cur {
			if k != Empty && !slices.Contains(b.Kinds, k) {
				b.Kinds = append(b.Kinds, k)
			}
		}
		bands = append(bands, b)
		prev, cur = cur, prev
	}
	return bands
}
