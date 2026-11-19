package analysis

import (
	"cmp"
	"slices"
	"strings"
	"sync"

	"office-mcp/internal/excel"
)

// FormulaCell is one cell holding a formula.
type FormulaCell struct {
	Col, Row int32
	Pattern  int32 // id in the sheet's Patterns
	Kind     excel.Kind
	Formula  string
	Value    string // last saved result
}

func (c FormulaCell) cellRect() excel.Rect {
	return excel.Rect{Col1: int(c.Col), Row1: int(c.Row), Col2: int(c.Col), Row2: int(c.Row)}
}

// ConstCell is one non-empty cell without a formula.
type ConstCell struct {
	Col, Row int32
	Kind     excel.Kind
	Value    string
}

// Sheet is what was learnt from reading one worksheet's cells once. It is
// immutable after Scan, apart from lazily computed families, and so may be
// cached and shared.
type Sheet struct {
	Info excel.SheetInfo
	// Read is the rectangle actually read; smaller than the used range when
	// Sampled.
	Read      excel.Rect
	Sampled   bool
	Formulas  []FormulaCell // reading order
	Constants []ConstCell   // reading order
	Patterns  *Patterns
	Err       error // the sheet could not be read; everything else is empty

	familiesOnce sync.Once
	families     []*Family
}

// Name is the sheet's name.
func (s *Sheet) Name() string { return s.Info.Name }

// Scan analyses a grid read from the sheet described by info. sampled says
// the grid covers only part of the used range.
func Scan(info excel.SheetInfo, g *excel.Grid, sampled bool) *Sheet {
	s := &Sheet{Info: info, Read: g.Rect, Sampled: sampled, Patterns: NewPatterns()}
	g.Each(func(col, row int, c *excel.Cell) {
		if c.Formula != "" {
			s.Formulas = append(s.Formulas, FormulaCell{
				Col: int32(col), Row: int32(row), Kind: c.Kind,
				Pattern: s.Patterns.Intern(c.Formula, col, row),
				Formula: c.Formula, Value: c.Value,
			})
			return
		}
		s.Constants = append(s.Constants, ConstCell{Col: int32(col), Row: int32(row), Kind: c.Kind, Value: c.Value})
	})
	return s
}

// Failed records a sheet that could not be read.
func Failed(info excel.SheetInfo, err error) *Sheet {
	return &Sheet{Info: info, Err: err, Patterns: NewPatterns()}
}

// NonEmpty is the number of non-empty cells read.
func (s *Sheet) NonEmpty() int { return len(s.Formulas) + len(s.Constants) }

// ErrorCells counts cells whose saved value is an Excel error.
func (s *Sheet) ErrorCells() int {
	n := 0
	for i := range s.Formulas {
		if s.Formulas[i].Kind == excel.Error {
			n++
		}
	}
	for i := range s.Constants {
		if s.Constants[i].Kind == excel.Error {
			n++
		}
	}
	return n
}

// TextOnly reports whether every constant is text and there are no formulas:
// a notes or read-me sheet.
func (s *Sheet) TextOnly() bool {
	if len(s.Formulas) > 0 || len(s.Constants) == 0 {
		return false
	}
	for i := range s.Constants {
		if s.Constants[i].Kind != excel.Text {
			return false
		}
	}
	return true
}

// Covers reports whether r lies wholly inside the area read, so a count of
// cells in r is exact.
func (s *Sheet) Covers(r excel.Rect) bool {
	if s.Err != nil {
		return false
	}
	in, ok := r.Intersect(s.Info.UsedRange)
	if !ok {
		return true // nothing outside the used range to miss
	}
	got, ok := in.Intersect(s.Read)
	return ok && got == in
}

// CountIn counts the formula and constant cells read inside r.
func (s *Sheet) CountIn(r excel.Rect) (formulas, constants int) {
	return countIn(s.Formulas, r, func(c *FormulaCell) (int32, int32) { return c.Col, c.Row }),
		countIn(s.Constants, r, func(c *ConstCell) (int32, int32) { return c.Col, c.Row })
}

func countIn[T any](cells []T, r excel.Rect, at func(*T) (int32, int32)) int {
	lo, _ := slices.BinarySearchFunc(cells, int32(r.Row1), func(c T, row int32) int {
		_, cr := at(&c)
		return cmp.Compare(cr, row)
	})
	n := 0
	for i := lo; i < len(cells); i++ {
		col, row := at(&cells[i])
		if int(row) > r.Row2 {
			break
		}
		if int(col) >= r.Col1 && int(col) <= r.Col2 {
			n++
		}
	}
	return n
}

// Family is one formula pattern on one sheet: every cell whose formula is the
// same in R1C1 terms, which is what filling down or right produces.
type Family struct {
	ID      int // 1-based, most cells first
	Pattern *Pattern
	// PatternID is the pattern's id in the sheet's Patterns.
	PatternID int32
	Count     int
	// Rects cover the family's cells exactly, in column then row order.
	Rects []excel.Rect
	// First is the top-left cell, the family's representative.
	First  FormulaCell
	Errors int // cells whose saved value is an error
}

// Families groups the sheet's formula cells by pattern, largest first.
func (s *Sheet) Families() []*Family {
	s.familiesOnce.Do(func() { s.families = buildFamilies(s) })
	return s.families
}

// FamilyOf returns the family a pattern id belongs to.
func (s *Sheet) FamilyOf(pattern int32) *Family {
	for _, f := range s.Families() {
		if f.PatternID == pattern {
			return f
		}
	}
	return nil
}

func buildFamilies(s *Sheet) []*Family {
	byPattern := make([]*Family, s.Patterns.Len())
	cells := make([][][2]int32, s.Patterns.Len())
	var out []*Family
	for _, fc := range s.Formulas {
		f := byPattern[fc.Pattern]
		if f == nil {
			f = &Family{Pattern: s.Patterns.Get(fc.Pattern), PatternID: fc.Pattern, First: fc}
			byPattern[fc.Pattern] = f
			out = append(out, f)
		}
		f.Count++
		if fc.Kind == excel.Error {
			f.Errors++
		}
		cells[fc.Pattern] = append(cells[fc.Pattern], [2]int32{fc.Col, fc.Row})
	}
	for _, f := range out {
		f.Rects = CompressCells(cells[f.PatternID])
	}
	slices.SortStableFunc(out, func(a, b *Family) int {
		if a.Count != b.Count {
			return b.Count - a.Count
		}
		return cmp.Or(cmp.Compare(a.First.Row, b.First.Row), cmp.Compare(a.First.Col, b.First.Col))
	})
	for i, f := range out {
		f.ID = i + 1
	}
	return out
}

// CompressCells covers a set of (col, row) cells exactly with rectangles:
// vertical runs per column, then neighbouring columns with identical runs
// merged. Input order does not matter.
func CompressCells(cells [][2]int32) []excel.Rect {
	if len(cells) == 0 {
		return nil
	}
	sorted := slices.Clone(cells)
	slices.SortFunc(sorted, func(a, b [2]int32) int {
		return cmp.Or(cmp.Compare(a[0], b[0]), cmp.Compare(a[1], b[1]))
	})
	type run struct{ col, r1, r2 int }
	var runs []run
	for _, c := range sorted {
		col, row := int(c[0]), int(c[1])
		if n := len(runs); n > 0 && runs[n-1].col == col && runs[n-1].r2 == row-1 {
			runs[n-1].r2 = row
			continue
		} else if n > 0 && runs[n-1].col == col && runs[n-1].r2 == row {
			continue
		}
		runs = append(runs, run{col, row, row})
	}
	// Merge a run into an open rectangle with the same rows ending one column left.
	open := map[[2]int]int{} // (r1, r2) -> index in out
	var out []excel.Rect
	for _, r := range runs {
		k := [2]int{r.r1, r.r2}
		if i, ok := open[k]; ok && out[i].Col2 == r.col-1 {
			out[i].Col2 = r.col
			continue
		}
		open[k] = len(out)
		out = append(out, excel.Rect{Col1: r.col, Row1: r.r1, Col2: r.col, Row2: r.r2})
	}
	return out
}

// Fingerprint identifies the sheet's formula structure: the sorted set of
// family shapes. Sheets built from one template share it even when they
// point at different sheets or label themselves differently. It is "" for a
// sheet without formulas.
func (s *Sheet) Fingerprint() string {
	fams := s.Families()
	shapes := make([]string, 0, len(fams))
	for _, f := range fams {
		shapes = appendUnique(shapes, f.Pattern.Shape)
	}
	slices.Sort(shapes)
	return strings.Join(shapes, "\n")
}

// RectsString renders rectangles as a comma-separated A1 list, at most limit
// of them, noting how many more there are.
func RectsString(rects []excel.Rect, limit int) string {
	var b strings.Builder
	for i, r := range rects {
		if limit > 0 && i == limit {
			b.WriteString(" … +")
			b.WriteString(itoa(len(rects) - limit))
			b.WriteString(" more")
			break
		}
		if i > 0 {
			b.WriteString(", ")
		}
		b.WriteString(r.String())
	}
	return b.String()
}
