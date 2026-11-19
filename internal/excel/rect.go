// Package excel is the domain model shared by every Excel backend and tool:
// cell coordinates, cell grids, workbook facts, and the capability interfaces a
// backend implements. It has no dependency on any backend.
package excel

import (
	"fmt"
	"strconv"
	"strings"
)

// Excel's hard grid limits.
const (
	MaxRows = 1_048_576
	MaxCols = 16_384
)

// Rect is an inclusive, 1-based cell rectangle, e.g. B2:D10 is
// {Col1: 2, Row1: 2, Col2: 4, Row2: 10}. The zero Rect means "no cells".
type Rect struct {
	Col1, Row1, Col2, Row2 int
}

// IsZero reports whether r covers no cells.
func (r Rect) IsZero() bool { return r == Rect{} }

// Rows is the number of rows in r.
func (r Rect) Rows() int {
	if r.IsZero() {
		return 0
	}
	return r.Row2 - r.Row1 + 1
}

// Cols is the number of columns in r.
func (r Rect) Cols() int {
	if r.IsZero() {
		return 0
	}
	return r.Col2 - r.Col1 + 1
}

// Cells is the number of cells in r.
func (r Rect) Cells() int { return r.Rows() * r.Cols() }

// Contains reports whether the cell (col, row) lies inside r.
func (r Rect) Contains(col, row int) bool {
	return col >= r.Col1 && col <= r.Col2 && row >= r.Row1 && row <= r.Row2
}

// Intersect returns the overlap of r and o, and whether there is one.
func (r Rect) Intersect(o Rect) (Rect, bool) {
	out := Rect{max(r.Col1, o.Col1), max(r.Row1, o.Row1), min(r.Col2, o.Col2), min(r.Row2, o.Row2)}
	if out.Col1 > out.Col2 || out.Row1 > out.Row2 {
		return Rect{}, false
	}
	return out, true
}

// Union returns the smallest rectangle covering r and o.
func (r Rect) Union(o Rect) Rect {
	if r.IsZero() {
		return o
	}
	if o.IsZero() {
		return r
	}
	return Rect{min(r.Col1, o.Col1), min(r.Row1, o.Row1), max(r.Col2, o.Col2), max(r.Row2, o.Row2)}
}

// Pages splits r into consecutive row bands of at most maxCells cells each
// (at least one row per band), in reading order.
func (r Rect) Pages(maxCells int) []Rect {
	if r.IsZero() {
		return nil
	}
	rowsPerPage := max(1, maxCells/max(1, r.Cols()))
	pages := make([]Rect, 0, (r.Rows()+rowsPerPage-1)/rowsPerPage)
	for row := r.Row1; row <= r.Row2; row += rowsPerPage {
		pages = append(pages, Rect{r.Col1, row, r.Col2, min(r.Row2, row+rowsPerPage-1)})
	}
	return pages
}

// String renders r in A1 notation; a single cell renders without a colon.
func (r Rect) String() string {
	if r.IsZero() {
		return ""
	}
	if r.Col1 == r.Col2 && r.Row1 == r.Row2 {
		return CellName(r.Col1, r.Row1)
	}
	return CellName(r.Col1, r.Row1) + ":" + CellName(r.Col2, r.Row2)
}

// ParseRect parses "A1", "A1:C3" or "$A$1:$C$3". Corners may come in any
// order; the result is normalised so Col1 <= Col2 and Row1 <= Row2. A sheet
// prefix ("Sheet1!A1") is rejected: callers pass the sheet separately.
func ParseRect(s string) (Rect, error) {
	s = strings.TrimSpace(s)
	if strings.Contains(s, "!") {
		return Rect{}, fmt.Errorf("range %q includes a sheet name; pass the sheet separately", s)
	}
	first, second, isRange := strings.Cut(s, ":")
	c1, r1, err := ParseCell(first)
	if err != nil {
		return Rect{}, fmt.Errorf("invalid range %q: %w", s, err)
	}
	c2, r2 := c1, r1
	if isRange {
		if c2, r2, err = ParseCell(second); err != nil {
			return Rect{}, fmt.Errorf("invalid range %q: %w", s, err)
		}
	}
	return Rect{min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)}, nil
}

// MustParseRect is ParseRect for literals in tests and tables; it panics on error.
func MustParseRect(s string) Rect {
	r, err := ParseRect(s)
	if err != nil {
		panic(err)
	}
	return r
}

// ParseCell parses a single A1 reference ("B7", "$B$7") into 1-based column and row.
func ParseCell(s string) (col, row int, err error) {
	i := 0
	if i < len(s) && s[i] == '$' {
		i++
	}
	start := i
	for i < len(s) && isLetter(s[i]) {
		col = col*26 + int(upper(s[i])-'A'+1)
		if col > MaxCols {
			return 0, 0, fmt.Errorf("column beyond %s in %q", ColumnName(MaxCols), s)
		}
		i++
	}
	if i == start {
		return 0, 0, fmt.Errorf("missing column letters in %q", s)
	}
	if i < len(s) && s[i] == '$' {
		i++
	}
	if i == len(s) {
		return 0, 0, fmt.Errorf("missing row number in %q", s)
	}
	row, err = strconv.Atoi(s[i:])
	if err != nil || row < 1 || row > MaxRows {
		return 0, 0, fmt.Errorf("invalid row number in %q", s)
	}
	return col, row, nil
}

// CellName renders 1-based (col, row) as A1 notation.
func CellName(col, row int) string {
	return ColumnName(col) + strconv.Itoa(row)
}

// ColumnName renders a 1-based column number as letters (1 → A, 27 → AA).
func ColumnName(col int) string {
	var buf [3]byte // XFD is the widest column
	i := len(buf)
	for col > 0 {
		col--
		i--
		buf[i] = byte('A' + col%26)
		col /= 26
	}
	return string(buf[i:])
}

func isLetter(c byte) bool { return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') }

func upper(c byte) byte {
	if c >= 'a' {
		return c - 'a' + 'A'
	}
	return c
}
