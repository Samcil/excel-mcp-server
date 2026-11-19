// Package analysis understands a workbook's formulas: it groups cells into
// formula families, finds the functions, names, sheets and add-ins they use,
// resolves every reference to the cells it reads, and orders the calculation.
//
// It works on grids already read by a backend and does no I/O itself.
package analysis

import (
	"slices"
	"strings"

	"office-mcp/internal/excel"
)

// Pattern is everything about a formula that does not depend on which cell
// it sits in. Every cell of a filled-down or filled-right block has the same
// Pattern, so it is computed once per distinct R1C1 key rather than per cell.
type Pattern struct {
	// Key is the formula in R1C1 notation: relative references as offsets.
	Key       string
	Functions []string // upper case, without _xlfn./_xlws. prefixes, sorted
	UDFs      []UDF    // functions Excel does not provide, sorted by name
	Names     []NameRef
	Tables    []TableRef
	Refs      []RefTemplate
	// Sheets are the other-or-same sheets named in references, sorted.
	Sheets   []string
	Books    []string // external workbooks referenced, as written ("1" for [1])
	RefError bool     // contains #REF!: a reference whose target was deleted
	Volatile bool     // recalculates on every change (OFFSET, INDIRECT, NOW, ...)
	// Shape is Key with sheet names and literals erased; equal shapes across
	// sheets mean the sheets were built from the same template.
	Shape string
}

// UDF is a function call Excel cannot evaluate on its own.
type UDF struct {
	Name string
	// Source says where it comes from: "xll" (_xll. add-in), "vba" (_xludf.
	// or a plain unknown name: a VBA or add-in function), or the external
	// book or file named in the call.
	Source string
}

// NameRef is a defined name used in a formula.
type NameRef struct {
	Name  string
	Sheet string // explicit sheet qualifier (Sheet1!name), or ""
	Book  string // external book, or ""
}

// TableRef is a structured reference: Table1[[#This Row],[Qty]], or [@Qty]
// inside a table (Name "").
type TableRef struct {
	Name string
	Spec string
}

// RefTemplate is one reference with relative parts stored as offsets from
// the formula's cell, so it resolves for any cell of the family.
type RefTemplate struct {
	Book  string // "" for this workbook
	Sheet string // "" for the formula's own sheet
	A, B  End
}

// End is one end of a reference template. A relative axis holds an offset.
type End struct {
	Col, Row       int
	ColAbs, RowAbs bool
	HasCol, HasRow bool // false for whole-row or whole-column references
}

// At resolves the reference for a formula in (col, row). ok is false when a
// relative part falls off the grid, which Excel shows as #REF!.
func (t RefTemplate) At(col, row int) (excel.Rect, bool) {
	c1, r1, ok1 := t.A.at(col, row)
	c2, r2, ok2 := t.B.at(col, row)
	if !ok1 || !ok2 {
		return excel.Rect{}, false
	}
	if !t.A.HasCol { // whole rows
		c1, c2 = 1, excel.MaxCols
	}
	if !t.A.HasRow { // whole columns
		r1, r2 = 1, excel.MaxRows
	}
	return excel.Rect{Col1: min(c1, c2), Row1: min(r1, r2), Col2: max(c1, c2), Row2: max(r1, r2)}, true
}

// Over resolves the reference for every cell of block at once: the union of
// its translates, which for a rectangle of offsets is again a rectangle.
func (t RefTemplate) Over(block excel.Rect) (excel.Rect, bool) {
	a, ok1 := t.At(block.Col1, block.Row1)
	b, ok2 := t.At(block.Col2, block.Row2)
	switch {
	case ok1 && ok2:
		return a.Union(b), true
	case ok1:
		return a, true
	case ok2:
		return b, true
	}
	return excel.Rect{}, false
}

func (e End) at(col, row int) (c, r int, ok bool) {
	c, r = e.Col, e.Row
	if e.HasCol && !e.ColAbs {
		c = col + e.Col
	}
	if e.HasRow && !e.RowAbs {
		r = row + e.Row
	}
	ok = (!e.HasCol || (c >= 1 && c <= excel.MaxCols)) && (!e.HasRow || (r >= 1 && r <= excel.MaxRows))
	return c, r, ok
}

// relative turns an absolute-coordinate token end into a template end.
func relative(p coord, col, row int) End {
	e := End{Col: p.col, Row: p.row, ColAbs: p.colAbs, RowAbs: p.rowAbs, HasCol: p.col != 0, HasRow: p.row != 0}
	if e.HasCol && !e.ColAbs {
		e.Col -= col
	}
	if e.HasRow && !e.RowAbs {
		e.Row -= row
	}
	return e
}

// volatileFunctions recalculate whenever anything in the workbook changes.
var volatileFunctions = map[string]bool{
	"OFFSET": true, "INDIRECT": true, "NOW": true, "TODAY": true, "RAND": true,
	"RANDBETWEEN": true, "RANDARRAY": true, "CELL": true, "INFO": true,
}

// newPattern builds a Pattern from the tokens the lexer left for a formula
// at (col, row).
func newPattern(key string, toks []token, col, row int) *Pattern {
	p := &Pattern{Key: key}
	for _, t := range toks {
		switch t.kind {
		case tokRef:
			p.Refs = append(p.Refs, RefTemplate{Book: t.book, Sheet: t.sheet, A: relative(t.a, col, row), B: relative(t.b, col, row)})
			p.addSheet(t.book, t.sheet)
		case tokFunc:
			name, udf := classifyFunction(t)
			p.Functions = appendUnique(p.Functions, name)
			if udf != nil {
				if !slices.Contains(p.UDFs, *udf) {
					p.UDFs = append(p.UDFs, *udf)
				}
			}
			p.Volatile = p.Volatile || volatileFunctions[name]
			p.addSheet(t.book, "")
		case tokName:
			ref := NameRef{Name: t.text, Sheet: t.sheet, Book: t.book}
			if !slices.Contains(p.Names, ref) {
				p.Names = append(p.Names, ref)
			}
			p.addSheet(t.book, "")
		case tokTable:
			if ref := (TableRef{Name: t.text, Spec: t.spec}); !slices.Contains(p.Tables, ref) {
				p.Tables = append(p.Tables, ref)
			}
		case tokError:
			if t.text == "#REF!" {
				p.RefError = true
			}
			p.addSheet(t.book, t.sheet)
		}
	}
	slices.Sort(p.Functions)
	slices.Sort(p.Sheets)
	slices.SortFunc(p.UDFs, func(a, b UDF) int { return strings.Compare(a.Name, b.Name) })
	p.Shape = shapeOf(key)
	return p
}

func (p *Pattern) addSheet(book, sheet string) {
	if book != "" {
		p.Books = appendUnique(p.Books, book)
		return
	}
	if sheet != "" {
		p.Sheets = appendUnique(p.Sheets, sheet)
	}
}

// classifyFunction normalises a function name and says whether Excel itself
// can evaluate it.
func classifyFunction(t token) (string, *UDF) {
	name := t.text
	if t.book != "" || t.sheet != "" {
		src := t.book
		if src == "" {
			src = t.sheet
		}
		return name, &UDF{Name: name, Source: src}
	}
	upper := strings.ToUpper(name)
	switch {
	case strings.HasPrefix(upper, "_XLL."):
		return name[5:], &UDF{Name: name[5:], Source: "xll"}
	case strings.HasPrefix(upper, "_XLUDF."):
		return name[7:], &UDF{Name: name[7:], Source: "vba"}
	}
	for _, prefix := range []string{"_XLFN._XLWS.", "_XLFN.", "_XLWS."} {
		if strings.HasPrefix(upper, prefix) {
			return upper[len(prefix):], nil
		}
	}
	if ExcelBuiltins[upper] {
		return upper, nil
	}
	return name, &UDF{Name: name, Source: "vba"}
}

// shapeOf erases what legitimately differs between copies of a template
// sheet: string literals and sheet-name prefixes.
func shapeOf(key string) string {
	var b strings.Builder
	b.Grow(len(key))
	i := 0
	for i < len(key) {
		switch c := key[i]; {
		case c == '"':
			end := skipQuoted(key, i, '"')
			b.WriteString(`""`)
			i = end
		case c == '\'':
			end := skipQuoted(key, i, '\'')
			if end < len(key) && key[end] == '!' {
				b.WriteString("~!")
				i = end + 1
				continue
			}
			b.WriteString(key[i:end])
			i = end
		case isWordStart(c):
			w := wordEnd(key, i)
			if w < len(key) && key[w] == '!' {
				b.WriteString("~!")
				i = w + 1
				continue
			}
			b.WriteString(key[i:w])
			i = w
		default:
			b.WriteByte(c)
			i++
		}
	}
	return b.String()
}

func appendUnique(s []string, v string) []string {
	if slices.Contains(s, v) {
		return s
	}
	return append(s, v)
}

// Patterns interns formulas by R1C1 key. It is not safe for concurrent use;
// give each goroutine its own.
type Patterns struct {
	lx    lexer
	ids   map[string]int32
	items []*Pattern
}

// NewPatterns returns an empty interning table.
func NewPatterns() *Patterns { return &Patterns{ids: map[string]int32{}} }

// Intern returns the id of formula's pattern as seen from (col, row),
// tokenising it once and building the Pattern only the first time its key
// is seen.
func (ps *Patterns) Intern(formula string, col, row int) int32 {
	ps.lx.lex(formula, col, row)
	if id, ok := ps.ids[string(ps.lx.key)]; ok {
		return id
	}
	key := string(ps.lx.key)
	id := int32(len(ps.items))
	ps.items = append(ps.items, newPattern(key, ps.lx.toks, col, row))
	ps.ids[key] = id
	return id
}

// Get returns the pattern with the given id.
func (ps *Patterns) Get(id int32) *Pattern { return ps.items[id] }

// Len is the number of distinct patterns.
func (ps *Patterns) Len() int { return len(ps.items) }

// ParseFormula analyses a single formula as seen from (col, row).
func ParseFormula(formula string, col, row int) *Pattern {
	ps := NewPatterns()
	return ps.Get(ps.Intern(formula, col, row))
}
