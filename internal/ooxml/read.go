package ooxml

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"strconv"

	"office-mcp/internal/excel"
)

// scan streams a worksheet part once, calling emit for every cell it holds,
// in row order. It stops after stopRow (0 = never). Formulas are expanded
// only when wantFormulas: shared children are rebuilt from their master, and
// every member of an array formula reports the array's formula, as Excel does.
func (p *Package) scan(sheet string, stopRow int, wantFormulas bool, emit func(col, row int, c excel.Cell)) error {
	entry, err := p.Sheet(sheet)
	if err != nil {
		return err
	}
	if entry.IsChart {
		return fmt.Errorf("%q is a chart sheet and has no cells", sheet)
	}
	dec, err := p.decoding()
	if err != nil {
		return err
	}
	rc, err := p.open(entry.Part)
	if err != nil {
		return err
	}
	defer rc.Close()

	shared := map[string]*sharedFormula{}
	type arrayFormula struct {
		ref  excel.Rect
		text string
	}
	var arrays []arrayFormula

	x := xml.NewDecoder(rc)
	var c rawCell
	row, col := 0, 0
	inCell, inV, inF, inIS, inT, inPhonetic := false, false, false, false, false, false

	finish := func() {
		var formula string
		// An empty plain <f> (Excel writes <f ca="1"/> to flag a volatile
		// member of an array formula) is not a formula of its own; the
		// member takes its array's formula below.
		ownFormula := c.hasF && (c.fType != "" || c.formula.Len() > 0)
		if wantFormulas && ownFormula {
			text := c.formula.String()
			switch {
			case c.fType == "shared" && text != "":
				shared[c.fSI] = compileShared(text, c.col, c.row)
				formula = text
			case c.fType == "shared":
				if f, ok := shared[c.fSI]; ok {
					formula = f.at(c.col, c.row)
				}
			case c.fType == "array" && c.fRef != "":
				if ref, err := excel.ParseRect(c.fRef); err == nil {
					arrays = append(arrays, arrayFormula{ref, text})
				}
				formula = text
			default:
				formula = text
			}
		} else if wantFormulas {
			for _, a := range arrays {
				if a.ref.Contains(c.col, c.row) {
					formula = a.text
					break
				}
			}
		}
		var cell excel.Cell
		if formula != "" {
			cell.Formula = "=" + formula
		}
		cell.Value, cell.Kind = decodeValue(&c, dec)
		if cell.Kind != excel.Empty || cell.Formula != "" {
			emit(c.col, c.row, cell)
		}
	}

	for {
		tok, err := x.RawToken()
		if err == io.EOF {
			return nil
		}
		if err != nil {
			return fmt.Errorf("%s: %w", entry.Part, err)
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "row":
				row++
				if v := attr(t, "r"); v != "" {
					row, _ = strconv.Atoi(v)
				}
				if stopRow > 0 && row > stopRow {
					return nil
				}
				col = 0
			case "c":
				c.reset()
				col++
				c.col, c.row = col, row
				for _, a := range t.Attr {
					switch a.Name.Local {
					case "r":
						if cc, rr, err := excel.ParseCell(a.Value); err == nil {
							c.col, c.row, col = cc, rr, cc
						}
					case "s":
						c.style, _ = strconv.Atoi(a.Value)
					case "t":
						c.typ = a.Value
					}
				}
				inCell = true
			case "v":
				inV = inCell
			case "f":
				if inCell {
					inF, c.hasF = true, true
					c.fType, c.fRef, c.fSI = attr(t, "t"), attr(t, "ref"), attr(t, "si")
				}
			case "is":
				inIS = inCell
			case "t":
				inT = inIS
			case "rPh":
				inPhonetic = true
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "c":
				if inCell {
					finish()
				}
				inCell = false
			case "v":
				inV = false
			case "f":
				inF = false
			case "is":
				inIS = false
			case "t":
				inT = false
			case "rPh":
				inPhonetic = false
			case "sheetData":
				return nil
			}
		case xml.CharData:
			switch {
			case inV:
				c.value.Write(t)
				c.hasValue = true
			case inF:
				c.formula.Write(t)
			case inT && !inPhonetic:
				c.inline.Write(t)
			}
		}
	}
}

// Reading strategy. A read near the top of a sheet streams only the rows it
// needs and stops. Anything deeper loads the whole sheet once (values and
// formulas) and keeps it, so paging through a long sheet costs one parse,
// not one per page. Loaded sheets count against a per-workbook cell budget;
// past it, reads stream every time rather than hold more memory.
const (
	streamRowLimit   = 2000
	cacheBudgetCells = 4_000_000
)

type loadedSheet struct {
	grid *excel.Grid // covers the sheet's true bounds
}

// ReadCells returns the cells of r. Values (with Kind) are always filled;
// formulas only when want includes Formulas. Display text is not available
// here: number formats are rendered by the caller.
func (p *Package) ReadCells(sheet string, r excel.Rect, want excel.Want) (*excel.Grid, error) {
	if l := p.loaded(sheet); l != nil {
		return l.slice(r, want), nil
	}
	if r.Row2 > streamRowLimit {
		l, err := p.load(sheet)
		if err != nil {
			return nil, err
		}
		if l != nil {
			return l.slice(r, want), nil
		}
	}
	grid := excel.NewGrid(r)
	err := p.scan(sheet, r.Row2, want.Has(excel.Formulas), func(col, row int, c excel.Cell) {
		if r.Contains(col, row) {
			*grid.At(col, row) = c
		}
	})
	return grid, err
}

// Bounds is the smallest rectangle holding every non-empty cell. The sheet's
// recorded <dimension> is used when it is plausible: more than one cell, and
// holding the sheet's last cell. Some writers record a placeholder "A1" or
// nothing at all, and excelize leaves the dimension behind when rows or
// columns move; then the cells are scanned.
func (p *Package) Bounds(sheet string) (excel.Rect, error) {
	if l := p.loaded(sheet); l != nil {
		return l.grid.Rect, nil
	}
	dim, err := p.Dimension(sheet)
	if err != nil {
		return excel.Rect{}, err
	}
	if dim.Cells() > 1 {
		col, row, ok, err := p.lastCell(sheet)
		if err != nil {
			return excel.Rect{}, err
		}
		if !ok || dim.Contains(col, row) {
			return dim, nil
		}
	}
	l, err := p.load(sheet)
	if err != nil {
		return excel.Rect{}, err
	}
	if l != nil {
		return l.grid.Rect, nil
	}
	var b excel.Rect
	err = p.scan(sheet, 0, false, func(col, row int, _ excel.Cell) {
		b = b.Union(excel.Rect{Col1: col, Row1: row, Col2: col, Row2: row})
	})
	return b, err
}

type cellPos struct {
	col, row int
	ok       bool
}

// lastCell is the position of the last <c r="..."> in a sheet part: in row
// order, so its row is the sheet's last row holding a cell. It costs one
// decompression of the part and no XML parsing. ok is false when the part
// names no cells that way.
func (p *Package) lastCell(sheet string) (col, row int, ok bool, err error) {
	if v, hit := p.lastCells.Load(sheet); hit {
		c := v.(cellPos)
		return c.col, c.row, c.ok, nil
	}
	entry, err := p.Sheet(sheet)
	if err != nil {
		return 0, 0, false, err
	}
	rc, err := p.open(entry.Part)
	if err != nil {
		return 0, 0, false, err
	}
	defer rc.Close()
	marker := []byte(`<c r="`)
	const carry = 32 // longer than the marker plus any cell reference
	buf := make([]byte, carry+64<<10)
	var last cellPos
	have := 0
	for {
		n, rerr := io.ReadFull(rc, buf[have:])
		window := buf[:have+n]
		if i := bytes.LastIndex(window, marker); i >= 0 {
			ref := window[i+len(marker):]
			if j := bytes.IndexByte(ref, '"'); j >= 0 {
				if c, r, perr := excel.ParseCell(string(ref[:j])); perr == nil {
					last = cellPos{c, r, true}
				}
			}
		}
		if rerr == io.EOF || rerr == io.ErrUnexpectedEOF {
			break
		}
		if rerr != nil {
			return 0, 0, false, fmt.Errorf("%s: %w", entry.Part, rerr)
		}
		have = copy(buf, window[len(window)-carry:])
	}
	p.lastCells.Store(sheet, last)
	return last.col, last.row, last.ok, nil
}

func (p *Package) loaded(sheet string) *loadedSheet {
	p.cacheMu.Lock()
	defer p.cacheMu.Unlock()
	return p.sheetCache[sheet]
}

// load reads a whole sheet into memory, or returns nil without error when
// that would exceed the workbook's cell budget.
func (p *Package) load(sheet string) (*loadedSheet, error) {
	type placed struct {
		col, row int
		cell     excel.Cell
	}
	var cells []placed
	var bounds excel.Rect
	err := p.scan(sheet, 0, true, func(col, row int, c excel.Cell) {
		cells = append(cells, placed{col, row, c})
		bounds = bounds.Union(excel.Rect{Col1: col, Row1: row, Col2: col, Row2: row})
	})
	if err != nil {
		return nil, err
	}
	p.cacheMu.Lock()
	defer p.cacheMu.Unlock()
	if l := p.sheetCache[sheet]; l != nil {
		return l, nil
	}
	if p.cachedCells+bounds.Cells() > cacheBudgetCells {
		return nil, nil
	}
	grid := excel.NewGrid(bounds)
	for _, pc := range cells {
		*grid.At(pc.col, pc.row) = pc.cell
	}
	if p.sheetCache == nil {
		p.sheetCache = map[string]*loadedSheet{}
	}
	l := &loadedSheet{grid: grid}
	p.sheetCache[sheet] = l
	p.cachedCells += bounds.Cells()
	return l, nil
}

// slice copies the part of the loaded sheet inside r into a new grid.
func (l *loadedSheet) slice(r excel.Rect, want excel.Want) *excel.Grid {
	out := excel.NewGrid(r)
	in, ok := r.Intersect(l.grid.Rect)
	if !ok {
		return out
	}
	src, keepFormulas := l.grid, want.Has(excel.Formulas)
	for row := in.Row1; row <= in.Row2; row++ {
		from := (row-src.Rect.Row1)*src.Rect.Cols() + (in.Col1 - src.Rect.Col1)
		to := (row-r.Row1)*r.Cols() + (in.Col1 - r.Col1)
		dst := out.Cells[to : to+in.Cols()]
		copy(dst, src.Cells[from:from+in.Cols()])
		if !keepFormulas {
			for i := range dst {
				dst[i].Formula = ""
			}
		}
	}
	return out
}
