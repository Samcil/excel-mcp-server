package xlsx

import (
	"fmt"
	"strings"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/analysis"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
)

// shift is a structural edit on sheet: count rows (or columns) inserted or
// deleted at index at.
type shift struct {
	sheet     string
	rows      bool // rows, else columns
	at, count int
	delete    bool
}

// span is the block of whole rows or columns a deletion removes.
func (s shift) span() excel.Rect {
	if s.rows {
		return excel.Rect{Col1: 1, Row1: s.at, Col2: excel.MaxCols, Row2: s.at + s.count - 1}
	}
	return excel.Rect{Col1: s.at, Row1: 1, Col2: s.at + s.count - 1, Row2: excel.MaxRows}
}

// moveRect is where the cells of r end up after the shift; ok is false when
// none of them survive.
func (s shift) moveRect(r excel.Rect) (excel.Rect, bool) {
	if r.IsZero() {
		return r, false
	}
	lo, hi, limit := r.Col1, r.Col2, excel.MaxCols
	if s.rows {
		lo, hi, limit = r.Row1, r.Row2, excel.MaxRows
	}
	if s.delete {
		end := s.at + s.count - 1
		if lo >= s.at && lo <= end {
			lo = s.at
		} else if lo > end {
			lo -= s.count
		}
		if hi >= s.at && hi <= end {
			hi = s.at - 1
		} else if hi > end {
			hi -= s.count
		}
	} else {
		if lo >= s.at {
			lo += s.count
		}
		if hi >= s.at {
			hi = min(hi+s.count, limit)
		}
	}
	if lo > hi || lo > limit {
		return excel.Rect{}, false
	}
	if s.rows {
		r.Row1, r.Row2 = lo, hi
	} else {
		r.Col1, r.Col2 = lo, hi
	}
	return r, true
}

// prepareShift returns excelize ready for the structural edit sh on this
// sheet, after unsharing every shared-formula group, on any sheet, that
// excelize would shift wrongly (see breaks).
func (s *Sheet) prepareShift(sh shift) (*excelize.File, error) {
	sh.sheet = s.name
	if _, err := s.wb.excelize(); err != nil {
		return nil, err
	}
	snap, err := s.wb.snapshotAll()
	if err != nil {
		return nil, err
	}
	sheets, err := snap.Sheets()
	if err != nil {
		return nil, err
	}
	for _, e := range sheets {
		if e.IsChart {
			continue
		}
		groups, arrays, err := snap.FormulaBlocks(e.Name)
		if err != nil {
			return nil, err
		}
		if strings.EqualFold(e.Name, sh.sheet) {
			if err := sh.checkArrays(arrays); err != nil {
				return nil, err
			}
		}
		var broken []ooxml.SharedGroup
		for _, g := range groups {
			if sh.breaks(e.Name, g) {
				broken = append(broken, g)
			}
		}
		if err := s.wb.unshare(snap, e.Name, broken, arrays); err != nil {
			return nil, err
		}
	}
	return s.wb.edit("")
}

// checkArrays refuses a shift that would cut an array formula, as Excel
// does: inserting inside one, or deleting some of its rows or columns but
// not all. excelize would leave the members as plain values.
func (s shift) checkArrays(arrays []ooxml.ArrayFormula) error {
	for _, a := range arrays {
		lo, hi := a.Ref.Col1, a.Ref.Col2
		if s.rows {
			lo, hi = a.Ref.Row1, a.Ref.Row2
		}
		end := s.at + s.count - 1
		cuts := lo < s.at && s.at <= hi
		if s.delete {
			cuts = s.at <= hi && end >= lo && (s.at > lo || end < hi)
		}
		if cuts {
			what := "insert inside"
			if s.delete {
				what = "delete part of"
			}
			return fmt.Errorf("cannot %s the array formula in %s ({=%s}); as in Excel, an array is changed as a whole: clear it first, or include all of it",
				what, a.Ref, a.Formula)
		}
	}
	return nil
}

// breaks reports whether excelize would get shared group g on sheet wrong
// in this shift. excelize moves a group as a block: it moves the cells,
// rewrites the master's formula and leaves every child to be derived from
// the master by its offset. That is right only if each child's references
// move exactly as its cell does relative to the master. A group whose cells
// or relative references straddle the edit line, or that loses cells or
// referenced cells to a deletion, has to be unshared first.
func (s shift) breaks(sheet string, g ooxml.SharedGroup) bool {
	onSheet := strings.EqualFold(sheet, s.sheet)
	if onSheet && s.delete {
		if _, hit := g.Ref.Intersect(s.span()); hit {
			return true
		}
	}
	if g.Formula == "" {
		return true
	}
	lo, hi, master := g.Ref.Col1, g.Ref.Col2, g.MasterCol
	if s.rows {
		lo, hi, master = g.Ref.Row1, g.Ref.Row2, g.MasterRow
	}
	end := s.at + s.count - 1
	moved := func(x int) int {
		if x >= s.at {
			return 1
		}
		return 0
	}
	for _, ref := range analysis.ParseFormula(g.Formula, g.MasterCol, g.MasterRow).Refs {
		reads := ref.Book == "" && s.reads(sheet, ref.Sheet)
		for _, e := range [2]analysis.End{ref.A, ref.B} {
			has, abs, off := e.HasCol, e.ColAbs, e.Col
			if s.rows {
				has, abs, off = e.HasRow, e.RowAbs, e.Row
			}
			if !has || abs {
				continue
			}
			for x := lo; x <= hi; x++ {
				cellMoves, refMoves := 0, 0
				if onSheet {
					cellMoves = moved(x) - moved(master)
				}
				if reads {
					q := x + off
					if s.delete && q >= s.at && q <= end {
						return true
					}
					refMoves = moved(q) - moved(master+off)
				}
				if cellMoves != refMoves {
					return true
				}
			}
		}
	}
	return false
}

// reads reports whether a reference written on sheet with sheet qualifier
// target ("" for none) points into the shifted sheet in a way excelize
// moves. It never moves a 3-D reference (Sheet1:Sheet3!A1), so those count
// as fixed, like references to other sheets.
func (s shift) reads(sheet, target string) bool {
	if target == "" {
		return strings.EqualFold(sheet, s.sheet)
	}
	return !strings.Contains(target, ":") && strings.EqualFold(target, s.sheet)
}
