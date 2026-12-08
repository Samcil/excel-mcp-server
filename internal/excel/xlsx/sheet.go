package xlsx

import (
	"cmp"
	"context"
	"encoding/xml"
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
)

// Sheet is one worksheet of a Workbook.
type Sheet struct {
	wb   *Workbook
	name string
}

var (
	_ excel.Sheet         = (*Sheet)(nil)
	_ excel.SheetEditor   = (*Sheet)(nil)
	_ excel.TableResizer  = (*Sheet)(nil)
	_ excel.FeatureEditor = (*Sheet)(nil)
)

func (s *Sheet) Name() string { return s.name }

func (s *Sheet) UsedRange(ctx context.Context) (excel.Rect, error) {
	if pkg := s.wb.pristine(s.name); pkg != nil {
		return usedRangeIn(pkg, s.name)
	}
	f, err := s.wb.excelize()
	if err != nil {
		return excel.Rect{}, err
	}
	dim, err := f.GetSheetDimension(s.name)
	if err != nil || dim == "" {
		return excel.Rect{}, err
	}
	return excel.ParseRect(dim)
}

func (s *Sheet) Read(ctx context.Context, r excel.Rect, want excel.Want) (*excel.Grid, error) {
	var g *excel.Grid
	var err error
	switch {
	case s.wb.recalc:
		g, err = s.readRecalc(ctx, r, want)
	case s.wb.stale:
		g, err = s.readExcelize(r, want)
	default:
		g, err = s.wb.pkg.ReadCells(s.name, r, want)
	}
	if err != nil || !want.Has(excel.Display) {
		return g, err
	}
	return g, s.fillDisplay(ctx, g)
}

// fillDisplay renders each non-empty cell's number format, the text a person
// sees in Excel. Only excelize can do this, so it is opened on first need.
func (s *Sheet) fillDisplay(ctx context.Context, g *excel.Grid) error {
	f, err := s.wb.excelize()
	if err != nil {
		return err
	}
	var firstErr error
	n := 0
	g.Each(func(col, row int, c *excel.Cell) {
		if firstErr != nil {
			return
		}
		if n++; n%4096 == 0 {
			firstErr = ctx.Err()
		}
		c.Display, _ = f.GetCellValue(s.name, excel.CellName(col, row))
	})
	return firstErr
}

// readExcelize reads through excelize's in-memory model, for a workbook with
// edits the package on disk does not reflect. Values follow the same rules as
// the package reader.
func (s *Sheet) readExcelize(r excel.Rect, want excel.Want) (*excel.Grid, error) {
	f, err := s.wb.excelize()
	if err != nil {
		return nil, err
	}
	date1904 := false
	if props, err := f.GetWorkbookProps(); err == nil && props.Date1904 != nil {
		date1904 = *props.Date1904
	}
	isDate := map[int]bool{}
	g := excel.NewGrid(r)
	for row := r.Row1; row <= r.Row2; row++ {
		for col := r.Col1; col <= r.Col2; col++ {
			name := excel.CellName(col, row)
			c := g.At(col, row)
			if want.Has(excel.Formulas) {
				if formula, _ := f.GetCellFormula(s.name, name); formula != "" {
					c.Formula = "=" + formula
				}
			}
			raw, err := f.GetCellValue(s.name, name, excelize.Options{RawCellValue: true})
			if err != nil || raw == "" {
				continue
			}
			typ, _ := f.GetCellType(s.name, name)
			switch typ {
			case excelize.CellTypeBool:
				c.Kind, c.Value = excel.Bool, map[bool]string{true: "TRUE", false: "FALSE"}[raw == "1" || raw == "TRUE"]
				continue
			case excelize.CellTypeError:
				c.Kind, c.Value = excel.Error, raw
				continue
			case excelize.CellTypeNumber, excelize.CellTypeUnset:
			default:
				c.Kind, c.Value = excel.Text, raw
				continue
			}
			v, perr := strconv.ParseFloat(raw, 64)
			if perr != nil {
				c.Kind, c.Value = excel.Text, raw
				continue
			}
			style, _ := f.GetCellStyle(s.name, name)
			date, seen := isDate[style]
			if !seen {
				date = styleIsDate(f, style)
				isDate[style] = date
			}
			if date {
				c.Kind, c.Value = excel.Date, excel.FormatSerialISO(v, date1904)
			} else {
				c.Kind, c.Value = excel.Number, excel.FormatNumber(v)
			}
		}
	}
	return g, nil
}

func styleIsDate(f *excelize.File, styleID int) bool {
	st, err := f.GetStyle(styleID)
	if err != nil || st == nil {
		return false
	}
	if st.CustomNumFmt != nil && *st.CustomNumFmt != "" {
		return excel.NumberFormatIsDate(*st.CustomNumFmt)
	}
	return excel.BuiltInFormatIsDate(st.NumFmt)
}

// --- Editing --------------------------------------------------------------

// prepareEdit returns excelize ready to change cells in target, after
// protecting every shared-formula group whose master lies in target.
//
// excelize deletes the formula of every cell in a shared group when its
// master cell is overwritten (deleteSharedFormula), silently turning a column
// of formulas into frozen values. To prevent that, each such group's cells
// are first rewritten as ordinary formulas, expanded by the package reader
// from a snapshot that describes the sheet as it is now, edits included.
// Structural edits go through prepareShift instead.
func (s *Sheet) prepareEdit(target excel.Rect) (*excelize.File, error) {
	if err := s.unshareMastersIn(target); err != nil {
		return nil, err
	}
	return s.wb.edit(s.name)
}

func (s *Sheet) unshareMastersIn(target excel.Rect) error {
	if _, err := s.wb.excelize(); err != nil {
		return err
	}
	snap, err := s.wb.snapshotFor(s.name)
	if err != nil {
		return err
	}
	groups, arrays, err := snap.FormulaBlocks(s.name)
	if err != nil {
		return err
	}
	var hit []ooxml.SharedGroup
	for _, g := range groups {
		if target.Contains(g.MasterCol, g.MasterRow) {
			hit = append(hit, g)
		}
	}
	return s.wb.unshare(snap, s.name, hit, arrays)
}

func (s *Sheet) Write(ctx context.Context, col, row int, values [][]any) error {
	if len(values) == 0 {
		return nil
	}
	width := 0
	for _, r := range values {
		width = max(width, len(r))
	}
	target := excel.Rect{Col1: col, Row1: row, Col2: col + max(width, 1) - 1, Row2: row + len(values) - 1}
	if target.Col2 > excel.MaxCols || target.Row2 > excel.MaxRows {
		return fmt.Errorf("writing %d×%d cells at %s runs off the sheet", len(values), width, excel.CellName(col, row))
	}
	used, err := s.UsedRange(ctx)
	if err != nil {
		return err
	}
	written := func(c, r int) bool { return c-col < len(values[r-row]) }
	if err := s.checkArrays(target, written); err != nil {
		return err
	}
	f, err := s.prepareEdit(target)
	if err != nil {
		return err
	}
	for i, r := range values {
		for j, v := range r {
			cell := excel.CellName(col+j, row+i)
			if err := setCell(f, s.name, cell, v); err != nil {
				return fmt.Errorf("%s: %w", cell, err)
			}
			if text, ok := v.(string); ok && strings.HasPrefix(text, "=") {
				s.wb.formulasWritten = true
			}
		}
		if i%1024 == 0 {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
	}
	return f.SetSheetDimension(s.name, used.Union(target).String())
}

func setCell(f *excelize.File, sheet, cell string, v any) error {
	if text, ok := v.(string); ok && len(text) > 1 && text[0] == '=' {
		// excelize keeps the cell's cached value under a new formula, which
		// would then read as the formula's result.
		if err := f.SetCellDefault(sheet, cell, ""); err != nil {
			return err
		}
		return f.SetCellFormula(sheet, cell, text[1:])
	}
	// A constant replaces any formula that was there.
	if formula, _ := f.GetCellFormula(sheet, cell); formula != "" {
		if err := f.SetCellFormula(sheet, cell, ""); err != nil {
			return err
		}
	}
	if v == nil {
		return f.SetCellValue(sheet, cell, nil)
	}
	return f.SetCellValue(sheet, cell, v)
}

// usedRangeIn is a sheet's declared dimension, or its scanned extent when
// the declaration is a single cell: excelize writes "A1" whatever the sheet
// holds, so a file it saved would otherwise look empty.
func usedRangeIn(pkg *ooxml.Package, sheet string) (excel.Rect, error) {
	return pkg.Bounds(sheet)
}

func (s *Sheet) Clear(ctx context.Context, r excel.Rect, formats bool) error {
	if err := s.checkArrays(r, func(int, int) bool { return true }); err != nil {
		return err
	}
	f, err := s.prepareEdit(r)
	if err != nil {
		return err
	}
	for row := r.Row1; row <= r.Row2; row++ {
		for col := r.Col1; col <= r.Col2; col++ {
			cell := excel.CellName(col, row)
			if err := setCell(f, s.name, cell, nil); err != nil {
				return err
			}
		}
	}
	if formats {
		return f.SetCellStyle(s.name, excel.CellName(r.Col1, r.Row1), excel.CellName(r.Col2, r.Row2), 0)
	}
	return nil
}

func (s *Sheet) InsertRows(ctx context.Context, at, count int) error {
	return s.shiftCells(ctx, shift{rows: true, at: at, count: count}, func(f *excelize.File) error {
		return f.InsertRows(s.name, at, count)
	})
}

func (s *Sheet) DeleteRows(ctx context.Context, at, count int) error {
	return s.shiftCells(ctx, shift{rows: true, at: at, count: count, delete: true}, func(f *excelize.File) error {
		for range count {
			if err := f.RemoveRow(s.name, at); err != nil {
				return err
			}
		}
		return nil
	})
}

func (s *Sheet) InsertCols(ctx context.Context, at, count int) error {
	return s.shiftCells(ctx, shift{at: at, count: count}, func(f *excelize.File) error {
		return f.InsertCols(s.name, excel.ColumnName(at), count)
	})
}

func (s *Sheet) DeleteCols(ctx context.Context, at, count int) error {
	return s.shiftCells(ctx, shift{at: at, count: count, delete: true}, func(f *excelize.File) error {
		for range count {
			if err := f.RemoveCol(s.name, excel.ColumnName(at)); err != nil {
				return err
			}
		}
		return nil
	})
}

// shiftCells runs a row or column insertion or deletion, then moves the
// sheet's recorded used range with the cells, which excelize does not do.
func (s *Sheet) shiftCells(ctx context.Context, sh shift, apply func(*excelize.File) error) error {
	used, err := s.UsedRange(ctx)
	if err != nil {
		return err
	}
	f, err := s.prepareShift(sh)
	if err != nil {
		return err
	}
	if err := apply(f); err != nil {
		return err
	}
	moved, ok := sh.moveRect(used)
	if !ok {
		return f.SetSheetDimension(s.name, "A1")
	}
	return f.SetSheetDimension(s.name, moved.String())
}

// ReplaceFormulas rewrites the formulas edit changes in r. An array formula
// is rewritten once, as an array, through its anchor (even when only a
// member lies in r); its other members hold no formula of their own.
func (s *Sheet) ReplaceFormulas(ctx context.Context, r excel.Rect, edit func(string) (string, bool)) ([]string, error) {
	g, err := s.Read(ctx, r, excel.Formulas)
	if err != nil {
		return nil, err
	}
	arrays, err := s.arrays()
	if err != nil {
		return nil, err
	}
	type change struct {
		col, row int
		formula  string
		array    *ooxml.ArrayFormula
	}
	var changes []change
	g.Each(func(col, row int, c *excel.Cell) {
		if c.Formula == "" || arrayAt(arrays, col, row) != nil {
			return
		}
		if next, ok := edit(c.Formula); ok && next != c.Formula {
			changes = append(changes, change{col, row, next, nil})
		}
	})
	for i := range arrays {
		a := &arrays[i]
		if _, hit := a.Ref.Intersect(r); !hit {
			continue
		}
		if next, ok := edit("=" + a.Formula); ok && next != "="+a.Formula {
			changes = append(changes, change{a.Col, a.Row, next, a})
		}
	}
	if len(changes) == 0 {
		return nil, nil
	}
	f, err := s.prepareEdit(r)
	if err != nil {
		return nil, err
	}
	s.wb.formulasWritten = true
	var cells []string
	for _, ch := range changes {
		cell := excel.CellName(ch.col, ch.row)
		if ch.array == nil {
			if err := f.SetCellFormula(s.name, cell, ch.formula[1:]); err != nil {
				return cells, fmt.Errorf("%s: %w", cell, err)
			}
			cells = append(cells, cell)
			continue
		}
		typ, ref := excelize.STCellFormulaTypeArray, ch.array.Ref.String()
		if err := f.SetCellFormula(s.name, cell, ch.formula[1:], excelize.FormulaOpts{Type: &typ, Ref: &ref}); err != nil {
			return cells, fmt.Errorf("array formula %s: %w", ref, err)
		}
		in, _ := ch.array.Ref.Intersect(r)
		for row := in.Row1; row <= in.Row2; row++ {
			for col := in.Col1; col <= in.Col2; col++ {
				cells = append(cells, excel.CellName(col, row))
			}
		}
	}
	slices.SortFunc(cells, func(a, b string) int {
		ac, ar, _ := excel.ParseCell(a)
		bc, br, _ := excel.ParseCell(b)
		return cmp.Or(cmp.Compare(ar, br), cmp.Compare(ac, bc))
	})
	return cells, nil
}

// arrays lists the sheet's array formulas as it is now.
func (s *Sheet) arrays() ([]ooxml.ArrayFormula, error) {
	snap, err := s.wb.snapshotFor(s.name)
	if err != nil {
		return nil, err
	}
	_, arrays, err := snap.FormulaBlocks(s.name)
	return arrays, err
}

func arrayAt(arrays []ooxml.ArrayFormula, col, row int) *ooxml.ArrayFormula {
	for i := range arrays {
		if arrays[i].Ref.Contains(col, row) {
			return &arrays[i]
		}
	}
	return nil
}

// checkArrays refuses an edit that changes some cells of an array formula
// but not all, as Excel does: overwriting some members, the anchor above
// all, would leave the others frozen at their last values. written reports
// which cells of target the edit changes (ragged rows leave some out).
func (s *Sheet) checkArrays(target excel.Rect, written func(col, row int) bool) error {
	arrays, err := s.arrays()
	if err != nil {
		return err
	}
	for _, a := range arrays {
		if _, hit := a.Ref.Intersect(target); !hit {
			continue
		}
		some, all := false, true
		for row := a.Ref.Row1; row <= a.Ref.Row2; row++ {
			for col := a.Ref.Col1; col <= a.Ref.Col2; col++ {
				w := target.Contains(col, row) && written(col, row)
				some, all = some || w, all && w
			}
		}
		if some && !all {
			return fmt.Errorf("the edit changes only part of the array formula in %s ({=%s}); as in Excel, an array is changed or cleared as a whole: include all of %s",
				a.Ref, a.Formula, a.Ref)
		}
	}
	return nil
}

func (s *Sheet) SetStyle(ctx context.Context, r excel.Rect, style *excel.CellStyle) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	// Cells sharing a style before share one after, so each distinct
	// existing style is overlaid once, and runs of equal results are set in
	// one call.
	overlaid := map[int]int{}
	for row := r.Row1; row <= r.Row2; row++ {
		runStart, runID := r.Col1, -1
		for col := r.Col1; col <= r.Col2+1; col++ {
			id := -1
			if col <= r.Col2 {
				if id, err = s.overlaidStyle(f, col, row, style, overlaid); err != nil {
					return err
				}
			}
			if id == runID {
				continue
			}
			if runID >= 0 {
				if err := f.SetCellStyle(s.name, excel.CellName(runStart, row), excel.CellName(col-1, row), runID); err != nil {
					return err
				}
			}
			runStart, runID = col, id
		}
		if row%256 == 0 {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
	}
	return nil
}

func (s *Sheet) overlaidStyle(f *excelize.File, col, row int, style *excel.CellStyle, cache map[int]int) (int, error) {
	old, err := f.GetCellStyle(s.name, excel.CellName(col, row))
	if err != nil {
		return 0, err
	}
	if id, ok := cache[old]; ok {
		return id, nil
	}
	base, err := f.GetStyle(old)
	if err != nil {
		return 0, err
	}
	id, err := f.NewStyle(overlayStyle(base, style))
	if err != nil {
		return 0, fmt.Errorf("invalid style: %w", err)
	}
	cache[old] = id
	return id, nil
}

func (s *Sheet) SetColumnWidth(ctx context.Context, col1, col2 int, width float64) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.SetColWidth(s.name, excel.ColumnName(col1), excel.ColumnName(col2), width)
}

func (s *Sheet) SetRowHeight(ctx context.Context, row1, row2 int, height float64) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	for row := row1; row <= row2; row++ {
		if err := f.SetRowHeight(s.name, row, height); err != nil {
			return err
		}
	}
	return nil
}

func (s *Sheet) AddTable(ctx context.Context, r excel.Rect, name string) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	show := true
	return f.AddTable(s.name, &excelize.Table{
		Range:          r.String(),
		Name:           name,
		StyleName:      "TableStyleMedium2",
		ShowHeaderRow:  &show,
		ShowRowStripes: &show,
	})
}

func (s *Sheet) DeleteTable(ctx context.Context, name string) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.DeleteTable(name)
}

var (
	tableStartTag  = regexp.MustCompile(`<(?:\w+:)?table\b[^>]*>`)
	filterStartTag = regexp.MustCompile(`<(?:\w+:)?autoFilter\b[^>]*>`)
	refAttr        = regexp.MustCompile(`(\sref=")[^"]*(")`)
)

// ResizeTable rewrites the table part's ref attributes in place. excelize
// has no resize, and deleting and re-adding the table would drop its totals
// row, calculated columns and column ids.
func (s *Sheet) ResizeTable(ctx context.Context, name string, r excel.Rect) error {
	used, err := s.UsedRange(ctx)
	if err != nil {
		return err
	}
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	tables, err := f.GetTables(s.name)
	if err != nil {
		return err
	}
	i := slices.IndexFunc(tables, func(t excelize.Table) bool { return strings.EqualFold(t.Name, name) })
	if i < 0 {
		return fmt.Errorf("table %q on sheet %q: %w", name, s.name, excel.ErrNotFound)
	}
	cur, err := excel.ParseRect(tables[i].Range)
	if err != nil {
		return err
	}
	if r.Col1 != cur.Col1 || r.Col2 != cur.Col2 || r.Row1 != cur.Row1 {
		return fmt.Errorf("table %s is %s: resizing can move only its last row; the header row and columns must stay %s to %s",
			tables[i].Name, cur, excel.CellName(cur.Col1, cur.Row1), excel.ColumnName(cur.Col2))
	}
	if r.Rows() < 2 {
		return fmt.Errorf("table %s needs its header row and at least one data row", tables[i].Name)
	}
	part, content, err := tablePart(f, tables[i].Name)
	if err != nil {
		return err
	}
	var head struct {
		TotalsRowCount int `xml:"totalsRowCount,attr"`
	}
	if err := xml.Unmarshal(content, &head); err != nil {
		return fmt.Errorf("read table %s: %w", tables[i].Name, err)
	}
	if head.TotalsRowCount > 0 {
		return fmt.Errorf("table %s has a totals row, which this backend cannot move: %w", tables[i].Name, excel.ErrUnsupported)
	}
	ref := []byte("${1}" + r.String() + "${2}")
	setRef := func(tag []byte) []byte { return refAttr.ReplaceAll(tag, ref) }
	loc := tableStartTag.FindIndex(content)
	if loc == nil {
		return fmt.Errorf("table %s: no table element in %s", tables[i].Name, part)
	}
	out := append(append(slices.Clip(content[:loc[0]]), setRef(content[loc[0]:loc[1]])...), content[loc[1]:]...)
	out = filterStartTag.ReplaceAllFunc(out, setRef)
	f.Pkg.Store(part, out)
	return f.SetSheetDimension(s.name, used.Union(r).String())
}

// tablePart finds the package part defining the named table.
func tablePart(f *excelize.File, name string) (string, []byte, error) {
	var part string
	var content []byte
	f.Pkg.Range(func(k, v any) bool {
		key, _ := k.(string)
		b, ok := v.([]byte)
		if !ok || !strings.HasPrefix(key, "xl/tables/") {
			return true
		}
		var t struct {
			Name string `xml:"name,attr"`
		}
		if xml.Unmarshal(b, &t) == nil && strings.EqualFold(t.Name, name) {
			part, content = key, b
			return false
		}
		return true
	})
	if part == "" {
		return "", nil, fmt.Errorf("table %q: %w", name, excel.ErrNotFound)
	}
	return part, content, nil
}
