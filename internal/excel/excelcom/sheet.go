//go:build windows

package excelcom

import (
	"cmp"
	"context"
	"encoding/xml"
	"fmt"
	"io"
	"slices"
	"strconv"
	"strings"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
)

// Sheet is one worksheet of a Workbook. It holds only the sheet's name and
// looks the worksheet up for each call, so it owns no COM reference.
type Sheet struct {
	s    *session
	name string
}

var (
	_ excel.Sheet         = (*Sheet)(nil)
	_ excel.SheetEditor   = (*Sheet)(nil)
	_ excel.FeatureReader = (*Sheet)(nil)
	_ excel.PictureTaker  = (*Sheet)(nil)
	_ excel.TableResizer  = (*Sheet)(nil)
)

func (sh *Sheet) Name() string { return sh.name }

// with runs fn on the worker with the worksheet object.
func (sh *Sheet) with(ctx context.Context, fn func(ws *ole.IDispatch) error) error {
	return sh.s.do(ctx, func() error {
		ws, err := sh.s.worksheet(sh.name)
		if err != nil {
			return err
		}
		defer ws.Release()
		return fn(ws)
	})
}

// withRange runs fn with ws.Range(addr).
func withRange(ws *ole.IDispatch, addr string, fn func(rng *ole.IDispatch) error) error {
	return withObj(ws, "Range", []any{addr}, fn)
}

func (sh *Sheet) UsedRange(ctx context.Context) (excel.Rect, error) {
	var r excel.Rect
	err := sh.with(ctx, func(ws *ole.IDispatch) error {
		var err error
		r, err = usedRange(ws)
		return err
	})
	return r, err
}

func usedRange(ws *ole.IDispatch) (excel.Rect, error) {
	var r excel.Rect
	err := withObj(ws, "UsedRange", nil, func(used *ole.IDispatch) error {
		addr, err := address(used)
		if err != nil {
			return err
		}
		if r, err = excel.ParseRect(addr); err != nil {
			return err
		}
		if addr == "A1" {
			// An empty sheet still reports A1 as its used range.
			v, err := get(used, "Value2")
			if err != nil {
				return err
			}
			if v.VT == ole.VT_EMPTY {
				r = excel.Rect{}
			}
			ole.VariantClear(&v)
		}
		return nil
	})
	return r, err
}

// Read fetches r in bulk: one Range.Value2 call for the values, one call to
// tell dates from numbers when there are numbers (see dateCells), and one
// Range.Formula call when formulas are wanted.
//
// Display text has no bulk route in Excel's object model, so it costs two
// cross-process calls per non-empty cell (Range.Item, then .Text): roughly
// 0.1–0.3 ms each, so about a second per 4,000 filled cells. Ask for Display
// only when the formatted text is needed.
func (sh *Sheet) Read(ctx context.Context, r excel.Rect, want excel.Want) (*excel.Grid, error) {
	g := excel.NewGrid(r)
	if r.IsZero() {
		return g, nil
	}
	err := sh.with(ctx, func(ws *ole.IDispatch) error {
		return withRange(ws, r.String(), func(rng *ole.IDispatch) error {
			if err := readValues(rng, g, sh.s.date1904); err != nil {
				return err
			}
			if want.Has(excel.Formulas) {
				if err := readFormulas(rng, g); err != nil {
					return err
				}
			}
			if want.Has(excel.Display) {
				return readDisplay(ctx, rng, g)
			}
			return nil
		})
	})
	if err != nil {
		return nil, err
	}
	return g, nil
}

func bulk(rng *ole.IDispatch, prop string, g *excel.Grid) (*matrix, error) {
	v, err := get(rng, prop)
	if err != nil {
		return nil, err
	}
	m, err := readMatrix(v)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", prop, err)
	}
	if m.rows != g.Rect.Rows() || m.cols != g.Rect.Cols() {
		m.release()
		return nil, fmt.Errorf("%s returned %d×%d cells for %s", prop, m.rows, m.cols, g.Rect)
	}
	return m, nil
}

func readValues(rng *ole.IDispatch, g *excel.Grid, date1904 bool) error {
	values, err := bulk(rng, "Value2", g)
	if err != nil {
		return err
	}
	defer values.release()
	isDate, err := dateCells(rng, g.Rect, values)
	if err != nil {
		return err
	}
	cols := g.Rect.Cols()
	for r := 0; r < values.rows; r++ {
		for c := 0; c < values.cols; c++ {
			cell := &g.Cells[r*cols+c]
			cell.Value, cell.Kind = cellValue(values.at(r, c), isDate[r*cols+c], date1904)
		}
	}
	return nil
}

// dateCells says which numeric cells Excel treats as dates or times. It asks
// for the range as SpreadsheetML (Range.Value(xlRangeValueXMLSpreadsheet)), in
// which Excel types every date- or time-formatted value "DateTime": one call,
// whatever the range's size. If Excel cannot export the range that way, the
// number formats are read instead (dateCellsByFormat).
//
// Range.Value's VT_DATE is not used: Excel gives it to dates but not to
// time-only formats such as h:mm, which the xlsx backend treats as dates.
func dateCells(rng *ole.IDispatch, r excel.Rect, values *matrix) ([]bool, error) {
	if !anyNumber(values, r, r) {
		return make([]bool, r.Cells()), nil
	}
	if isDate, err := dateCellsXML(rng, r); err == nil {
		return isDate, nil
	}
	return dateCellsByFormat(rng, r, values)
}

const xlRangeValueXMLSpreadsheet = 11

func dateCellsXML(rng *ole.IDispatch, r excel.Rect) ([]bool, error) {
	doc, err := getString(rng, "Value", xlRangeValueXMLSpreadsheet)
	if err != nil {
		return nil, err
	}
	return spreadsheetMLDates(doc, r.Rows(), r.Cols())
}

// spreadsheetMLDates marks the cells whose <Data ss:Type> is DateTime. Rows
// and cells are positioned as SpreadsheetML lays them out: ss:Index jumps to
// a 1-based position within the range, ss:MergeAcross makes a cell span the
// columns after it, and a Row's ss:Span repeats it. Cells covered by
// ss:MergeDown are omitted from later rows, and Excel gives the next cell
// an ss:Index.
func spreadsheetMLDates(doc string, rows, cols int) ([]bool, error) {
	isDate := make([]bool, rows*cols)
	dec := xml.NewDecoder(strings.NewReader(doc))
	row, col, cell, rowSpan := -1, -1, -1, 0
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			return isDate, nil
		}
		if err != nil {
			return nil, fmt.Errorf("SpreadsheetML from Excel: %w", err)
		}
		se, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch se.Name.Local {
		case "Row":
			row += 1 + rowSpan
			if i, ok := intAttr(se, "Index"); ok {
				row = i - 1
			}
			rowSpan, _ = intAttr(se, "Span") // the element stands for 1+Span identical rows
			col = -1
		case "Cell":
			col++
			if i, ok := intAttr(se, "Index"); ok {
				col = i - 1
			}
			cell = col
			if span, ok := intAttr(se, "MergeAcross"); ok {
				col += span
			}
		case "Data":
			if xmlAttr(se, "Type") != "DateTime" || cell < 0 || cell >= cols {
				continue
			}
			for r := max(row, 0); r <= row+rowSpan && r < rows; r++ {
				isDate[r*cols+cell] = true
			}
		}
	}
}

func xmlAttr(se xml.StartElement, local string) string {
	for _, a := range se.Attr {
		if a.Name.Local == local {
			return a.Value
		}
	}
	return ""
}

func intAttr(se xml.StartElement, local string) (int, bool) {
	n, err := strconv.Atoi(xmlAttr(se, local))
	return n, err == nil
}

// anyNumber reports whether block b (absolute coordinates inside r) holds a
// number in values.
func anyNumber(values *matrix, r, b excel.Rect) bool {
	for row := b.Row1; row <= b.Row2; row++ {
		for col := b.Col1; col <= b.Col2; col++ {
			v := values.at(row-r.Row1, col-r.Col1)
			if _, ok := scalarFloat(v); ok && v.VT != ole.VT_BOOL {
				return true
			}
		}
	}
	return false
}

// dateCellsByFormat judges each numeric cell's number format with
// excel.NumberFormatIsDate, as the xlsx backend does. Range.NumberFormat
// answers for a whole block (the code when every cell shares it, Null when
// they differ), so the formats are found by bisection: a uniform block costs
// one call and only mixed blocks are split. On a varied model sheet this
// takes a call per few cells, hence it is only the fallback.
func dateCellsByFormat(rng *ole.IDispatch, r excel.Rect, values *matrix) ([]bool, error) {
	cols := r.Cols()
	isDate := make([]bool, r.Cells())
	ws, err := getObj(rng, "Worksheet")
	if err != nil {
		return nil, err
	}
	defer ws.Release()
	stack := []excel.Rect{r}
	for len(stack) > 0 {
		b := stack[len(stack)-1]
		stack = stack[:len(stack)-1]
		if !anyNumber(values, r, b) {
			continue
		}
		var code ole.VARIANT
		if err := withRange(ws, b.String(), func(sub *ole.IDispatch) error {
			code, err = get(sub, "NumberFormat")
			return err
		}); err != nil {
			return nil, err
		}
		uniform, text := code.VT == ole.VT_BSTR, scalarString(&code)
		ole.VariantClear(&code)
		if !uniform {
			stack = append(stack, halves(b)...)
			continue
		}
		if !excel.NumberFormatIsDate(text) {
			continue
		}
		for row := b.Row1; row <= b.Row2; row++ {
			for col := b.Col1; col <= b.Col2; col++ {
				isDate[(row-r.Row1)*cols+(col-r.Col1)] = true
			}
		}
	}
	return isDate, nil
}

func readFormulas(rng *ole.IDispatch, g *excel.Grid) error {
	formulas, err := bulk(rng, "Formula", g)
	if err != nil {
		return err
	}
	defer formulas.release()
	cols := g.Rect.Cols()
	for r := 0; r < formulas.rows; r++ {
		for c := 0; c < formulas.cols; c++ {
			v := formulas.at(r, c)
			if v.VT != ole.VT_BSTR {
				continue
			}
			f := scalarString(v)
			cell := &g.Cells[r*cols+c]
			// Range.Formula returns a constant's text too; a text constant that
			// starts with "=" reads back as itself, which no formula does.
			if len(f) > 1 && f[0] == '=' && !(cell.Kind == excel.Text && cell.Value == f) {
				cell.Formula = f
			}
		}
	}
	return nil
}

func readDisplay(ctx context.Context, rng *ole.IDispatch, g *excel.Grid) error {
	itemID, err := dispID(rng, "Item")
	if err != nil {
		return err
	}
	var textID int32 = -1
	cols := g.Rect.Cols()
	n := 0
	for i := range g.Cells {
		c := &g.Cells[i]
		if c.Kind == excel.Empty && c.Formula == "" {
			continue
		}
		if n++; n%256 == 0 && ctx.Err() != nil {
			return ctx.Err() // the caller has gone; stop occupying Excel
		}
		v, err := invokeID(rng, itemID, "Item", dispatchGet, i/cols+1, i%cols+1)
		if err != nil {
			return err
		}
		cell, err := objectOf(&v, "Item")
		if err != nil {
			return err
		}
		if textID < 0 {
			if textID, err = dispID(cell, "Text"); err != nil {
				cell.Release()
				return err
			}
		}
		t, err := invokeID(cell, textID, "Text", dispatchGet)
		cell.Release()
		if err != nil {
			return err
		}
		c.Display = scalarString(&t)
		ole.VariantClear(&t)
	}
	return nil
}

// --- Editing ---------------------------------------------------------------

// Write assigns each run of equal-length rows as one 2-D array to
// Range.Formula, so a rectangular block costs a single call. Text that Excel
// would reinterpret ("00123", "TRUE", "1/2") is entered as text.
func (sh *Sheet) Write(ctx context.Context, col, row int, values [][]any) error {
	width := 0
	for _, r := range values {
		width = max(width, len(r))
	}
	if len(values) == 0 || width == 0 {
		return nil
	}
	if col+width-1 > excel.MaxCols || row+len(values)-1 > excel.MaxRows {
		return fmt.Errorf("writing %d×%d cells at %s runs off the sheet", len(values), width, excel.CellName(col, row))
	}
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		for start := 0; start < len(values); {
			end := start + 1
			for end < len(values) && len(values[end]) == len(values[start]) {
				end++
			}
			if w := len(values[start]); w > 0 {
				block := excel.Rect{Col1: col, Row1: row + start, Col2: col + w - 1, Row2: row + end - 1}
				rows := values[start:end]
				if err := writeBlock(ws, block, func(r, c int) any { return rows[r][c] }); err != nil {
					return err
				}
			}
			start = end
		}
		return nil
	})
}

func writeBlock(ws *ole.IDispatch, block excel.Rect, value func(r, c int) any) error {
	arr, err := newMatrix(block.Rows(), block.Cols(), func(r, c int) (ole.VARIANT, error) {
		v, err := writeVariant(value(r, c))
		if err != nil {
			return v, fmt.Errorf("%s: %w", excel.CellName(block.Col1+c, block.Row1+r), err)
		}
		return v, nil
	})
	if err != nil {
		return err
	}
	defer ole.VariantClear(&arr)
	return withRange(ws, block.String(), func(rng *ole.IDispatch) error {
		return put(rng, "Formula", arr)
	})
}

func (sh *Sheet) Clear(ctx context.Context, r excel.Rect, formats bool) error {
	method := "ClearContents"
	if formats {
		method = "Clear"
	}
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		return withRange(ws, r.String(), func(rng *ole.IDispatch) error { return call(rng, method) })
	})
}

func rowsAddr(first, count int) string { return fmt.Sprintf("%d:%d", first, first+count-1) }

func colsAddr(first, count int) string {
	return excel.ColumnName(first) + ":" + excel.ColumnName(first+count-1)
}

func (sh *Sheet) rangeCall(ctx context.Context, addr, method string) error {
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		return withRange(ws, addr, func(rng *ole.IDispatch) error { return call(rng, method) })
	})
}

func (sh *Sheet) InsertRows(ctx context.Context, at, count int) error {
	return sh.rangeCall(ctx, rowsAddr(at, count), "Insert")
}

func (sh *Sheet) DeleteRows(ctx context.Context, at, count int) error {
	return sh.rangeCall(ctx, rowsAddr(at, count), "Delete")
}

func (sh *Sheet) InsertCols(ctx context.Context, at, count int) error {
	return sh.rangeCall(ctx, colsAddr(at, count), "Insert")
}

func (sh *Sheet) DeleteCols(ctx context.Context, at, count int) error {
	return sh.rangeCall(ctx, colsAddr(at, count), "Delete")
}

// ReplaceFormulas reads r's formulas in bulk and writes back only the cells
// edit changes, one Range.Formula call per horizontal run of changed cells.
// Rewriting the whole block instead would re-enter every constant as typed
// text, turning text such as "00123" into numbers.
//
// Array formulas cannot be written cell by cell: a legacy (Ctrl+Shift+Enter)
// array is rewritten once through FormulaArray, and a dynamic-array formula
// through Formula2 on its anchor, so it keeps spilling.
func (sh *Sheet) ReplaceFormulas(ctx context.Context, r excel.Rect, edit func(string) (string, bool)) ([]string, error) {
	var changed []string
	err := sh.with(ctx, func(ws *ole.IDispatch) error {
		g := excel.NewGrid(r)
		if err := withRange(ws, r.String(), func(rng *ole.IDispatch) error {
			if err := readValues(rng, g, sh.s.date1904); err != nil {
				return err
			}
			return readFormulas(rng, g)
		}); err != nil {
			return err
		}
		next := make([]string, len(g.Cells))
		g.Each(func(col, row int, c *excel.Cell) {
			if c.Formula == "" {
				return
			}
			if f, ok := edit(c.Formula); ok && f != c.Formula {
				next[(row-r.Row1)*r.Cols()+(col-r.Col1)] = f
			}
		})
		arrays := map[string]bool{}
		for i, f := range next {
			if f == "" {
				continue
			}
			cell := excel.CellName(r.Col1+i%r.Cols(), r.Row1+i/r.Cols())
			done, wrote, err := replaceInArray(ws, cell, f, edit, arrays)
			if err != nil {
				return fmt.Errorf("%s: %w", cell, err)
			}
			if done {
				next[i] = ""
				if wrote {
					changed = append(changed, cell)
				}
			}
		}
		for row := 0; row < r.Rows(); row++ {
			line := next[row*r.Cols() : (row+1)*r.Cols()]
			for c := 0; c < len(line); {
				if line[c] == "" {
					c++
					continue
				}
				end := c
				for end < len(line) && line[end] != "" {
					end++
				}
				run := line[c:end]
				block := excel.Rect{Col1: r.Col1 + c, Row1: r.Row1 + row, Col2: r.Col1 + end - 1, Row2: r.Row1 + row}
				if err := writeBlock(ws, block, func(_, i int) any { return run[i] }); err != nil {
					return err
				}
				for i := c; i < end; i++ {
					changed = append(changed, excel.CellName(r.Col1+i, r.Row1+row))
				}
				c = end
			}
		}
		// Array cells were handled first; report every cell in reading order.
		slices.SortFunc(changed, func(a, b string) int {
			ac, ar, _ := excel.ParseCell(a)
			bc, br, _ := excel.ParseCell(b)
			return cmp.Or(cmp.Compare(ar, br), cmp.Compare(ac, bc))
		})
		return nil
	})
	return changed, err
}

// replaceInArray handles a changed cell that belongs to an array formula.
// done is false for an ordinary cell, which the caller writes; wrote says
// whether the cell counts as changed. arrays records the legacy arrays
// already rewritten, by address.
func replaceInArray(ws *ole.IDispatch, cell, formula string, edit func(string) (string, bool), arrays map[string]bool) (done, wrote bool, err error) {
	err = withRange(ws, cell, func(c *ole.IDispatch) error {
		if isArray, known, _ := getBool(c, "HasArray"); known && isArray {
			done = true
			return withObj(c, "CurrentArray", nil, func(whole *ole.IDispatch) error {
				addr, err := address(whole)
				if err != nil {
					return err
				}
				wrote = true
				if arrays[addr] {
					return nil
				}
				arrays[addr] = true
				return put(whole, "FormulaArray", formula)
			})
		}
		// HasSpill is absent before dynamic arrays; then nothing spills.
		if spills, known, _ := getBool(c, "HasSpill"); !known || !spills {
			return nil
		}
		done = true
		return withObj(c, "SpillParent", nil, func(anchor *ole.IDispatch) error {
			if addr, _ := address(anchor); addr != cell {
				return nil // a spilled value; its anchor carries the formula
			}
			current, err := getString(c, "Formula2")
			if err != nil {
				return err
			}
			next, ok := edit(current)
			if !ok || next == current {
				return nil
			}
			wrote = true
			return put(c, "Formula2", next)
		})
	})
	return done, wrote, err
}

func (sh *Sheet) SetColumnWidth(ctx context.Context, col1, col2 int, width float64) error {
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		return withRange(ws, colsAddr(col1, col2-col1+1), func(rng *ole.IDispatch) error {
			return put(rng, "ColumnWidth", width)
		})
	})
}

func (sh *Sheet) SetRowHeight(ctx context.Context, row1, row2 int, height float64) error {
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		return withRange(ws, rowsAddr(row1, row2-row1+1), func(rng *ole.IDispatch) error {
			return put(rng, "RowHeight", height)
		})
	})
}

const (
	xlSrcRange = 1
	xlYes      = 1
)

func (sh *Sheet) AddTable(ctx context.Context, r excel.Rect, name string) error {
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		return withRange(ws, r.String(), func(rng *ole.IDispatch) error {
			return withObj(ws, "ListObjects", nil, func(list *ole.IDispatch) error {
				// Add(SourceType, Source, LinkSource, XlListObjectHasHeaders)
				lo, err := getObj(list, "Add", xlSrcRange, rng, missing, xlYes)
				if err != nil {
					return err
				}
				defer lo.Release()
				if err := put(lo, "Name", name); err != nil {
					_ = call(lo, "Unlist")
					return err
				}
				return put(lo, "TableStyle", "TableStyleMedium2")
			})
		})
	})
}

// DeleteTable removes the named table, looking on this sheet first and then
// on every sheet, since table names are unique across a workbook. It keeps
// the cells, as the xlsx backend does: ListObject.Unlist, not Delete, which
// would clear them.
func (sh *Sheet) DeleteTable(ctx context.Context, name string) error {
	return sh.s.do(ctx, func() error {
		var found *ole.IDispatch
		_ = withObj(sh.s.wb, "Worksheets", nil, func(sheets *ole.IDispatch) error {
			order := []any{sh.name}
			for i := 1; i <= count(sheets); i++ {
				order = append(order, i)
			}
			for _, key := range order {
				ws, err := getObj(sheets, "Item", key)
				if err != nil {
					continue
				}
				found, _ = item(ws, "ListObjects", name)
				ws.Release()
				if found != nil {
					return nil
				}
			}
			return nil
		})
		if found == nil {
			return fmt.Errorf("table %q: %w", name, excel.ErrNotFound)
		}
		defer found.Release()
		return call(found, "Unlist")
	})
}

// ResizeTable moves a table's last row with ListObject.Resize. As in the
// xlsx backend, the header row and columns must stay where they are.
func (sh *Sheet) ResizeTable(ctx context.Context, name string, r excel.Rect) error {
	return sh.with(ctx, func(ws *ole.IDispatch) error {
		lo, err := item(ws, "ListObjects", name)
		if err != nil || lo == nil {
			return fmt.Errorf("table %q on sheet %q: %w", name, sh.name, excel.ErrNotFound)
		}
		defer lo.Release()
		var cur excel.Rect
		if err := withObj(lo, "Range", nil, func(rng *ole.IDispatch) error {
			addr, err := address(rng)
			if err == nil {
				cur, err = excel.ParseRect(addr)
			}
			return err
		}); err != nil {
			return err
		}
		if r.Col1 != cur.Col1 || r.Col2 != cur.Col2 || r.Row1 != cur.Row1 {
			return fmt.Errorf("table %s is %s: resizing can move only its last row; the header row and columns must stay %s to %s",
				name, cur, excel.CellName(cur.Col1, cur.Row1), excel.ColumnName(cur.Col2))
		}
		if r.Rows() < 2 {
			return fmt.Errorf("table %s needs its header row and at least one data row", name)
		}
		return withRange(ws, r.String(), func(rng *ole.IDispatch) error { return call(lo, "Resize", rng) })
	})
}
