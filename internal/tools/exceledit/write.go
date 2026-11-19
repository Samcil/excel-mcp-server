package exceledit

import (
	"context"
	"fmt"
	"regexp"
	"slices"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

type writeArgs struct {
	tool.Workbook
	SheetArg
	RangeArg
	Op      string  `json:"op,omitempty" jsonschema:"set (default): write values at range; append: add rows below the data of sheet or table; insert_rows / delete_rows / insert_cols / delete_cols: at the rows or columns range covers; clear: empty range,enum=set,enum=append,enum=insert_rows,enum=delete_rows,enum=insert_cols,enum=delete_cols,enum=clear"`
	Values  [][]any `json:"values,omitempty" jsonschema:"Rows of cell values for set and append: strings, numbers, booleans or null (empties the cell). A string starting with an equals sign is a formula"`
	Table   string  `json:"table,omitempty" jsonschema:"For append: the name of a table to add rows to; the table grows to include them"`
	Formats bool    `json:"formats,omitempty" jsonschema:"For clear: also remove formatting (default: contents only)"`
}

var writeOps = []string{"set", "append", "insert_rows", "delete_rows", "insert_cols", "delete_cols", "clear"}

func (a *writeArgs) Normalize() error {
	if a.Op == "" {
		a.Op = "set"
	}
	if err := tool.First(a.ResolvePath(), tool.OneOf("op", a.Op, writeOps...)); err != nil {
		return err
	}
	values, err := cellValues(a.Values)
	if err != nil {
		return err
	}
	a.Values = values
	hasValues := need{"values", len(a.Values) > 0, "the rows to write"}
	table := need{"table", a.Table != "", ""}
	formats := need{"formats", a.Formats, ""}
	rng := need{"range", a.Range != "", "the cells to act on"}
	switch a.Op {
	case "set":
		return tool.First(requireArgs(a.Op, hasValues, need{"range", a.Range != "", "where to write; a single cell writes from there"}),
			rejectArgs(a.Op, table, formats))
	case "append":
		if a.Sheet == "" && a.Table == "" && !strings.Contains(a.Range, "!") {
			return fmt.Errorf("op=append needs sheet (the sheet to append below) or table (the table to extend)")
		}
		if a.Table != "" {
			return tool.First(requireArgs(a.Op, hasValues), rejectArgs(a.Op, need{"range", a.Range != "", ""}, formats))
		}
		return tool.First(requireArgs(a.Op, hasValues), rejectArgs(a.Op, formats))
	case "clear":
		return tool.First(requireArgs(a.Op, rng), rejectArgs(a.Op, hasValues, table))
	}
	a.Range = wholeRowsOrCols(a.Range, strings.HasSuffix(a.Op, "_rows"))
	return tool.First(requireArgs(a.Op, rng), rejectArgs(a.Op, hasValues, table, formats))
}

var (
	rowSpan = regexp.MustCompile(`^\$?(\d+)(?::\$?(\d+))?$`)
	colSpan = regexp.MustCompile(`^\$?([A-Za-z]{1,3})(?::\$?([A-Za-z]{1,3}))?$`)
)

// wholeRowsOrCols turns "5:7" or "C:E" (optionally sheet-qualified) into an
// A1 range on those rows or columns, so row and column ops take the
// notation people use for them.
func wholeRowsOrCols(rng string, rows bool) string {
	prefix, body := "", strings.TrimSpace(rng)
	if i := strings.LastIndex(body, "!"); i >= 0 {
		prefix, body = body[:i+1], body[i+1:]
	}
	if m := rowSpan.FindStringSubmatch(body); rows && m != nil {
		return prefix + "A" + m[1] + ":A" + cmpOr(m[2], m[1])
	}
	if m := colSpan.FindStringSubmatch(body); !rows && m != nil {
		return prefix + m[1] + "1:" + cmpOr(m[2], m[1]) + "1"
	}
	return rng
}

func cmpOr(a, b string) string {
	if a != "" {
		return a
	}
	return b
}

var writeSpec = tool.Spec[writeArgs]{
	Name:   "excel_write",
	Title:  "Write cells",
	Effect: tool.Destroys,
	Description: `Change the cells of a sheet: write values or formulas, append rows, insert or delete rows and columns, or clear a range. One bulk call per change.

op=set (default) writes values with its top-left at range; if range is larger than one cell, values must fill it exactly.
op=append adds values as new rows below the last non-empty row of sheet (searched in range's columns when range is given) or below a table, which then grows to include them.
op=insert_rows / delete_rows / insert_cols / delete_cols act on the rows or columns range covers (5:7, C:E, or any A1 range such as A5:A7); formulas elsewhere are adjusted as in Excel.
op=clear empties range; formats=true also removes its formatting.

Values are strings, numbers, booleans or null; a string starting with an equals sign is a formula (=SUM(A1:A9)). Shared-formula groups that the change touches keep every other cell's formula.

delete_rows, delete_cols and clear remove data, and set overwrites it: check the range first with excel_read. The reply reads back what was written so it can be verified.`,
	Run: runWrite,
}

func runWrite(ctx context.Context, env *tool.Env, a *writeArgs) (*tool.Result, error) {
	res := tool.New()
	var err error
	if a.Op == "append" && a.Table != "" {
		err = edit(ctx, env, a.Path, res, func(wb excel.Workbook) error { return appendToTable(ctx, wb, a, res) })
		return res, err
	}
	err = editCells(ctx, env, a.Path, a.Sheet, a.Range, res, func(t *target) error {
		switch a.Op {
		case "set":
			return writeSet(ctx, t, a.Values, res)
		case "append":
			return appendToSheet(ctx, t, a.Values, res)
		case "clear":
			return clearRange(ctx, t, a.Formats, res)
		}
		return shiftRowsCols(ctx, t, a.Op, res)
	})
	return res, err
}

func writeSet(ctx context.Context, t *target, values [][]any, res *tool.Result) error {
	block := blockRect(t.rect.Col1, t.rect.Row1, values)
	if t.rect.Cells() > 1 {
		ragged := slices.ContainsFunc(values, func(r []any) bool { return len(r) != t.rect.Cols() })
		if block.Rows() != t.rect.Rows() || block.Cols() != t.rect.Cols() || ragged {
			return fmt.Errorf("values are %d rows × %d columns but range %s is %d × %d; give the top-left cell alone to write from there, or values that fill the range exactly",
				block.Rows(), block.Cols(), t.rect, t.rect.Rows(), t.rect.Cols())
		}
	}
	if err := t.editor.Write(ctx, block.Col1, block.Row1, values); err != nil {
		return err
	}
	res.Linef("Wrote %s (%d rows × %d columns).", t.ref(block), block.Rows(), block.Cols())
	return readBack(ctx, t, block, res)
}

func appendToSheet(ctx context.Context, t *target, values [][]any, res *tool.Result) error {
	used, err := t.sheet.UsedRange(ctx)
	if err != nil {
		return err
	}
	col, firstRow, scan := 1, 1, used
	switch {
	case !t.rect.IsZero():
		col, firstRow = t.rect.Col1, t.rect.Row1
		scan = excel.Rect{Col1: t.rect.Col1, Row1: 1, Col2: t.rect.Col2, Row2: max(used.Row2, 1)}
	case !used.IsZero():
		col = used.Col1
	}
	last, err := lastDataRow(ctx, t.sheet, scan)
	if err != nil {
		return err
	}
	block := blockRect(col, max(last+1, firstRow), values)
	if err := t.editor.Write(ctx, block.Col1, block.Row1, values); err != nil {
		return err
	}
	res.Linef("Appended %d rows at %s.", block.Rows(), t.ref(block))
	return readBack(ctx, t, block, res)
}

// lastDataRow is the last row of r holding a value or formula, or 0. It
// reads from the bottom up, since a sheet's recorded dimension often runs
// past its data (formatted but empty rows).
func lastDataRow(ctx context.Context, sh excel.Sheet, r excel.Rect) (int, error) {
	if r.IsZero() {
		return 0, nil
	}
	pages := r.Pages(65536)
	for i := len(pages) - 1; i >= 0; i-- {
		g, err := sh.Read(ctx, pages[i], excel.Values|excel.Formulas)
		if err != nil {
			return 0, err
		}
		last := 0
		g.Each(func(_, row int, _ *excel.Cell) { last = max(last, row) })
		if last > 0 {
			return last, nil
		}
	}
	return 0, nil
}

func appendToTable(ctx context.Context, wb excel.Workbook, a *writeArgs, res *tool.Result) error {
	sheetName, tbl, tr, err := findTable(ctx, wb, a.Table)
	if err != nil {
		return err
	}
	if a.Sheet != "" && !strings.EqualFold(a.Sheet, sheetName) {
		return fmt.Errorf("table %s is on sheet %q, not %q", tbl.Name, sheetName, a.Sheet)
	}
	t, err := resolve(ctx, wb, sheetName, "")
	if err != nil {
		return err
	}
	resizer, ok := t.sheet.(excel.TableResizer)
	if !ok {
		return fmt.Errorf("the %s backend cannot grow a table: %w", wb.Backend(), excel.ErrUnsupported)
	}
	block := blockRect(tr.Col1, tr.Row2+1, a.Values)
	if block.Cols() > tr.Cols() {
		return fmt.Errorf("values have %d columns but table %s has %d (%s)", block.Cols(), tbl.Name, tr.Cols(), tr)
	}
	below := excel.Rect{Col1: tr.Col1, Row1: block.Row1, Col2: tr.Col2, Row2: block.Row2}
	if n, err := countNonEmpty(ctx, t, below); err != nil {
		return err
	} else if n > 0 {
		return fmt.Errorf("%s, below table %s, already holds %d non-empty cells; make room first with op=insert_rows range=%d:%d",
			t.ref(below), tbl.Name, n, below.Row1, below.Row2)
	}
	if err := t.editor.Write(ctx, block.Col1, block.Row1, a.Values); err != nil {
		return err
	}
	grown := excel.Rect{Col1: tr.Col1, Row1: tr.Row1, Col2: tr.Col2, Row2: block.Row2}
	if err := resizer.ResizeTable(ctx, tbl.Name, grown); err != nil {
		return err
	}
	res.Linef("Appended %d rows to table %s at %s; the table now covers %s.", block.Rows(), tbl.Name, t.ref(block), grown)
	return readBack(ctx, t, below, res)
}

func clearRange(ctx context.Context, t *target, formats bool, res *tool.Result) error {
	if t.rect.IsZero() {
		return fmt.Errorf("op=clear needs a range")
	}
	if t.rect.Cells() > maxEditCells {
		return fmt.Errorf("%s has %d cells; clear at most %d at a time", t.rect, t.rect.Cells(), maxEditCells)
	}
	n, err := countNonEmpty(ctx, t, t.rect)
	if err != nil {
		return err
	}
	if err := t.editor.Clear(ctx, t.rect, formats); err != nil {
		return err
	}
	what := "contents"
	if formats {
		what = "contents and formatting"
	}
	res.Linef("Cleared the %s of %s (%d non-empty cells).", what, t.ref(t.rect), n)
	return nil
}

func shiftRowsCols(ctx context.Context, t *target, op string, res *tool.Result) error {
	r := t.rect
	if r.IsZero() {
		return fmt.Errorf("op=%s needs a range", op)
	}
	rows := strings.HasSuffix(op, "_rows")
	at, count, span := r.Col1, r.Cols(), excel.Rect{Col1: r.Col1, Row1: 1, Col2: r.Col2, Row2: excel.MaxRows}
	label := fmt.Sprintf("columns %s:%s", excel.ColumnName(r.Col1), excel.ColumnName(r.Col2))
	if rows {
		at, count, span = r.Row1, r.Rows(), excel.Rect{Col1: 1, Row1: r.Row1, Col2: excel.MaxCols, Row2: r.Row2}
		label = fmt.Sprintf("rows %d:%d", r.Row1, r.Row2)
	}
	var err error
	switch op {
	case "insert_rows":
		err = t.editor.InsertRows(ctx, at, count)
	case "insert_cols":
		err = t.editor.InsertCols(ctx, at, count)
	case "delete_rows", "delete_cols":
		var n int
		if n, err = countNonEmpty(ctx, t, span); err != nil {
			return err
		}
		if op == "delete_rows" {
			err = t.editor.DeleteRows(ctx, at, count)
		} else {
			err = t.editor.DeleteCols(ctx, at, count)
		}
		if err == nil {
			res.Linef("Deleted %s on %s (%d non-empty cells); what was after them moved back to fill the gap.", label, excel.QuoteSheet(t.name), n)
		}
		return err
	}
	if err == nil {
		res.Linef("Inserted %d empty %s at %s on %s; what was there moved along.", count, map[bool]string{true: "rows", false: "columns"}[rows], label, excel.QuoteSheet(t.name))
	}
	return err
}
