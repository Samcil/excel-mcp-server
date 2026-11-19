package exceledit

import (
	"context"
	"fmt"
	"math"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

// SheetArg and RangeArg are embedded so that every editing tool names and
// describes its target identically.
type SheetArg struct {
	Sheet string `json:"sheet,omitempty" jsonschema:"Sheet name. Not needed when range is sheet-qualified (Data!A1:C9) or a defined name"`
}

type RangeArg struct {
	Range string `json:"range,omitempty" jsonschema:"Cells to act on: an A1 range (B2:F40), a sheet-qualified range (Data!B2:F40) or a defined name"`
}

// maxEditCells bounds cell-by-cell operations, so a whole-column range
// cannot run for minutes.
const maxEditCells = 2_000_000

// target is a resolved sheet and range inside an edit.
type target struct {
	wb     excel.Workbook
	name   string
	sheet  excel.Sheet
	editor excel.SheetEditor
	rect   excel.Rect // zero when no range was given
}

// ref renders the target range as Sheet!A1:B2.
func (t *target) ref(r excel.Rect) string { return excel.QuoteSheet(t.name) + "!" + r.String() }

// unsavedNote ends the reply to a change made in the user's open Excel,
// which the store does not save for them (store.Edit.Attached).
const unsavedNote = "Changed in your open Excel session; not saved — save in Excel to keep it."

// edit runs fn on the workbook at path through the store, which locks,
// saves and invalidates the cache. When the workbook is open in the user's
// Excel the change is made there and left unsaved, and the reply says so;
// if fn fails part-way there, the error carries what res recorded as done,
// since those steps stay in the user's session.
func edit(ctx context.Context, env *tool.Env, path string, res *tool.Result, fn func(excel.Workbook) error) error {
	e, err := env.Store.EditWorkbook(ctx, path, fn)
	switch {
	case !e.Attached:
		return err
	case err != nil:
		if done := strings.TrimSpace(res.String()); done != "" {
			return fmt.Errorf("%w\nDone before the error:\n%s", err, done)
		}
		return err
	}
	res.Note(unsavedNote)
	return nil
}

// editWorkbook is edit for a change of workbook structure.
func editWorkbook(ctx context.Context, env *tool.Env, path string, res *tool.Result, fn func(wb excel.Workbook, ed excel.WorkbookEditor) error) error {
	return edit(ctx, env, path, res, func(wb excel.Workbook) error {
		ed, ok := wb.(excel.WorkbookEditor)
		if !ok {
			return fmt.Errorf("the %s backend cannot change workbook structure: %w", wb.Backend(), excel.ErrUnsupported)
		}
		return fn(wb, ed)
	})
}

// editCells is edit that resolves sheet and range first and runs fn on them.
func editCells(ctx context.Context, env *tool.Env, path, sheet, rng string, res *tool.Result, fn func(t *target) error) error {
	return edit(ctx, env, path, res, func(wb excel.Workbook) error {
		t, err := resolve(ctx, wb, sheet, rng)
		if err != nil {
			return err
		}
		return fn(t)
	})
}

func resolve(ctx context.Context, wb excel.Workbook, sheet, rng string) (*target, error) {
	name, r, err := excel.ResolveTarget(ctx, wb, sheet, rng)
	if err != nil {
		return nil, err
	}
	sh, err := wb.Sheet(ctx, name)
	if err != nil {
		return nil, err
	}
	ed, ok := sh.(excel.SheetEditor)
	if !ok {
		return nil, fmt.Errorf("the %s backend cannot change cells: %w", wb.Backend(), excel.ErrUnsupported)
	}
	return &target{wb: wb, name: name, sheet: sh, editor: ed, rect: r}, nil
}

// findTable locates a table by name (case-insensitive, as in Excel) across
// every sheet.
func findTable(ctx context.Context, wb excel.Workbook, name string) (string, excel.Table, excel.Rect, error) {
	sheets, err := wb.Sheets(ctx)
	if err != nil {
		return "", excel.Table{}, excel.Rect{}, err
	}
	var all []string
	for _, s := range sheets {
		for _, t := range s.Tables {
			if strings.EqualFold(t.Name, name) {
				r, err := excel.ParseRect(t.Range)
				return s.Name, t, r, err
			}
			all = append(all, t.Name)
		}
	}
	if len(all) == 0 {
		return "", excel.Table{}, excel.Rect{}, fmt.Errorf("table %q not found: the workbook has no tables", name)
	}
	return "", excel.Table{}, excel.Rect{}, fmt.Errorf("table %q not found; tables are: %s", name, strings.Join(all, ", "))
}

// need is one argument an op requires (or does not take).
type need struct {
	arg   string
	given bool
	what  string
}

// requireArgs reports every argument op needs that was not given, at once.
func requireArgs(op string, needs ...need) error {
	var missing []string
	for _, n := range needs {
		if !n.given {
			missing = append(missing, n.arg+" ("+n.what+")")
		}
	}
	if len(missing) == 0 {
		return nil
	}
	return fmt.Errorf("op=%s needs %s", op, strings.Join(missing, " and "))
}

// rejectArgs reports arguments op does not use, so a caller who meant a
// different op finds out instead of having them silently ignored.
func rejectArgs(op string, args ...need) error {
	var extra []string
	for _, a := range args {
		if a.given {
			extra = append(extra, a.arg)
		}
	}
	if len(extra) == 0 {
		return nil
	}
	return fmt.Errorf("op=%s does not take %s", op, strings.Join(extra, ", "))
}

// cellValue converts one JSON-decoded value to what SheetEditor.Write takes.
// Whole numbers become int64 so they are stored without a fraction.
func cellValue(v any) (any, error) {
	switch x := v.(type) {
	case nil, string, bool:
		return x, nil
	case float64:
		if x == math.Trunc(x) && math.Abs(x) < 1<<53 {
			return int64(x), nil
		}
		return x, nil
	case interface{ Int64() (int64, error) }: // json.Number
		if i, err := x.Int64(); err == nil {
			return i, nil
		}
		f, err := v.(interface{ Float64() (float64, error) }).Float64()
		return f, err
	}
	return nil, fmt.Errorf("%T is not a cell value; use a string, number, boolean or null", v)
}

// cellValues validates and converts a 2-D array of values.
func cellValues(rows [][]any) ([][]any, error) {
	out := make([][]any, len(rows))
	for i, row := range rows {
		out[i] = make([]any, len(row))
		for j, v := range row {
			cv, err := cellValue(v)
			if err != nil {
				return nil, fmt.Errorf("values[%d][%d]: %w", i, j, err)
			}
			out[i][j] = cv
		}
	}
	return out, nil
}

// blockRect is the rectangle values occupy with its top-left at (col, row).
func blockRect(col, row int, values [][]any) excel.Rect {
	width := 1
	for _, r := range values {
		width = max(width, len(r))
	}
	return excel.Rect{Col1: col, Row1: row, Col2: col + width - 1, Row2: row + len(values) - 1}
}

// readBackRows caps how much of a write is echoed.
const readBackRows = 20

// readBack reads r after an edit and writes it to res as a TSV block of
// "formula → value" or values, so the caller can check what landed.
func readBack(ctx context.Context, t *target, r excel.Rect, res *tool.Result) error {
	shown := r
	if shown.Rows() > readBackRows {
		shown.Row2 = shown.Row1 + readBackRows - 1
	}
	g, err := t.sheet.Read(ctx, shown, excel.Values|excel.Formulas)
	if err != nil {
		return err
	}
	var b strings.Builder
	b.WriteString("row")
	for col := shown.Col1; col <= shown.Col2; col++ {
		b.WriteString("\t" + excel.ColumnName(col))
	}
	b.WriteByte('\n')
	uncalculated := false
	for i := 0; i < shown.Rows(); i++ {
		fmt.Fprintf(&b, "%d", shown.Row1+i)
		for _, c := range g.Row(i) {
			b.WriteByte('\t')
			switch {
			case c.Formula != "" && c.Kind == excel.Empty:
				b.WriteString(tsvCell(c.Formula))
				uncalculated = true
			case c.Formula != "":
				b.WriteString(tsvCell(c.Formula + " → " + c.Value))
			default:
				b.WriteString(tsvCell(c.Value))
			}
		}
		b.WriteByte('\n')
	}
	res.Block("tsv", b.String())
	if shown != r {
		res.Linef("First %d of %d rows shown.", shown.Rows(), r.Rows())
	}
	if uncalculated {
		res.Note("New formulas have no value until the workbook is recalculated (open it in Excel, or read it with source=recalc).")
	}
	return nil
}

var tsvEscaper = strings.NewReplacer("\t", `\t`, "\r\n", `\n`, "\n", `\n`, "\r", `\n`)

func tsvCell(s string) string { return tsvEscaper.Replace(s) }

// countNonEmpty counts the non-empty cells of r on t's sheet, bounded by the
// used range so a whole-row range stays cheap.
func countNonEmpty(ctx context.Context, t *target, r excel.Rect) (int, error) {
	used, err := t.sheet.UsedRange(ctx)
	if err != nil || used.IsZero() {
		return 0, err
	}
	in, ok := r.Intersect(used)
	if !ok {
		return 0, nil
	}
	n := 0
	for _, page := range in.Pages(65536) {
		g, err := t.sheet.Read(ctx, page, excel.Values|excel.Formulas)
		if err != nil {
			return 0, err
		}
		g.Each(func(int, int, *excel.Cell) { n++ })
	}
	return n, nil
}
