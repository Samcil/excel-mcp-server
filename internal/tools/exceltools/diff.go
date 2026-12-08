package exceltools

import (
	"context"
	"fmt"
	"math"
	"path/filepath"
	"slices"
	"strconv"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/paths"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

type diffArgs struct {
	tool.Workbook
	Other      string  `json:"other" jsonschema:"Absolute path (or synced SharePoint/OneDrive URL) of the second workbook to compare against path"`
	Sheet      string  `json:"sheet,omitempty" jsonschema:"Compare only this sheet (default: every sheet in both workbooks)"`
	Tolerance  float64 `json:"tolerance,omitempty" jsonschema:"Numeric difference threshold below which two numbers count as equal. Default 1e-9"`
	MaxChanges int     `json:"maxChanges,omitempty" jsonschema:"Most changed cells to list per sheet (all changes are still counted). Default 100"`
	tool.Format
}

func (a *diffArgs) Normalize() error {
	if a.Tolerance < 0 {
		return fmt.Errorf("tolerance must be >= 0, not %g", a.Tolerance)
	}
	if a.Tolerance == 0 {
		a.Tolerance = 1e-9
	}
	if a.MaxChanges <= 0 {
		a.MaxChanges = 100
	}
	if strings.TrimSpace(a.Other) == "" {
		return fmt.Errorf("other is required: the second workbook to compare against path")
	}
	otherPath, err := paths.Resolve(a.Other)
	if err != nil {
		return fmt.Errorf("other: %w", err)
	}
	a.Other = otherPath
	return tool.First(
		a.ResolvePath(),
		a.Format.Check(),
	)
}

var diffSpec = tool.Spec[diffArgs]{
	Name:   "excel_diff",
	Title:  "Diff two workbooks",
	Effect: tool.Reads,
	Description: `Compare two workbooks (path as baseline, other as updated) across sheets, defined names, formulas and saved values.

Reports added/removed/re-hidden sheets, changed defined names, newly introduced or resolved errors, and every cell whose formula or value changed (comparing numbers within tolerance). Useful for reviewing model revisions or verifying edits.`,
	Run: runDiff,
}

type sheetDiffSummary struct {
	Sheet      string `json:"sheet"`
	Change     string `json:"change"` // added, removed, visibility
	Detail     string `json:"detail,omitempty"`
}

type nameDiff struct {
	Name   string `json:"name"`
	Scope  string `json:"scope,omitempty"`
	Change string `json:"change"` // added, removed, changed
	Before string `json:"before,omitempty"`
	After  string `json:"after,omitempty"`
}

type cellDiff struct {
	Cell        string `json:"cell"`
	Kind        string `json:"kind"` // formula, value, added, removed
	Before      string `json:"before,omitempty"`
	After       string `json:"after,omitempty"`
	Delta       string `json:"delta,omitempty"`
	BeforeError bool   `json:"beforeError,omitempty"`
	AfterError  bool   `json:"afterError,omitempty"`
}

type sheetCellDiffs struct {
	Sheet       string     `json:"sheet"`
	Total       int        `json:"total"`
	FormulaDiff int        `json:"formulaChanges"`
	ValueDiff   int        `json:"valueChanges"`
	NewErrors   int        `json:"newErrors,omitempty"`
	FixedErrors int        `json:"fixedErrors,omitempty"`
	Cells       []cellDiff `json:"cells"`
	Truncated   bool       `json:"truncated,omitempty"`
}

type diffResult struct {
	Baseline     string             `json:"baseline"`
	Other        string             `json:"other"`
	Tolerance    float64            `json:"tolerance"`
	Equal        bool               `json:"equal"`
	SheetChanges []sheetDiffSummary `json:"sheetChanges,omitempty"`
	NameChanges  []nameDiff         `json:"nameChanges,omitempty"`
	CellDiffs    []sheetCellDiffs   `json:"cellDiffs,omitempty"`
	TotalCells   int                `json:"totalChangedCells"`
}

func runDiff(ctx context.Context, env *tool.Env, a *diffArgs) (*tool.Result, error) {
	if strings.EqualFold(filepath.Clean(a.Path), filepath.Clean(a.Other)) {
		out := &diffResult{Baseline: a.Path, Other: a.Other, Tolerance: a.Tolerance, Equal: true}
		if a.JSON() {
			return tool.JSON(out), nil
		}
		return renderDiff(out, a), nil
	}
	var out *diffResult
	// Lock the two paths in canonical order so concurrent diff(A,B) and diff(B,A) never deadlock.
	first, second := a.Path, a.Other
	swapped := strings.ToLower(second) < strings.ToLower(first)
	if swapped {
		first, second = second, first
	}
	err := env.Store.ReadWorkbook(ctx, first, store.Saved, func(wb1 excel.Workbook) error {
		return env.Store.ReadWorkbook(ctx, second, store.Saved, func(wb2 excel.Workbook) error {
			wbA, wbB := wb1, wb2
			if swapped {
				wbA, wbB = wb2, wb1
			}
			var err error
			out, err = computeDiff(ctx, wbA, wbB, a)
			return err
		})
	})
	if err != nil {
		return nil, err
	}
	if a.JSON() {
		return tool.JSON(out), nil
	}
	return renderDiff(out, a), nil
}

func computeDiff(ctx context.Context, wbA, wbB excel.Workbook, a *diffArgs) (*diffResult, error) {
	sheetsA, err := wbA.Sheets(ctx)
	if err != nil {
		return nil, err
	}
	sheetsB, err := wbB.Sheets(ctx)
	if err != nil {
		return nil, err
	}
	res := &diffResult{
		Baseline:  wbA.Path(),
		Other:     wbB.Path(),
		Tolerance: a.Tolerance,
	}

	byNameA := map[string]excel.SheetInfo{}
	for _, s := range sheetsA {
		byNameA[strings.ToLower(s.Name)] = s
	}
	byNameB := map[string]excel.SheetInfo{}
	for _, s := range sheetsB {
		byNameB[strings.ToLower(s.Name)] = s
	}

	if a.Sheet == "" {
		for _, s := range sheetsA {
			b, ok := byNameB[strings.ToLower(s.Name)]
			if !ok {
				res.SheetChanges = append(res.SheetChanges, sheetDiffSummary{Sheet: s.Name, Change: "removed"})
			} else if s.Visibility != b.Visibility {
				res.SheetChanges = append(res.SheetChanges, sheetDiffSummary{
					Sheet:  s.Name,
					Change: "visibility",
					Detail: fmt.Sprintf("%s → %s", s.Visibility, b.Visibility),
				})
			}
		}
		for _, s := range sheetsB {
			if _, ok := byNameA[strings.ToLower(s.Name)]; !ok {
				res.SheetChanges = append(res.SheetChanges, sheetDiffSummary{Sheet: s.Name, Change: "added"})
			}
		}

		namesA, _ := wbA.Names(ctx)
		namesB, _ := wbB.Names(ctx)
		res.NameChanges = diffDefinedNames(namesA, namesB)
	}

	// Determine sheets to compare cell-by-cell.
	type pair struct{ a, b excel.SheetInfo }
	var pairs []pair
	if a.Sheet != "" {
		sa, okA := byNameA[strings.ToLower(a.Sheet)]
		sb, okB := byNameB[strings.ToLower(a.Sheet)]
		if !okA {
			return nil, fmt.Errorf("sheet %q not found in baseline %s", a.Sheet, wbA.Path())
		}
		if !okB {
			return nil, fmt.Errorf("sheet %q not found in other %s", a.Sheet, wbB.Path())
		}
		pairs = append(pairs, pair{sa, sb})
	} else {
		for _, sa := range sheetsA {
			if sb, ok := byNameB[strings.ToLower(sa.Name)]; ok && !sa.IsChart && !sb.IsChart {
				pairs = append(pairs, pair{sa, sb})
			}
		}
	}

	for _, p := range pairs {
		union := unionRect(p.a.UsedRange, p.b.UsedRange)
		if union.IsZero() {
			continue
		}
		shA, err := wbA.Sheet(ctx, p.a.Name)
		if err != nil {
			return nil, err
		}
		shB, err := wbB.Sheet(ctx, p.b.Name)
		if err != nil {
			return nil, err
		}
		gridA, err := shA.Read(ctx, union, excel.Values|excel.Formulas)
		if err != nil {
			return nil, err
		}
		gridB, err := shB.Read(ctx, union, excel.Values|excel.Formulas)
		if err != nil {
			return nil, err
		}
		sd := diffGrids(p.a.Name, gridA, gridB, a.Tolerance, a.MaxChanges)
		if sd.Total > 0 {
			res.CellDiffs = append(res.CellDiffs, sd)
			res.TotalCells += sd.Total
		}
	}

	res.Equal = len(res.SheetChanges) == 0 && len(res.NameChanges) == 0 && res.TotalCells == 0
	return res, nil
}

func unionRect(a, b excel.Rect) excel.Rect {
	if a.IsZero() {
		return b
	}
	if b.IsZero() {
		return a
	}
	return a.Union(b)
}

func diffDefinedNames(a, b []excel.DefinedName) []nameDiff {
	key := func(n excel.DefinedName) string {
		return strings.ToLower(n.Scope) + "\x00" + strings.ToLower(n.Name)
	}
	mapA := make(map[string]excel.DefinedName, len(a))
	for _, n := range a {
		mapA[key(n)] = n
	}
	mapB := make(map[string]excel.DefinedName, len(b))
	for _, n := range b {
		mapB[key(n)] = n
	}
	var out []nameDiff
	for k, na := range mapA {
		nb, ok := mapB[k]
		if !ok {
			out = append(out, nameDiff{Name: na.Name, Scope: na.Scope, Change: "removed", Before: na.RefersTo})
		} else if na.RefersTo != nb.RefersTo {
			out = append(out, nameDiff{Name: na.Name, Scope: na.Scope, Change: "changed", Before: na.RefersTo, After: nb.RefersTo})
		}
	}
	for k, nb := range mapB {
		if _, ok := mapA[k]; !ok {
			out = append(out, nameDiff{Name: nb.Name, Scope: nb.Scope, Change: "added", After: nb.RefersTo})
		}
	}
	slices.SortFunc(out, func(x, y nameDiff) int {
		if c := strings.Compare(strings.ToLower(x.Name), strings.ToLower(y.Name)); c != 0 {
			return c
		}
		return strings.Compare(strings.ToLower(x.Scope), strings.ToLower(y.Scope))
	})
	return out
}

func diffGrids(sheet string, a, b *excel.Grid, tol float64, maxChanges int) sheetCellDiffs {
	out := sheetCellDiffs{Sheet: sheet}
	r := a.Rect
	C := r.Cols()
	for i := 0; i < len(a.Cells); i++ {
		ca, cb := &a.Cells[i], &b.Cells[i]
		if cellsEqual(ca, cb, tol) {
			continue
		}
		out.Total++
		beforeErr := ca.Kind == excel.Error
		afterErr := cb.Kind == excel.Error
		if !beforeErr && afterErr {
			out.NewErrors++
		} else if beforeErr && !afterErr {
			out.FixedErrors++
		}
		kind := classifyDiffKind(ca, cb)
		if kind == "formula" {
			out.FormulaDiff++
		} else {
			out.ValueDiff++
		}
		if len(out.Cells) >= maxChanges {
			out.Truncated = true
			continue
		}
		row := r.Row1 + i/C
		col := r.Col1 + i%C
		out.Cells = append(out.Cells, cellDiff{
			Cell:        excel.CellName(col, row),
			Kind:        kind,
			Before:      formatCellSummary(ca),
			After:       formatCellSummary(cb),
			Delta:       numericDelta(ca, cb),
			BeforeError: beforeErr,
			AfterError:  afterErr,
		})
	}
	return out
}

func cellsEqual(a, b *excel.Cell, tol float64) bool {
	if a.Formula != b.Formula {
		return false
	}
	if a.Kind == excel.Empty && b.Kind == excel.Empty {
		return true
	}
	if a.Kind == excel.Number && b.Kind == excel.Number {
		fa, errA := strconv.ParseFloat(a.Value, 64)
		fb, errB := strconv.ParseFloat(b.Value, 64)
		if errA == nil && errB == nil {
			return math.Abs(fa-fb) <= tol
		}
	}
	return a.Kind == b.Kind && a.Value == b.Value
}

func classifyDiffKind(a, b *excel.Cell) string {
	emptyA := a.Kind == excel.Empty && a.Formula == ""
	emptyB := b.Kind == excel.Empty && b.Formula == ""
	switch {
	case emptyA && !emptyB:
		return "added"
	case !emptyA && emptyB:
		return "removed"
	case a.Formula != b.Formula:
		return "formula"
	default:
		return "value"
	}
}

func formatCellSummary(c *excel.Cell) string {
	if c.Formula != "" {
		if c.Value != "" {
			return c.Formula + " → " + c.Value
		}
		return c.Formula
	}
	return c.Value
}

func numericDelta(a, b *excel.Cell) string {
	if a.Kind != excel.Number || b.Kind != excel.Number {
		return ""
	}
	fa, errA := strconv.ParseFloat(a.Value, 64)
	fb, errB := strconv.ParseFloat(b.Value, 64)
	if errA != nil || errB != nil {
		return ""
	}
	d := fb - fa
	if d == 0 {
		return ""
	}
	sign := "+"
	if d < 0 {
		sign = ""
	}
	return sign + strconv.FormatFloat(d, 'g', 6, 64)
}

func renderDiff(out *diffResult, a *diffArgs) *tool.Result {
	r := tool.New()
	if out.Equal {
		r.Linef("**No differences** between `%s` and `%s` (tolerance %g).", out.Baseline, out.Other, out.Tolerance)
		return r
	}
	r.Linef("**Diff**: `%s` → `%s` (tolerance %g)", out.Baseline, out.Other, out.Tolerance)
	r.Linef("%d sheet change(s) · %d defined-name change(s) · %d changed cell(s) across %d sheet(s).",
		len(out.SheetChanges), len(out.NameChanges), out.TotalCells, len(out.CellDiffs))

	if len(out.SheetChanges) > 0 {
		r.Heading(3, "Sheets")
		rows := make([][]string, len(out.SheetChanges))
		for i, s := range out.SheetChanges {
			rows[i] = []string{s.Sheet, s.Change, s.Detail}
		}
		r.Table([]string{"Sheet", "Change", "Detail"}, rows)
	}
	if len(out.NameChanges) > 0 {
		r.Heading(3, "Defined names")
		rows := make([][]string, len(out.NameChanges))
		for i, n := range out.NameChanges {
			rows[i] = []string{n.Name, n.Scope, n.Change, n.Before, n.After}
		}
		r.Table([]string{"Name", "Scope", "Change", "Before", "After"}, rows)
	}
	for _, sd := range out.CellDiffs {
		r.Heading(3, "%s (%d changes: %d formula, %d value)", sd.Sheet, sd.Total, sd.FormulaDiff, sd.ValueDiff)
		if sd.NewErrors > 0 || sd.FixedErrors > 0 {
			r.Linef("Errors: +%d new · -%d fixed", sd.NewErrors, sd.FixedErrors)
		}
		rows := make([][]string, len(sd.Cells))
		for i, c := range sd.Cells {
			rows[i] = []string{c.Cell, c.Kind, c.Before, c.After, c.Delta}
		}
		r.Table([]string{"Cell", "Kind", "Before", "After", "Delta"}, rows)
		if sd.Truncated {
			r.Linef("… %d more changed cell(s) on %s; raise maxChanges to see more.", sd.Total-len(sd.Cells), sd.Sheet)
		}
	}
	return r
}
