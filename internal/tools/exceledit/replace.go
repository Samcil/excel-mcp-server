package exceledit

import (
	"context"
	"fmt"
	"regexp"
	"slices"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

type replaceArgs struct {
	tool.Workbook
	SheetArg
	RangeArg
	Find      string  `json:"find" jsonschema:"Text to find; a regular expression (RE2 syntax) when regex is true"`
	Replace   *string `json:"replace" jsonschema:"Replacement text; empty deletes each match. With regex, $1 or ${name} inserts a capture group (write $$ for a literal dollar)"`
	In        string  `json:"in,omitempty" jsonschema:"formulas (default): formula text; values: text constants (not numbers, dates or formula results); both,enum=formulas,enum=values,enum=both"`
	Regex     bool    `json:"regex,omitempty" jsonschema:"Treat find as a regular expression"`
	MatchCase bool    `json:"matchCase,omitempty" jsonschema:"Match upper and lower case exactly (default: ignore case)"`
	Preview   *bool   `json:"preview,omitempty" jsonschema:"true (default): list every change without saving; false: apply them"`

	re *regexp.Regexp
}

func (a *replaceArgs) Normalize() error {
	if a.In == "" {
		a.In = "formulas"
	}
	if a.Preview == nil {
		preview := true
		a.Preview = &preview
	}
	if err := tool.First(a.ResolvePath(), tool.OneOf("in", a.In, "formulas", "values", "both"),
		requireArgs("replace", need{"find", a.Find != "", "the text to look for"},
			need{"replace", a.Replace != nil, `the replacement; "" deletes matches`})); err != nil {
		return err
	}
	pattern := a.Find
	if !a.Regex {
		pattern = regexp.QuoteMeta(pattern)
	}
	if !a.MatchCase {
		pattern = "(?i)" + pattern
	}
	re, err := regexp.Compile(pattern)
	if err != nil {
		return fmt.Errorf("find is not a valid regular expression: %w", err)
	}
	a.re = re
	return nil
}

// apply returns s with every match replaced.
func (a *replaceArgs) apply(s string) string {
	if a.Regex {
		return a.re.ReplaceAllString(s, *a.Replace)
	}
	return a.re.ReplaceAllLiteralString(s, *a.Replace)
}

// editFormula is the replacement applied to a formula's text after its "=",
// so a pattern can never remove the sign that makes it a formula.
func (a *replaceArgs) editFormula(formula string) (string, bool) {
	next := "=" + a.apply(formula[1:])
	return next, next != formula
}

var replaceSpec = tool.Spec[replaceArgs]{
	Name:   "excel_replace",
	Title:  "Find and replace",
	Effect: tool.Destroys,
	Description: `Find and replace text in formulas (default) and/or text values, in one range, one sheet, or every sheet when neither sheet nor range is given.

Safe by default: preview=true lists every change as before → after and saves nothing. Run again with preview=false to apply exactly those changes.

Plain text by default; regex=true takes an RE2 regular expression and $1 / ${name} in replace insert capture groups. Case is ignored unless matchCase=true. In formulas only the text after the leading equals sign is searched.

Typical uses: repoint references after renaming a sheet ('Old Sheet'! → 'New Sheet'!), swap one defined name for another, fix a hard-coded rate in every formula.`,
	Run: runReplace,
}

type replacement struct {
	sheet    string
	col, row int
	before   string
	after    string
	formula  bool
}

// replaceScope is one sheet area to search.
type replaceScope struct {
	sheet string
	rect  excel.Rect
}

func runReplace(ctx context.Context, env *tool.Env, a *replaceArgs) (*tool.Result, error) {
	var changes []replacement
	var skipped []string
	if *a.Preview {
		// Live: when the workbook is open in Excel, apply edits it there (and
		// leaves it unsaved), so the preview must see what apply will see.
		err := env.Store.ReadWorkbook(ctx, a.Path, store.Live, func(wb excel.Workbook) error {
			var err error
			changes, skipped, err = findReplacements(ctx, wb, a)
			return err
		})
		if err != nil {
			return nil, err
		}
		return replaceReport(tool.New(), a, changes, skipped, true), nil
	}
	res := tool.New()
	err := edit(ctx, env, a.Path, res, func(wb excel.Workbook) error {
		var err error
		if changes, skipped, err = findReplacements(ctx, wb, a); err != nil {
			return err
		}
		if err := applyReplacements(ctx, wb, a, changes); err != nil {
			return err
		}
		replaceReport(res, a, changes, skipped, false)
		return nil
	})
	if err != nil {
		return nil, err
	}
	return res, nil
}

// replaceScopes lists the areas to search: the given range, the given
// sheet's used range, or every worksheet's used range.
func replaceScopes(ctx context.Context, wb excel.Workbook, sheet, rng string) ([]replaceScope, error) {
	var names []string
	var rect excel.Rect
	if sheet == "" && rng == "" {
		infos, err := wb.Sheets(ctx)
		if err != nil {
			return nil, err
		}
		for _, s := range infos {
			if !s.IsChart {
				names = append(names, s.Name)
			}
		}
	} else {
		name, r, err := excel.ResolveTarget(ctx, wb, sheet, rng)
		if err != nil {
			return nil, err
		}
		names, rect = []string{name}, r
	}
	var out []replaceScope
	for _, name := range names {
		r := rect
		if r.IsZero() {
			sh, err := wb.Sheet(ctx, name)
			if err != nil {
				return nil, err
			}
			if r, err = sh.UsedRange(ctx); err != nil {
				return nil, err
			}
		}
		if !r.IsZero() {
			out = append(out, replaceScope{name, r})
		}
	}
	return out, nil
}

func findReplacements(ctx context.Context, wb excel.Workbook, a *replaceArgs) ([]replacement, []string, error) {
	scopes, err := replaceScopes(ctx, wb, a.Sheet, a.Range)
	if err != nil {
		return nil, nil, err
	}
	inFormulas, inValues := a.In != "values", a.In != "formulas"
	var changes []replacement
	var skipped []string
	for _, sc := range scopes {
		sh, err := wb.Sheet(ctx, sc.sheet)
		if err != nil {
			return nil, nil, err
		}
		for _, page := range sc.rect.Pages(65536) {
			g, err := sh.Read(ctx, page, excel.Values|excel.Formulas)
			if err != nil {
				return nil, nil, err
			}
			g.Each(func(col, row int, c *excel.Cell) {
				switch {
				case c.Formula != "" && inFormulas:
					if next, ok := a.editFormula(c.Formula); ok {
						changes = append(changes, replacement{sc.sheet, col, row, c.Formula, next, true})
					}
				case c.Formula == "" && c.Kind == excel.Text && inValues:
					next := a.apply(c.Value)
					switch {
					case next == c.Value:
					case strings.HasPrefix(next, "="):
						// Write would store it as a formula, not text.
						skipped = append(skipped, excel.QuoteSheet(sc.sheet)+"!"+excel.CellName(col, row))
					default:
						changes = append(changes, replacement{sc.sheet, col, row, c.Value, next, false})
					}
				}
			})
		}
	}
	return changes, skipped, nil
}

func applyReplacements(ctx context.Context, wb excel.Workbook, a *replaceArgs, changes []replacement) error {
	formulaSheets := map[string]bool{}
	for _, ch := range changes {
		if ch.formula {
			formulaSheets[ch.sheet] = true
		}
	}
	scopes, err := replaceScopes(ctx, wb, a.Sheet, a.Range)
	if err != nil {
		return err
	}
	for _, sc := range scopes {
		if !formulaSheets[sc.sheet] {
			continue
		}
		t, err := resolve(ctx, wb, sc.sheet, "")
		if err != nil {
			return err
		}
		if _, err := t.editor.ReplaceFormulas(ctx, sc.rect, a.editFormula); err != nil {
			return fmt.Errorf("sheet %s: %w", sc.sheet, err)
		}
	}
	for _, ch := range changes {
		if ch.formula {
			continue
		}
		t, err := resolve(ctx, wb, ch.sheet, "")
		if err != nil {
			return err
		}
		if err := t.editor.Write(ctx, ch.col, ch.row, [][]any{{ch.after}}); err != nil {
			return fmt.Errorf("%s!%s: %w", ch.sheet, excel.CellName(ch.col, ch.row), err)
		}
	}
	return nil
}

// previewRows caps the change table; the counts always cover everything.
const previewRows = 200

func replaceReport(res *tool.Result, a *replaceArgs, changes []replacement, skipped []string, preview bool) *tool.Result {
	mode := "plain text"
	if a.Regex {
		mode = "regex"
	}
	if len(changes) == 0 {
		res.Linef("No matches for %q (%s) in %s — nothing changed.", a.Find, mode, a.In)
	} else {
		perSheet := map[string]int{}
		var order []string
		for _, ch := range changes {
			if perSheet[ch.sheet] == 0 {
				order = append(order, ch.sheet)
			}
			perSheet[ch.sheet]++
		}
		parts := make([]string, len(order))
		for i, s := range order {
			parts[i] = fmt.Sprintf("%s %d", excel.QuoteSheet(s), perSheet[s])
		}
		verb := "Replaced"
		if preview {
			verb = "Preview: would replace"
		}
		res.Linef("%s %q → %q (%s) in %d cells: %s.", verb, a.Find, *a.Replace, mode, len(changes), strings.Join(parts, ", "))
		rows := make([][]string, 0, min(len(changes), previewRows))
		for _, ch := range changes[:min(len(changes), previewRows)] {
			rows = append(rows, []string{excel.QuoteSheet(ch.sheet) + "!" + excel.CellName(ch.col, ch.row), ch.before, ch.after})
		}
		res.Table([]string{"cell", "before", "after"}, rows)
		if len(changes) > previewRows {
			res.Linef("…and %d more.", len(changes)-previewRows)
		}
	}
	if len(skipped) > 0 {
		res.Note("Not changed, because the new text would start with an equals sign and be stored as a formula: %s.", strings.Join(skipped, ", "))
	}
	if preview && len(changes) > 0 {
		res.Note("Nothing was saved. Call again with preview=false to apply these changes.")
	}
	if !preview && slices.ContainsFunc(changes, func(ch replacement) bool { return ch.formula }) {
		res.Note("Changed formulas keep their last calculated values until Excel recalculates them (on opening the workbook, or read with source=recalc).")
	}
	return res
}
