package exceltools

import (
	"context"
	"fmt"
	"regexp"
	"slices"
	"strings"

	"office-mcp/internal/analysis"
	"office-mcp/internal/excel"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

type findArgs struct {
	tool.Workbook
	Query      string `json:"query,omitempty" jsonschema:"What to look for. what=text: text or a regular expression (regex=true), case-insensitive. what=errors: optional error to keep, e.g. #REF!. what=references or what=precedents: a defined name, a sheet name (references only), or a cell/range (Data!B2:B9, or B2:B9 on sheet)"`
	Regex      bool   `json:"regex,omitempty" jsonschema:"Treat query as a regular expression (RE2 syntax)"`
	In         string `json:"in,omitempty" jsonschema:"Search formulas, values or both (default),enum=formulas,enum=values,enum=both"`
	Sheet      string `json:"sheet,omitempty" jsonschema:"Search only this sheet (default: every sheet). For what=references and what=precedents it is instead the sheet an unqualified range in query is on, and every sheet is searched"`
	What       string `json:"what,omitempty" jsonschema:"text (default): cells containing query; errors: cells holding error values, and formulas containing #REF!; references: formula cells that read the name, sheet or range in query (downstream dependents); precedents: trace upstream cells and inputs feeding query (root-cause audit),enum=text,enum=errors,enum=references,enum=precedents"`
	Depth      int    `json:"depth,omitempty" jsonschema:"Max hops for what=precedents (default 3) or multi-hop what=references (default 1). 1 to 10"`
	MaxResults int    `json:"maxResults,omitempty" jsonschema:"Most cells to list (all matches are still counted). Default 100"`
	tool.Format
}

func (a *findArgs) Normalize() error {
	if a.In == "" {
		a.In = "both"
	}
	if a.What == "" {
		a.What = "text"
	}
	if a.MaxResults <= 0 {
		a.MaxResults = 100
	}
	if a.Depth == 0 {
		if a.What == "precedents" {
			a.Depth = 3
		} else {
			a.Depth = 1
		}
	}
	if a.Depth < 1 || a.Depth > 10 {
		return fmt.Errorf("depth must be between 1 and 10, not %d", a.Depth)
	}
	if a.Query == "" && a.What != "errors" {
		return fmt.Errorf("query is required for what=%s", a.What)
	}
	return tool.First(
		a.ResolvePath(),
		tool.OneOf("in", a.In, "formulas", "values", "both"),
		tool.OneOf("what", a.What, "text", "errors", "references", "precedents"),
		a.Format.Check(),
	)
}

var findSpec = tool.Spec[findArgs]{
	Name:   "excel_find",
	Title:  "Find cells",
	Effect: tool.Reads,
	Description: `Search a workbook's cells: one pass per sheet over formulas and saved values together.

what=text finds formulas and/or values containing query (regex=true for a regular expression).
what=errors lists cells holding error values (#REF!, #NAME?, #N/A …) with counts per sheet and error, plus formulas containing a broken #REF! reference; query keeps one kind.
what=references finds every formula that reads a defined name, a sheet or a range (downstream dependents); set depth > 1 to trace multi-hop downstream impact.
what=precedents traces upstream formulas, inputs and root-cause errors feeding the cell, range or defined name in query (up to depth hops, default 3).

Results are grouped by sheet with each cell's formula and saved value.`,
	Run: runFind,
}

type findMatch struct {
	Cell    string `json:"cell"`
	Formula string `json:"formula,omitempty"`
	Value   string `json:"value,omitempty"`
	Via     string `json:"via,omitempty"`
}

type findSheet struct {
	Sheet   string         `json:"sheet"`
	Matches int            `json:"matches"`
	Errors  map[string]int `json:"errorCounts,omitempty"`
	Cells   []findMatch    `json:"cells"`
	Sampled bool           `json:"sampled,omitempty"`
}

type findResult struct {
	Query     string      `json:"query,omitempty"`
	What      string      `json:"what"`
	Target    string      `json:"target,omitempty"`
	Total     int         `json:"total"`
	Listed    int         `json:"listed"`
	Sheets    []findSheet `json:"sheets"`
	Searched  int         `json:"sheetsSearched"`
	Truncated bool        `json:"truncated,omitempty"`
}

// matcher decides whether one cell matches; via explains how.
type matcher func(s *analysis.Sheet, fc *analysis.FormulaCell, cc *analysis.ConstCell) (via string, ok bool)

func runFind(ctx context.Context, env *tool.Env, a *findArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadWorkbook(ctx, a.Path, store.Saved, func(wb excel.Workbook) error {
		plan := readPlan{}
		if a.Sheet != "" && a.What != "references" && a.What != "precedents" {
			plan.sheets = []string{a.Sheet}
		}
		snap, err := takeSnapshot(ctx, wb, plan)
		if err != nil {
			return err
		}
		out := &findResult{Query: a.Query, What: a.What, Searched: len(snap.model.Sheets)}
		switch a.What {
		case "precedents":
			if err := tracePrecedents(ctx, wb, snap.model, a, out); err != nil {
				return err
			}
		case "references":
			if a.Depth > 1 {
				if err := traceDependents(ctx, wb, snap.model, a, out); err != nil {
					return err
				}
			} else {
				match, target, err := referenceMatcher(ctx, wb, snap.model, a)
				if err != nil {
					return err
				}
				out.Target = target
				collect(snap.model, match, a.MaxResults, out)
			}
		default:
			var match matcher
			switch a.What {
			case "text":
				match, err = textMatcher(a)
			case "errors":
				match = errorMatcher(a)
			}
			if err != nil {
				return err
			}
			collect(snap.model, match, a.MaxResults, out)
		}
		if a.JSON() {
			res = tool.JSON(out)
		} else {
			res = renderFind(out, a)
		}
		return nil
	})
	return res, err
}

// collect runs match over every cell read, in reading order per sheet.
func collect(m *analysis.Model, match matcher, maxResults int, out *findResult) {
	for _, s := range m.Sheets {
		fs := findSheet{Sheet: s.Name(), Sampled: s.Sampled}
		add := func(col, row int32, formula, value, via string, kind excel.Kind) {
			fs.Matches++
			if kind == excel.Error {
				if fs.Errors == nil {
					fs.Errors = map[string]int{}
				}
				fs.Errors[value]++
			}
			if out.Listed < maxResults {
				fs.Cells = append(fs.Cells, findMatch{Cell: excel.CellName(int(col), int(row)), Formula: formula, Value: value, Via: via})
				out.Listed++
			} else {
				out.Truncated = true
			}
		}
		fi, ci := 0, 0
		for fi < len(s.Formulas) || ci < len(s.Constants) {
			// Merge the two reading-order lists so results stay in reading order.
			useFormula := ci >= len(s.Constants) || (fi < len(s.Formulas) && before(s.Formulas[fi].Row, s.Formulas[fi].Col, s.Constants[ci].Row, s.Constants[ci].Col))
			if useFormula {
				fc := &s.Formulas[fi]
				fi++
				if via, ok := match(s, fc, nil); ok {
					add(fc.Col, fc.Row, fc.Formula, fc.Value, via, fc.Kind)
				}
				continue
			}
			cc := &s.Constants[ci]
			ci++
			if via, ok := match(s, nil, cc); ok {
				add(cc.Col, cc.Row, "", cc.Value, via, cc.Kind)
			}
		}
		out.Total += fs.Matches
		if fs.Matches > 0 {
			out.Sheets = append(out.Sheets, fs)
		}
	}
}

func before(r1, c1, r2, c2 int32) bool { return r1 < r2 || (r1 == r2 && c1 < c2) }

func textMatcher(a *findArgs) (matcher, error) {
	var test func(string) bool
	if a.Regex {
		re, err := regexp.Compile("(?i)" + a.Query)
		if err != nil {
			return nil, fmt.Errorf("query is not a valid regular expression: %w", err)
		}
		test = re.MatchString
	} else {
		q := strings.ToLower(a.Query)
		test = func(s string) bool { return strings.Contains(strings.ToLower(s), q) }
	}
	inFormulas, inValues := a.In != "values", a.In != "formulas"
	return func(_ *analysis.Sheet, fc *analysis.FormulaCell, cc *analysis.ConstCell) (string, bool) {
		if fc != nil {
			if inFormulas && test(fc.Formula) {
				return "formula", true
			}
			return "value", inValues && test(fc.Value)
		}
		return "value", inValues && test(cc.Value)
	}, nil
}

func errorMatcher(a *findArgs) matcher {
	want := strings.ToUpper(strings.TrimSpace(a.Query))
	return func(s *analysis.Sheet, fc *analysis.FormulaCell, cc *analysis.ConstCell) (string, bool) {
		value, kind := "", excel.Empty
		if fc != nil {
			value, kind = fc.Value, fc.Kind
			if a.In != "values" && s.Patterns.Get(fc.Pattern).RefError && (want == "" || want == "#REF!") {
				return "formula contains #REF!", true
			}
		} else {
			value, kind = cc.Value, cc.Kind
		}
		if a.In == "formulas" || kind != excel.Error {
			return "", false
		}
		return "", want == "" || strings.EqualFold(value, want)
	}
}

// referenceMatcher resolves query to a defined name, a sheet or a range and
// matches formula cells whose resolved precedents reach it.
func referenceMatcher(ctx context.Context, wb excel.Workbook, m *analysis.Model, a *findArgs) (matcher, string, error) {
	q := strings.TrimSpace(a.Query)
	var name *analysis.Name
	for _, n := range m.Names.List {
		if strings.EqualFold(n.Name, q) && (name == nil || strings.EqualFold(n.Scope, a.Sheet)) {
			name = n
		}
	}
	var targets []analysis.Area
	var targetSheet, label string
	switch {
	case name != nil:
		targets = name.Areas
		label = fmt.Sprintf("defined name %s (%s)", name.Name, name.RefersTo)
	default:
		if info, ok := m.SheetInfo(q); ok {
			targetSheet = info.Name
			label = "sheet " + info.Name
			break
		}
		sheet, rect, err := excel.ResolveTarget(ctx, wb, a.Sheet, q)
		if err != nil {
			return nil, "", fmt.Errorf("query %q is not a defined name, a sheet or a range: %w", q, err)
		}
		if info, ok := m.SheetInfo(sheet); ok {
			sheet = info.Name
		}
		targets = []analysis.Area{{Sheet: sheet, Rect: rect}}
		label = "range " + targets[0].String()
	}
	hits := func(areas []analysis.Area) (string, bool) {
		for _, ar := range areas {
			if targetSheet != "" && strings.EqualFold(ar.Sheet, targetSheet) {
				return ar.String(), true
			}
			for _, t := range targets {
				if strings.EqualFold(ar.Sheet, t.Sheet) {
					if _, ok := ar.Rect.Intersect(t.Rect); ok {
						return ar.String(), true
					}
				}
			}
		}
		return "", false
	}
	// A family that cannot reach the target from any of its cells is skipped
	// without resolving each cell.
	reachable := map[*analysis.Sheet]map[int32]bool{}
	familyReaches := func(s *analysis.Sheet, pat int32) bool {
		byPat := reachable[s]
		if byPat == nil {
			byPat = map[int32]bool{}
			reachable[s] = byPat
		}
		if v, ok := byPat[pat]; ok {
			return v
		}
		f := s.FamilyOf(pat)
		ok := false
		for _, r := range f.Rects {
			if _, hit := hits(m.AreasOver(s, f.Pattern, r)); hit {
				ok = true
				break
			}
		}
		if !ok && name != nil {
			ok = usesName(f.Pattern, name, s.Name(), m)
		}
		byPat[pat] = ok
		return ok
	}
	return func(s *analysis.Sheet, fc *analysis.FormulaCell, _ *analysis.ConstCell) (string, bool) {
		if fc == nil || !familyReaches(s, fc.Pattern) {
			return "", false
		}
		p := s.Patterns.Get(fc.Pattern)
		if targetSheet != "" && strings.EqualFold(s.Name(), targetSheet) {
			return "", false // a sheet's references to itself are not what was asked
		}
		if name != nil && usesName(p, name, s.Name(), m) {
			return "name " + name.Name, true
		}
		if via, ok := hits(m.AreasAt(s, p, int(fc.Col), int(fc.Row))); ok {
			return "reads " + via, true
		}
		return "", false
	}, label, nil
}

func usesName(p *analysis.Pattern, n *analysis.Name, sheet string, m *analysis.Model) bool {
	return slices.ContainsFunc(p.Names, func(nr analysis.NameRef) bool {
		return nr.Book == "" && m.Names.Lookup(nr.Name, sheet, nr.Sheet) == n
	})
}

func renderFind(out *findResult, a *findArgs) *tool.Result {
	r := tool.New()
	what := a.What
	if out.Target != "" {
		what += " to " + out.Target
	} else if a.Query != "" {
		what += fmt.Sprintf(" %q", a.Query)
	}
	r.Linef("**%d matches** for %s in %d of %d sheets searched.", out.Total, what, len(out.Sheets), out.Searched)
	for _, s := range out.Sheets {
		r.Heading(3, "%s (%d)", s.Sheet, s.Matches)
		if len(s.Errors) > 0 {
			var parts []string
			for e, n := range s.Errors {
				parts = append(parts, fmt.Sprintf("%s %d", e, n))
			}
			slices.Sort(parts)
			r.Linef("Errors: %s", strings.Join(parts, " · "))
		}
		if len(s.Cells) == 0 {
			continue
		}
		rows := make([][]string, len(s.Cells))
		for i, c := range s.Cells {
			rows[i] = []string{c.Cell, c.Formula, c.Value, c.Via}
		}
		r.Table([]string{"Cell", "Formula", "Value", "Match"}, rows)
		if s.Matches > len(s.Cells) {
			r.Linef("… %d more on this sheet.", s.Matches-len(s.Cells))
		}
	}
	if out.Truncated {
		r.Note("Listed the first %d cells; raise maxResults or narrow with sheet to see more.", a.MaxResults)
	}
	return r
}
