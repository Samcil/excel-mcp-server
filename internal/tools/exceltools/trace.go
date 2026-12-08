package exceltools

import (
	"context"
	"fmt"
	"slices"
	"sort"
	"strings"

	"office-mcp/internal/analysis"
	"office-mcp/internal/excel"
)

type cellKey struct {
	sheet string // lower-case sheet name
	col   int32
	row   int32
}

type tracedCell struct {
	sheet   string
	col     int32
	row     int32
	formula string
	value   string
	kind    excel.Kind
	hop     int
	via     string
}

const maxTraceAreaCells = 2000

func tracePrecedents(ctx context.Context, wb excel.Workbook, m *analysis.Model, a *findArgs, out *findResult) error {
	seeds, label, err := resolveSeedAreas(ctx, wb, m, a.Sheet, a.Query)
	if err != nil {
		return err
	}
	out.Target = label

	bySheet := sheetMap(m)
	type node struct {
		sheet  *analysis.Sheet
		col    int32
		row    int32
		hop    int
		origin string
	}

	var queue []node
	visited := map[cellKey]bool{}

	for _, ar := range seeds {
		s := bySheet[strings.ToLower(ar.Sheet)]
		if s == nil {
			continue
		}
		for _, fc := range formulasInRect(s, ar.Rect, maxTraceAreaCells) {
			k := cellKey{strings.ToLower(s.Name()), fc.Col, fc.Row}
			if !visited[k] {
				visited[k] = true
				queue = append(queue, node{sheet: s, col: fc.Col, row: fc.Row, hop: 0})
			}
		}
	}

	var found []tracedCell
	for len(queue) > 0 {
		cur := queue[0]
		queue = queue[1:]
		if cur.hop >= a.Depth {
			continue
		}
		fc := findFormulaCell(cur.sheet, cur.col, cur.row)
		if fc == nil {
			continue
		}
		pat := cur.sheet.Patterns.Get(fc.Pattern)
		areas := m.AreasAt(cur.sheet, pat, int(cur.col), int(cur.row))
		parentRef := excel.QuoteSheet(cur.sheet.Name()) + "!" + excel.CellName(int(cur.col), int(cur.row))
		for _, ar := range areas {
			ts := bySheet[strings.ToLower(ar.Sheet)]
			if ts == nil {
				continue
			}
			// Collect both formulas and constants inside ar.Rect (capped for whole-column refs).
			for _, fup := range formulasInRect(ts, ar.Rect, maxTraceAreaCells) {
				k := cellKey{strings.ToLower(ts.Name()), fup.Col, fup.Row}
				if visited[k] {
					continue
				}
				visited[k] = true
				via := fmt.Sprintf("hop %d ← %s", cur.hop+1, parentRef)
				if fup.Kind == excel.Error || ts.Patterns.Get(fup.Pattern).RefError {
					if !hasErrorPrecedent(m, bySheet, ts, fup) {
						via += " [root-cause error]"
					}
				}
				found = append(found, tracedCell{
					sheet: ts.Name(), col: fup.Col, row: fup.Row,
					formula: fup.Formula, value: fup.Value, kind: fup.Kind,
					hop: cur.hop + 1, via: via,
				})
				if cur.hop+1 < a.Depth {
					queue = append(queue, node{sheet: ts, col: fup.Col, row: fup.Row, hop: cur.hop + 1})
				}
			}
			for _, cup := range constsInRect(ts, ar.Rect, maxTraceAreaCells) {
				k := cellKey{strings.ToLower(ts.Name()), cup.Col, cup.Row}
				if visited[k] {
					continue
				}
				visited[k] = true
				via := fmt.Sprintf("hop %d ← %s (input)", cur.hop+1, parentRef)
				if cup.Kind == excel.Error {
					via += " [root-cause error]"
				}
				found = append(found, tracedCell{
					sheet: ts.Name(), col: cup.Col, row: cup.Row,
					value: cup.Value, kind: cup.Kind,
					hop: cur.hop + 1, via: via,
				})
			}
		}
	}

	populateTraceResult(m, found, a.MaxResults, out)
	return nil
}

func traceDependents(ctx context.Context, wb excel.Workbook, m *analysis.Model, a *findArgs, out *findResult) error {
	match1, target, err := referenceMatcher(ctx, wb, m, a)
	if err != nil {
		return err
	}
	out.Target = target

	visited := map[cellKey]bool{}
	var frontier []tracedCell
	var all []tracedCell

	// Hop 1: direct dependents using referenceMatcher.
	for _, s := range m.Sheets {
		for i := range s.Formulas {
			fc := &s.Formulas[i]
			if via, ok := match1(s, fc, nil); ok {
				k := cellKey{strings.ToLower(s.Name()), fc.Col, fc.Row}
				if visited[k] {
					continue
				}
				visited[k] = true
				tc := tracedCell{
					sheet: s.Name(), col: fc.Col, row: fc.Row,
					formula: fc.Formula, value: fc.Value, kind: fc.Kind,
					hop: 1, via: "hop 1: " + via,
				}
				frontier = append(frontier, tc)
				all = append(all, tc)
			}
		}
	}

	// Hops 2..Depth: formulas reading any cell in the previous frontier.
	for hop := 2; hop <= a.Depth && len(frontier) > 0; hop++ {
		// Group frontier rects by sheet for fast intersection.
		bySheet := map[string][]tracedCell{}
		sheetBounds := map[string]excel.Rect{}
		for _, tc := range frontier {
			ls := strings.ToLower(tc.sheet)
			bySheet[ls] = append(bySheet[ls], tc)
			r := excel.Rect{Col1: int(tc.col), Row1: int(tc.row), Col2: int(tc.col), Row2: int(tc.row)}
			if prev, ok := sheetBounds[ls]; ok {
				sheetBounds[ls] = prev.Union(r)
			} else {
				sheetBounds[ls] = r
			}
		}

		var next []tracedCell
		for _, s := range m.Sheets {
			// Pre-filter families whose AreasOver intersects any frontier bounding box.
			famOK := map[int32]bool{}
			for i := range s.Formulas {
				fc := &s.Formulas[i]
				k := cellKey{strings.ToLower(s.Name()), fc.Col, fc.Row}
				if visited[k] {
					continue
				}
				ok, checked := famOK[fc.Pattern]
				if !checked {
					f := s.FamilyOf(fc.Pattern)
					for _, fr := range f.Rects {
						for _, ar := range m.AreasOver(s, f.Pattern, fr) {
							if b, exists := sheetBounds[strings.ToLower(ar.Sheet)]; exists {
								if _, hit := ar.Rect.Intersect(b); hit {
									ok = true
									break
								}
							}
						}
						if ok {
							break
						}
					}
					famOK[fc.Pattern] = ok
				}
				if !ok {
					continue
				}
				p := s.Patterns.Get(fc.Pattern)
				areas := m.AreasAt(s, p, int(fc.Col), int(fc.Row))
				srcRef := ""
				for _, ar := range areas {
					for _, cand := range bySheet[strings.ToLower(ar.Sheet)] {
						if ar.Rect.Contains(int(cand.col), int(cand.row)) {
							srcRef = excel.QuoteSheet(cand.sheet) + "!" + excel.CellName(int(cand.col), int(cand.row))
							break
						}
					}
					if srcRef != "" {
						break
					}
				}
				if srcRef == "" {
					continue
				}
				visited[k] = true
				tc := tracedCell{
					sheet: s.Name(), col: fc.Col, row: fc.Row,
					formula: fc.Formula, value: fc.Value, kind: fc.Kind,
					hop: hop, via: fmt.Sprintf("hop %d ← %s", hop, srcRef),
				}
				next = append(next, tc)
				all = append(all, tc)
			}
		}
		frontier = next
	}

	populateTraceResult(m, all, a.MaxResults, out)
	return nil
}

func resolveSeedAreas(ctx context.Context, wb excel.Workbook, m *analysis.Model, sheet, query string) ([]analysis.Area, string, error) {
	q := strings.TrimSpace(query)
	var name *analysis.Name
	for _, n := range m.Names.List {
		if strings.EqualFold(n.Name, q) && (name == nil || strings.EqualFold(n.Scope, sheet)) {
			name = n
		}
	}
	if name != nil {
		return name.Areas, fmt.Sprintf("defined name %s (%s)", name.Name, name.RefersTo), nil
	}
	sh, rect, err := excel.ResolveTarget(ctx, wb, sheet, q)
	if err != nil {
		return nil, "", fmt.Errorf("query %q is not a defined name or cell/range: %w", q, err)
	}
	if info, ok := m.SheetInfo(sh); ok {
		sh = info.Name
	}
	ar := analysis.Area{Sheet: sh, Rect: rect}
	return []analysis.Area{ar}, ar.String(), nil
}

func sheetMap(m *analysis.Model) map[string]*analysis.Sheet {
	out := make(map[string]*analysis.Sheet, len(m.Sheets))
	for _, s := range m.Sheets {
		out[strings.ToLower(s.Name())] = s
	}
	return out
}

func findFormulaCell(s *analysis.Sheet, col, row int32) *analysis.FormulaCell {
	idx := sort.Search(len(s.Formulas), func(i int) bool {
		return s.Formulas[i].Row > row || (s.Formulas[i].Row == row && s.Formulas[i].Col >= col)
	})
	if idx < len(s.Formulas) && s.Formulas[idx].Row == row && s.Formulas[idx].Col == col {
		return &s.Formulas[idx]
	}
	return nil
}

func formulasInRect(s *analysis.Sheet, r excel.Rect, limit int) []*analysis.FormulaCell {
	in, ok := r.Intersect(s.Read)
	if !ok {
		return nil
	}
	start := sort.Search(len(s.Formulas), func(i int) bool {
		return int(s.Formulas[i].Row) >= in.Row1
	})
	var out []*analysis.FormulaCell
	for i := start; i < len(s.Formulas); i++ {
		fc := &s.Formulas[i]
		if int(fc.Row) > in.Row2 {
			break
		}
		if int(fc.Col) >= in.Col1 && int(fc.Col) <= in.Col2 {
			out = append(out, fc)
			if len(out) >= limit {
				break
			}
		}
	}
	return out
}

func constsInRect(s *analysis.Sheet, r excel.Rect, limit int) []*analysis.ConstCell {
	in, ok := r.Intersect(s.Read)
	if !ok {
		return nil
	}
	start := sort.Search(len(s.Constants), func(i int) bool {
		return int(s.Constants[i].Row) >= in.Row1
	})
	var out []*analysis.ConstCell
	for i := start; i < len(s.Constants); i++ {
		cc := &s.Constants[i]
		if int(cc.Row) > in.Row2 {
			break
		}
		if int(cc.Col) >= in.Col1 && int(cc.Col) <= in.Col2 {
			out = append(out, cc)
			if len(out) >= limit {
				break
			}
		}
	}
	return out
}

func hasErrorPrecedent(m *analysis.Model, bySheet map[string]*analysis.Sheet, s *analysis.Sheet, fc *analysis.FormulaCell) bool {
	pat := s.Patterns.Get(fc.Pattern)
	for _, ar := range m.AreasAt(s, pat, int(fc.Col), int(fc.Row)) {
		ts := bySheet[strings.ToLower(ar.Sheet)]
		if ts == nil {
			continue
		}
		for _, fup := range formulasInRect(ts, ar.Rect, 200) {
			if fup.Kind == excel.Error {
				return true
			}
		}
		for _, cup := range constsInRect(ts, ar.Rect, 200) {
			if cup.Kind == excel.Error {
				return true
			}
		}
	}
	return false
}

func populateTraceResult(m *analysis.Model, items []tracedCell, maxResults int, out *findResult) {
	bySheet := map[string][]tracedCell{}
	for _, it := range items {
		bySheet[it.sheet] = append(bySheet[it.sheet], it)
	}
	for _, s := range m.Sheets {
		list := bySheet[s.Name()]
		if len(list) == 0 {
			continue
		}
		slices.SortFunc(list, func(a, b tracedCell) int {
			if a.hop != b.hop {
				return a.hop - b.hop
			}
			if a.row != b.row {
				return int(a.row - b.row)
			}
			return int(a.col - b.col)
		})
		fs := findSheet{Sheet: s.Name(), Matches: len(list), Sampled: s.Sampled}
		for _, it := range list {
			if it.kind == excel.Error {
				if fs.Errors == nil {
					fs.Errors = map[string]int{}
				}
				fs.Errors[it.value]++
			}
			if out.Listed < maxResults {
				fs.Cells = append(fs.Cells, findMatch{
					Cell:    excel.CellName(int(it.col), int(it.row)),
					Formula: it.formula,
					Value:   it.value,
					Via:     it.via,
				})
				out.Listed++
			} else {
				out.Truncated = true
			}
		}
		out.Total += fs.Matches
		out.Sheets = append(out.Sheets, fs)
	}
}
