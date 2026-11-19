package analysis

import (
	"cmp"
	"slices"
	"strings"

	"office-mcp/internal/excel"
)

// Model ties the scanned sheets of one workbook together: names resolved,
// references followed across sheets.
type Model struct {
	// Infos lists every sheet in tab order, read or not.
	Infos []excel.SheetInfo
	// Sheets are the sheets whose cells were read, in tab order.
	Sheets []*Sheet
	Names  *Names

	info   map[string]int // lower-case name -> index in Infos
	scan   map[string]*Sheet
	tables map[string]tableInfo // lower-case table name
}

// NewModel builds a model from sheet facts, the sheets read and the defined
// names. Names are classified against the cells read.
func NewModel(infos []excel.SheetInfo, sheets []*Sheet, names []excel.DefinedName) *Model {
	m := &Model{Infos: infos, Sheets: sheets, info: map[string]int{}, scan: map[string]*Sheet{}, tables: map[string]tableInfo{}}
	for i, in := range infos {
		m.info[strings.ToLower(in.Name)] = i
		for _, t := range in.Tables {
			if r, err := excel.ParseRect(t.Range); err == nil {
				m.tables[strings.ToLower(t.Name)] = tableInfo{Area: Area{Sheet: in.Name, Rect: r}, Columns: t.Columns}
			}
		}
	}
	for _, s := range sheets {
		m.scan[strings.ToLower(s.Name())] = s
	}
	list := make([]*Name, len(names))
	for i, dn := range names {
		list[i] = classifyName(dn, m)
	}
	m.Names = newNames(list)
	m.resolveNestedNames()
	for _, s := range sheets {
		for _, f := range s.Families() {
			for _, nr := range f.Pattern.Names {
				if n := m.Names.Lookup(nr.Name, s.Name(), nr.Sheet); n != nil && nr.Book == "" {
					n.Uses += f.Count
				}
			}
		}
	}
	return m
}

func (m *Model) sheetInfo(name string) (excel.SheetInfo, bool) {
	i, ok := m.info[strings.ToLower(name)]
	if !ok {
		return excel.SheetInfo{}, false
	}
	return m.Infos[i], true
}

func (m *Model) scanned(name string) *Sheet { return m.scan[strings.ToLower(name)] }

// Sheet returns the scanned sheet with the given name, or nil.
func (m *Model) Sheet(name string) *Sheet { return m.scanned(name) }

// SheetInfo returns the facts about a sheet by name, case-insensitively.
func (m *Model) SheetInfo(name string) (excel.SheetInfo, bool) { return m.sheetInfo(name) }

// Table returns the area of an Excel Table by name.
func (m *Model) Table(name string) (Area, bool) {
	t, ok := m.tables[strings.ToLower(name)]
	return t.Area, ok
}

// sheetsIn expands a sheet reference to the sheets it covers: one sheet, or
// for a 3-D reference (Jan:Mar) every sheet between the two in tab order.
// Unknown sheets come back as written.
func (m *Model) sheetsIn(ref string) []string {
	if i, ok := m.info[strings.ToLower(ref)]; ok {
		return []string{m.Infos[i].Name}
	}
	first, last, is3D := strings.Cut(ref, ":")
	i, ok1 := m.info[strings.ToLower(first)]
	j, ok2 := m.info[strings.ToLower(last)]
	if !is3D || !ok1 || !ok2 {
		return []string{ref}
	}
	if i > j {
		i, j = j, i
	}
	out := make([]string, 0, j-i+1)
	for k := i; k <= j; k++ {
		out = append(out, m.Infos[k].Name)
	}
	return out
}

// resolveNestedNames adds to each name the areas of the names its
// definition uses, transitively, so a formula using Nested = Total*2 depends
// on what Total refers to.
func (m *Model) resolveNestedNames() {
	direct := map[*Name][]Area{}
	for _, n := range m.Names.List {
		direct[n] = n.Areas
	}
	var walk func(n *Name, seen map[*Name]bool) []Area
	walk = func(n *Name, seen map[*Name]bool) []Area {
		var out []Area
		for _, nr := range n.uses {
			t := m.Names.Lookup(nr.Name, n.Scope, nr.Sheet)
			if t == nil || seen[t] {
				continue
			}
			seen[t] = true
			out = append(append(out, direct[t]...), walk(t, seen)...)
		}
		return out
	}
	for _, n := range m.Names.List {
		if len(n.uses) == 0 {
			continue
		}
		n.Areas = append(n.Areas, walk(n, map[*Name]bool{n: true})...)
		if n.Status == NameFormula {
			n.Detail = "a named formula, not a fixed range; it reads " + areasString(n.Areas)
		}
	}
}

// AreasOver resolves what pattern p reads when it fills block on sheet s:
// its references, the ranges of the names it uses and the tables it names.
// References into other workbooks are left out.
func (m *Model) AreasOver(s *Sheet, p *Pattern, block excel.Rect) []Area {
	var out []Area
	for _, r := range p.Refs {
		if r.Book != "" {
			continue
		}
		rect, ok := r.Over(block)
		if !ok {
			continue
		}
		if r.Sheet == "" {
			out = append(out, Area{Sheet: s.Name(), Rect: rect})
			continue
		}
		for _, sheet := range m.sheetsIn(r.Sheet) {
			out = append(out, Area{Sheet: sheet, Rect: rect})
		}
	}
	for _, nr := range p.Names {
		if nr.Book != "" {
			continue
		}
		if n := m.Names.Lookup(nr.Name, s.Name(), nr.Sheet); n != nil {
			out = append(out, n.Areas...)
		}
	}
	for _, t := range p.Tables {
		if a, ok := m.tableAreaOver(s.Name(), t, block); ok {
			out = append(out, a)
		}
	}
	return out
}

// AreasAt resolves what the formula with pattern p in cell (col, row) reads.
func (m *Model) AreasAt(s *Sheet, p *Pattern, col, row int) []Area {
	return m.AreasOver(s, p, excel.Rect{Col1: col, Row1: row, Col2: col, Row2: row})
}

// SheetEdge says sheet From reads cells of sheet To.
type SheetEdge struct {
	From, To string
	// Cells is how many formula cells on From read To.
	Cells int
	// Names are the defined names through which From reads To, if any.
	Names []string
}

// SheetEdges lists the cross-sheet dependencies among the sheets read,
// heaviest first.
func (m *Model) SheetEdges() []SheetEdge {
	type key struct{ from, to string }
	byKey := map[key]*SheetEdge{}
	var out []*SheetEdge
	add := func(from, to string, cells int, names []string) {
		if strings.EqualFold(from, to) {
			return
		}
		k := key{from, to}
		e := byKey[k]
		if e == nil {
			e = &SheetEdge{From: from, To: to}
			byKey[k] = e
			out = append(out, e)
		}
		e.Cells += cells
		for _, n := range names {
			e.Names = appendUnique(e.Names, n)
		}
	}
	for _, s := range m.Sheets {
		for _, f := range s.Families() {
			targets := map[string][]string{} // sheet -> names reaching it, if only through names
			direct := map[string]bool{}
			for _, sh := range f.Pattern.Sheets {
				for _, t := range m.sheetsIn(sh) {
					direct[t] = true
				}
			}
			for _, t := range f.Pattern.Tables {
				if a, ok := m.tableAreaOver(s.Name(), t, f.First.cellRect()); ok {
					direct[a.Sheet] = true
				}
			}
			for t := range direct {
				targets[t] = nil
			}
			for _, nr := range f.Pattern.Names {
				n := m.Names.Lookup(nr.Name, s.Name(), nr.Sheet)
				if n == nil || nr.Book != "" {
					continue
				}
				for _, a := range n.Areas {
					if !direct[a.Sheet] {
						targets[a.Sheet] = appendUnique(targets[a.Sheet], n.Name)
					}
				}
			}
			for t, names := range targets {
				add(s.Name(), t, f.Count, names)
			}
		}
	}
	edges := make([]SheetEdge, len(out))
	for i, e := range out {
		edges[i] = *e
	}
	slices.SortStableFunc(edges, func(a, b SheetEdge) int {
		return cmp.Or(b.Cells-a.Cells, strings.Compare(a.From, b.From), strings.Compare(a.To, b.To))
	})
	return edges
}

// Hub is a sheet many other sheets read.
type Hub struct {
	Sheet   string
	Readers []string
}

// Hubs lists sheets read by at least two others, most readers first.
func Hubs(edges []SheetEdge) []Hub {
	readers := map[string][]string{}
	for _, e := range edges {
		readers[e.To] = appendUnique(readers[e.To], e.From)
	}
	var out []Hub
	for s, r := range readers {
		if len(r) >= 2 {
			slices.Sort(r)
			out = append(out, Hub{Sheet: s, Readers: r})
		}
	}
	slices.SortFunc(out, func(a, b Hub) int {
		return cmp.Or(len(b.Readers)-len(a.Readers), strings.Compare(a.Sheet, b.Sheet))
	})
	return out
}

// UDFUse is one non-Excel function and where it is called.
type UDFUse struct {
	UDF
	Cells  int
	Sheets []string
}

// UDFs lists the functions Excel cannot evaluate by itself.
func (m *Model) UDFs() []UDFUse {
	byName := map[string]*UDFUse{}
	var out []*UDFUse
	for _, s := range m.Sheets {
		for _, f := range s.Families() {
			for _, u := range f.Pattern.UDFs {
				k := strings.ToLower(u.Name)
				use := byName[k]
				if use == nil {
					use = &UDFUse{UDF: u}
					byName[k] = use
					out = append(out, use)
				}
				use.Cells += f.Count
				use.Sheets = appendUnique(use.Sheets, s.Name())
			}
		}
	}
	res := make([]UDFUse, len(out))
	for i, u := range out {
		res[i] = *u
	}
	slices.SortFunc(res, func(a, b UDFUse) int { return cmp.Or(b.Cells-a.Cells, strings.Compare(a.Name, b.Name)) })
	return res
}

// UnknownNames lists identifiers used as names in formulas that are neither
// defined names nor tables: they evaluate to #NAME? in Excel.
func (m *Model) UnknownNames() map[string]int {
	out := map[string]int{}
	for _, s := range m.Sheets {
		for _, f := range s.Families() {
			for _, nr := range f.Pattern.Names {
				if nr.Book != "" {
					continue
				}
				if m.Names.Lookup(nr.Name, s.Name(), nr.Sheet) == nil {
					if _, ok := m.Table(nr.Name); !ok {
						out[nr.Name] += f.Count
					}
				}
			}
		}
	}
	return out
}

// ExternalUses counts formula cells per external workbook reference.
func (m *Model) ExternalUses() map[string]int {
	out := map[string]int{}
	for _, s := range m.Sheets {
		for _, f := range s.Families() {
			for _, b := range f.Pattern.Books {
				out[b] += f.Count
			}
		}
	}
	return out
}

// TemplateGroups returns sets of two or more sheets with the same formula
// structure (equal fingerprints), in tab order.
func (m *Model) TemplateGroups() [][]string {
	byPrint := map[string][]string{}
	var order []string
	for _, s := range m.Sheets {
		fp := s.Fingerprint()
		if fp == "" {
			continue
		}
		if _, seen := byPrint[fp]; !seen {
			order = append(order, fp)
		}
		byPrint[fp] = append(byPrint[fp], s.Name())
	}
	var out [][]string
	for _, fp := range order {
		if len(byPrint[fp]) > 1 {
			out = append(out, byPrint[fp])
		}
	}
	return out
}
