package exceltools

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"math"
	"path/filepath"
	"slices"
	"strings"
	"time"

	"office-mcp/internal/analysis"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

var inspectSections = []string{"names", "formulas", "charts", "vba", "features", "links", "tables"}

type inspectArgs struct {
	tool.Workbook
	Sheet   string   `json:"sheet,omitempty" jsonschema:"Narrow the report to one sheet, read in full"`
	Include []string `json:"include,omitempty" jsonschema:"Detail sections to add: names (each defined name with its health), formulas (formula families per sheet; reads sheets in full), charts (series ranges), vba (module source), features (merges, comments, validation, conditional formats, pictures, panes, protection), links (external workbooks), tables (tables and pivots)"`
	tool.Format
}

func (a *inspectArgs) Normalize() error {
	for _, s := range a.Include {
		if err := tool.OneOf("include", s, inspectSections...); err != nil {
			return err
		}
	}
	return tool.First(a.ResolvePath(), a.Format.Check())
}

func (a *inspectArgs) has(section string) bool { return slices.Contains(a.Include, section) }

var inspectSpec = tool.Spec[inspectArgs]{
	Name:   "excel_inspect",
	Title:  "Inspect a workbook",
	Effect: tool.Reads,
	Description: `Map a workbook before reading it: every sheet (hidden and very hidden included) with its used range, role (input/config, calc engine, raw data, results/summary, chart), formula and constant counts; sheets built from one template; which sheets read which; add-in functions; defined-name health; charts, VBA modules and external links; and the next calls worth making, with their arguments filled in.

Big sheets are sampled from the top for this map (the report says which); include=formulas or sheet=<name> reads them in full.

include adds detail: names, formulas (formula families: cells filled from one formula collapse to one entry, in R1C1 with a representative cell), charts, vba, features, links, tables. Start here on any unfamiliar workbook; to port it to R or Python follow with excel_export to=model.`,
	Run: runInspect,
}

func runInspect(ctx context.Context, env *tool.Env, a *inspectArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadWorkbook(ctx, a.Path, store.Saved, func(wb excel.Workbook) error {
		plan := readPlan{sample: !a.has("formulas")}
		if a.Sheet != "" {
			plan = readPlan{sheets: []string{a.Sheet}}
		}
		start := time.Now()
		snap, err := takeSnapshot(ctx, wb, plan)
		if err != nil {
			return err
		}
		rep := buildReport(ctx, snap, a)
		rep.Seconds = math.Round(time.Since(start).Seconds()*1000) / 1000
		if a.JSON() {
			res = tool.JSON(rep)
		} else {
			res = renderReport(rep, a)
		}
		return nil
	})
	return res, err
}

// --- Report model (also the JSON output) ---------------------------------

type inspectReport struct {
	File           string         `json:"file"`
	Backend        string         `json:"backend"`
	Seconds        float64        `json:"seconds"`
	SheetCount     int            `json:"sheetCount"`
	Sheets         []sheetRow     `json:"sheets"`
	TemplateGroups [][]string     `json:"templateGroups,omitempty"`
	Dependencies   []edgeRow      `json:"dependencies,omitempty"`
	Hubs           []hubRow       `json:"hubs,omitempty"`
	AddIns         []udfRow       `json:"addInFunctions,omitempty"`
	UnknownNames   map[string]int `json:"unknownNames,omitempty"`
	Names          namesSection   `json:"names"`
	Charts         chartsSection  `json:"charts"`
	VBA            vbaSection     `json:"vba"`
	Links          linksSection   `json:"externalLinks"`
	Formulas       []sheetFormula `json:"formulas,omitempty"`
	Features       []sheetFeature `json:"features,omitempty"`
	Tables         []tableRow     `json:"tables,omitempty"`
	Notes          []string       `json:"notes,omitempty"`
	NextSteps      []string       `json:"nextSteps"`
}

type sheetRow struct {
	Index      int      `json:"index"`
	Name       string   `json:"name"`
	UsedRange  string   `json:"usedRange"`
	Visibility string   `json:"visibility"`
	ChartSheet bool     `json:"chartSheet,omitempty"`
	Role       string   `json:"role"`
	Formulas   int      `json:"formulas"`
	Constants  int      `json:"constants"`
	Errors     int      `json:"errorCells,omitempty"`
	Families   int      `json:"families"`
	Read       string   `json:"read,omitempty"` // rows read when sampled
	Reads      []string `json:"reads,omitempty"`
	ReadBy     []string `json:"readBy,omitempty"`
	Tables     int      `json:"tables,omitempty"`
	Pivots     int      `json:"pivots,omitempty"`
	Charts     int      `json:"charts,omitempty"`
	Error      string   `json:"error,omitempty"`
}

type edgeRow struct {
	From  string   `json:"from"`
	To    string   `json:"to"`
	Cells int      `json:"cells"`
	Names []string `json:"viaNames,omitempty"`
}

type hubRow struct {
	Sheet   string   `json:"sheet"`
	Readers []string `json:"readers"`
}

type udfRow struct {
	Name   string   `json:"name"`
	Source string   `json:"source"`
	Cells  int      `json:"cells"`
	Sheets []string `json:"sheets"`
}

type namesSection struct {
	Count  int            `json:"count"`
	Health map[string]int `json:"health"`
	List   []nameRow      `json:"list,omitempty"`
}

type nameRow struct {
	Name     string `json:"name"`
	Scope    string `json:"scope,omitempty"`
	RefersTo string `json:"refersTo"`
	Status   string `json:"status"`
	Detail   string `json:"detail,omitempty"`
	Uses     int    `json:"uses"`
	Hidden   bool   `json:"hidden,omitempty"`
	Builtin  bool   `json:"builtin,omitempty"`
	Checked  bool   `json:"dataChecked"`
}

type chartsSection struct {
	Count       int        `json:"count"`
	Unavailable string     `json:"unavailable,omitempty"`
	List        []chartRow `json:"list,omitempty"`
}

type chartRow struct {
	Sheet  string      `json:"sheet"`
	Index  int         `json:"index"`
	Title  string      `json:"title,omitempty"`
	Type   string      `json:"type,omitempty"`
	Series []seriesRow `json:"series"`
}

type seriesRow struct {
	Name       string `json:"name,omitempty"`
	Values     string `json:"values,omitempty"`
	Categories string `json:"categories,omitempty"`
}

type vbaSection struct {
	Modules     int         `json:"modules"`
	WithCode    int         `json:"modulesWithCode"`
	Lines       int         `json:"lines"`
	Unavailable string      `json:"unavailable,omitempty"`
	List        []vbaModule `json:"list,omitempty"`
}

type vbaModule struct {
	Name   string `json:"name"`
	Lines  int    `json:"lines"`
	Source string `json:"source,omitempty"`
}

type linksSection struct {
	Count       int       `json:"count"`
	Unavailable string    `json:"unavailable,omitempty"`
	List        []linkRow `json:"list,omitempty"`
}

type linkRow struct {
	Index  int      `json:"index"`
	Target string   `json:"target"`
	Sheets []string `json:"sheets,omitempty"`
	Cells  int      `json:"formulaCells"`
	Names  []string `json:"names,omitempty"`
}

type sheetFormula struct {
	Sheet    string      `json:"sheet"`
	Sampled  bool        `json:"sampled,omitempty"`
	Formulas int         `json:"formulas"`
	Families []familyRow `json:"families"`
}

type familyRow struct {
	ID         int      `json:"id"`
	Cells      int      `json:"cells"`
	Ranges     []string `json:"ranges"`
	R1C1       string   `json:"r1c1"`
	Example    string   `json:"example"` // "B3: =B2*(1+rate)"
	Functions  []string `json:"functions,omitempty"`
	AddIns     []string `json:"addInFunctions,omitempty"`
	Sheets     []string `json:"reads,omitempty"`
	Names      []string `json:"names,omitempty"`
	ErrorCells int      `json:"errorCells,omitempty"`
	Advice     []string `json:"advice,omitempty"`
}

type sheetFeature struct {
	Sheet string `json:"sheet"`
	*excel.SheetFeatures
	Error string `json:"error,omitempty"`
}

type tableRow struct {
	Sheet   string   `json:"sheet"`
	Kind    string   `json:"kind"` // table or pivot
	Name    string   `json:"name"`
	Range   string   `json:"range"`
	Columns []string `json:"columns,omitempty"`
	Source  string   `json:"source,omitempty"`
}

// --- Building the report ---------------------------------------------------

func buildReport(ctx context.Context, snap *snapshot, a *inspectArgs) *inspectReport {
	m := snap.model
	rep := &inspectReport{File: snap.wb.Path(), Backend: snap.wb.Backend(), SheetCount: len(m.Infos)}
	narrowed := a.Sheet != ""

	charts, chartErr := readCharts(ctx, snap.wb)
	rep.Charts = chartsSection{Count: len(charts), Unavailable: errText(chartErr)}
	chartsOn := map[string]int{}
	for _, c := range charts {
		chartsOn[c.Sheet]++
	}

	edges := m.SheetEdges()
	reads, readBy := map[string][]string{}, map[string][]string{}
	for _, e := range edges {
		reads[e.From] = append(reads[e.From], e.To)
		readBy[e.To] = append(readBy[e.To], e.From)
		rep.Dependencies = append(rep.Dependencies, edgeRow{e.From, e.To, e.Cells, e.Names})
	}
	for _, h := range analysis.Hubs(edges) {
		rep.Hubs = append(rep.Hubs, hubRow{h.Sheet, h.Readers})
	}

	for _, in := range m.Infos {
		if narrowed && !strings.EqualFold(in.Name, a.Sheet) {
			continue
		}
		row := sheetRow{Index: in.Index, Name: in.Name, UsedRange: in.UsedRange.String(), Visibility: in.Visibility.String(),
			ChartSheet: in.IsChart, Tables: len(in.Tables), Pivots: len(in.PivotTables), Charts: chartsOn[in.Name],
			Reads: reads[in.Name], ReadBy: readBy[in.Name]}
		facts := analysis.RoleFacts{IsChart: in.IsChart, Charts: row.Charts, Reads: len(row.Reads), ReadBy: len(row.ReadBy)}
		if narrowed {
			facts.ReadBy = -1
		}
		if s := m.Sheet(in.Name); s != nil && !in.IsChart {
			row.Formulas, row.Constants, row.Errors, row.Families = len(s.Formulas), len(s.Constants), s.ErrorCells(), len(s.Families())
			if s.Sampled {
				row.Read = fmt.Sprintf("rows %d-%d of %d-%d", s.Read.Row1, s.Read.Row2, in.UsedRange.Row1, in.UsedRange.Row2)
			}
			if s.Err != nil {
				row.Error = s.Err.Error()
			}
			facts.Formulas, facts.Constants, facts.TextOnly, facts.Unreadable = row.Formulas, row.Constants, s.TextOnly(), s.Err != nil
		}
		row.Role = string(analysis.ClassifyRole(facts))
		rep.Sheets = append(rep.Sheets, row)
	}
	rep.TemplateGroups = m.TemplateGroups()
	for _, u := range m.UDFs() {
		rep.AddIns = append(rep.AddIns, udfRow{u.Name, u.Source, u.Cells, u.Sheets})
	}
	if unk := m.UnknownNames(); len(unk) > 0 {
		rep.UnknownNames = unk
	}

	rep.Names = namesSection{Count: len(m.Names.List), Health: map[string]int{}}
	for st, n := range m.Names.Counts() {
		rep.Names.Health[string(st)] = n
	}
	if a.has("names") {
		for _, n := range m.Names.Sorted() {
			if narrowed && !nameTouches(n, a.Sheet) {
				continue
			}
			rep.Names.List = append(rep.Names.List, nameRow{Name: n.Name, Scope: n.Scope, RefersTo: n.RefersTo, Status: string(n.Status),
				Detail: n.Detail, Uses: n.Uses, Hidden: n.Hidden, Builtin: n.Builtin, Checked: n.Checked})
		}
	}
	if a.has("charts") {
		for _, c := range charts {
			if narrowed && !strings.EqualFold(c.Sheet, a.Sheet) {
				continue
			}
			cr := chartRow{Sheet: c.Sheet, Index: c.Index, Title: c.Title, Type: c.Type}
			for _, s := range c.Series {
				cr.Series = append(cr.Series, seriesRow{Name: firstOf(s.Name, s.NameRef), Values: s.ValuesRef, Categories: firstOf(s.CategoriesRef, s.XValuesRef)})
			}
			rep.Charts.List = append(rep.Charts.List, cr)
		}
	}
	rep.VBA = readVBA(ctx, snap.wb, a.has("vba"))
	rep.Links = readLinks(ctx, snap.wb, m)
	if !a.has("links") {
		rep.Links.List = nil
	}
	if a.has("formulas") {
		for _, s := range m.Sheets {
			if len(s.Formulas) > 0 {
				rep.Formulas = append(rep.Formulas, formulaSection(s))
			}
		}
	}
	if a.has("features") {
		rep.Features = readFeatures(ctx, snap.wb, m, a.Sheet)
	}
	if a.has("tables") {
		rep.Tables = tableRows(m.Infos, a.Sheet)
	}
	rep.Notes = reportNotes(snap, narrowed)
	rep.NextSteps = nextSteps(rep, snap, a)
	return rep
}

func nameTouches(n *analysis.Name, sheet string) bool {
	if strings.EqualFold(n.Scope, sheet) {
		return true
	}
	for _, ar := range n.Areas {
		if strings.EqualFold(ar.Sheet, sheet) {
			return true
		}
	}
	return false
}

func formulaSection(s *analysis.Sheet) sheetFormula {
	out := sheetFormula{Sheet: s.Name(), Sampled: s.Sampled, Formulas: len(s.Formulas)}
	for _, f := range s.Families() {
		out.Families = append(out.Families, familyOf(f))
	}
	return out
}

func familyOf(f *analysis.Family) familyRow {
	p := f.Pattern
	row := familyRow{ID: f.ID, Cells: f.Count, R1C1: p.Key, ErrorCells: f.Errors,
		Example:   excel.CellName(int(f.First.Col), int(f.First.Row)) + ": " + f.First.Formula,
		Functions: p.Functions, Sheets: p.Sheets, Advice: analysis.Advisories(p)}
	for i, r := range f.Rects {
		if i == 8 {
			row.Ranges = append(row.Ranges, fmt.Sprintf("+%d more", len(f.Rects)-i))
			break
		}
		row.Ranges = append(row.Ranges, r.String())
	}
	for _, u := range p.UDFs {
		row.AddIns = append(row.AddIns, u.Name)
	}
	for _, n := range p.Names {
		row.Names = appendUniqueString(row.Names, n.Name)
	}
	return row
}

func readCharts(ctx context.Context, wb excel.Workbook) ([]excel.Chart, error) {
	cr, ok := wb.(excel.ChartReader)
	if !ok {
		return nil, fmt.Errorf("the %s backend cannot list charts: %w", wb.Backend(), excel.ErrUnsupported)
	}
	return memo(wb, "exceltools.charts", func() ([]excel.Chart, error) { return cr.Charts(ctx) })
}

// memo caches a workbook-wide read on the open workbook when it can.
func memo[T any](wb excel.Workbook, key string, read func() (T, error)) (T, error) {
	m, ok := wb.(excel.Memoizer)
	if !ok {
		return read()
	}
	v, err := m.Memo(key, func() (any, error) { return read() })
	if err != nil {
		var zero T
		return zero, err
	}
	return v.(T), nil
}

// hasCode reports whether a VBA module holds anything beyond its attribute
// header: Excel creates an empty document module for every sheet.
func hasCode(src string) bool {
	for _, line := range strings.Split(src, "\n") {
		line = strings.TrimSpace(line)
		if line != "" && !strings.HasPrefix(line, "Attribute VB_") && !strings.EqualFold(line, "Option Explicit") {
			return true
		}
	}
	return false
}

func readVBA(ctx context.Context, wb excel.Workbook, withSource bool) vbaSection {
	vr, ok := wb.(excel.VBAReader)
	if !ok {
		return vbaSection{Unavailable: "the " + wb.Backend() + " backend cannot read VBA"}
	}
	mods, err := vr.VBA(ctx)
	if errors.Is(err, ooxml.ErrNoVBA) {
		return vbaSection{}
	}
	if err != nil {
		return vbaSection{Unavailable: err.Error()}
	}
	out := vbaSection{Modules: len(mods)}
	names := make([]string, 0, len(mods))
	for n := range mods {
		names = append(names, n)
	}
	slices.Sort(names)
	for _, n := range names {
		src := mods[n]
		if !hasCode(src) {
			continue
		}
		lines := strings.Count(src, "\n") + 1
		out.WithCode++
		out.Lines += lines
		mod := vbaModule{Name: n, Lines: lines}
		if withSource {
			mod.Source = src
		}
		out.List = append(out.List, mod)
	}
	return out
}

func readLinks(ctx context.Context, wb excel.Workbook, m *analysis.Model) linksSection {
	mr, ok := wb.(excel.MetadataReader)
	if !ok {
		return linksSection{Unavailable: "the " + wb.Backend() + " backend cannot list external links"}
	}
	md, err := memo(wb, "exceltools.metadata", func() (*excel.WorkbookMetadata, error) { return mr.Metadata(ctx) })
	if err != nil {
		return linksSection{Unavailable: err.Error()}
	}
	uses := m.ExternalUses()
	out := linksSection{Count: len(md.ExternalLinks)}
	for _, l := range md.ExternalLinks {
		row := linkRow{Index: l.Index, Target: l.Target, Sheets: l.SheetNames, Cells: uses[fmt.Sprint(l.Index)]}
		for _, n := range m.Names.List {
			if n.Status == analysis.NameExternal && strings.Contains(n.RefersTo, fmt.Sprintf("[%d]", l.Index)) {
				row.Names = append(row.Names, n.Name)
			}
		}
		out.List = append(out.List, row)
	}
	return out
}

func readFeatures(ctx context.Context, wb excel.Workbook, m *analysis.Model, only string) []sheetFeature {
	var out []sheetFeature
	for _, in := range m.Infos {
		if in.IsChart || (only != "" && !strings.EqualFold(in.Name, only)) {
			continue
		}
		sf := sheetFeature{Sheet: in.Name}
		sh, err := wb.Sheet(ctx, in.Name)
		if err == nil {
			if fr, ok := sh.(excel.FeatureReader); ok {
				sf.SheetFeatures, err = fr.Features(ctx)
			} else {
				err = fmt.Errorf("the %s backend cannot read sheet features: %w", wb.Backend(), excel.ErrUnsupported)
			}
		}
		sf.Error = errText(err)
		out = append(out, sf)
	}
	return out
}

func tableRows(infos []excel.SheetInfo, only string) []tableRow {
	var out []tableRow
	for _, in := range infos {
		if only != "" && !strings.EqualFold(in.Name, only) {
			continue
		}
		for _, t := range in.Tables {
			out = append(out, tableRow{Sheet: in.Name, Kind: "table", Name: t.Name, Range: t.Range, Columns: t.Columns})
		}
		for _, p := range in.PivotTables {
			out = append(out, tableRow{Sheet: in.Name, Kind: "pivot", Name: p.Name, Range: p.Range, Columns: p.RowFields, Source: p.SourceRange})
		}
	}
	return out
}

func reportNotes(snap *snapshot, narrowed bool) []string {
	var notes []string
	if s := snap.sampled(); len(s) > 0 {
		names := make([]string, len(s))
		for i, sh := range s {
			names[i] = sh.Name()
		}
		notes = append(notes, fmt.Sprintf("Sampled from the top for speed: %s. Counts, families and dependencies of these sheets cover the rows read; formulas that start further down are missed. include=[\"formulas\"] or sheet=<name> reads them in full.", strings.Join(names, ", ")))
	}
	if narrowed {
		notes = append(notes, "Narrowed to one sheet: which other sheets read it was not worked out (inspect without sheet for that).")
	}
	return notes
}

// --- Next steps --------------------------------------------------------------

func nextSteps(rep *inspectReport, snap *snapshot, a *inspectArgs) []string {
	path := snap.wb.Path()
	call := func(tool string, args map[string]any) string {
		args["path"] = path
		b, _ := json.Marshal(args)
		return tool + " " + string(b)
	}
	var steps []string
	add := func(why, c string) { steps = append(steps, c+" — "+why) }

	if rep.VBA.WithCode > 0 && !a.has("vba") {
		add(fmt.Sprintf("read the %d VBA modules with code; logic may live there rather than in formulas", rep.VBA.WithCode),
			call("excel_inspect", map[string]any{"include": []string{"vba"}}))
	}
	byRole := map[string][]sheetRow{}
	for _, s := range rep.Sheets {
		byRole[s.Role] = append(byRole[s.Role], s)
	}
	skip := map[string]bool{} // later members of template groups
	for _, g := range rep.TemplateGroups {
		for _, n := range g[1:] {
			skip[n] = true
		}
	}
	calc := slices.Clone(byRole[string(analysis.RoleCalc)])
	slices.SortFunc(calc, func(x, y sheetRow) int { return y.Formulas - x.Formulas })
	shown := 0
	for _, s := range calc {
		if skip[s.Name] || shown == 3 || (a.Sheet != "" && a.has("formulas")) {
			continue
		}
		shown++
		why := "formula families of a calc engine"
		for _, g := range rep.TemplateGroups {
			if g[0] == s.Name {
				why += fmt.Sprintf(" (same structure as %s: read one, know all)", strings.Join(g[1:], ", "))
			}
		}
		add(why, call("excel_inspect", map[string]any{"sheet": s.Name, "include": []string{"formulas"}}))
	}
	udfSheets := map[string]bool{}
	for _, u := range rep.AddIns {
		for _, s := range u.Sheets {
			udfSheets[s] = true
		}
	}
	for _, role := range []analysis.Role{analysis.RoleInput, analysis.RoleResults} {
		n := 0
		for _, s := range byRole[string(role)] {
			if n == 2 || skip[s.Name] {
				continue
			}
			n++
			args := map[string]any{"sheet": s.Name}
			if r, err := excel.ParseRect(s.UsedRange); err == nil && r.Rows() > 40 {
				r.Row2 = r.Row1 + 39
				args["range"] = r.String()
			}
			why := "read the " + string(role) + " values"
			if udfSheets[s.Name] {
				args["source"] = "saved"
				why += "; add-in results are kept in the saved values"
			}
			add(why, call("excel_read", args))
		}
	}
	errs := 0
	for _, s := range rep.Sheets {
		errs += s.Errors
	}
	if errs > 0 {
		add(fmt.Sprintf("%d cells hold error values; see where", errs), call("excel_find", map[string]any{"what": "errors"}))
	}
	problems := rep.Names.Health[string(analysis.NameBroken)] + rep.Names.Health[string(analysis.NameMissingSheet)] + rep.Names.Health[string(analysis.NameNoData)]
	if problems > 0 && !a.has("names") {
		add(countOr(problems, "defined name is", "defined names are", "")+" broken or empty", call("excel_inspect", map[string]any{"include": []string{"names"}}))
	}
	if len(rep.Hubs) > 0 {
		add("cells that read the most-read sheet", call("excel_find", map[string]any{"what": "references", "query": rep.Hubs[0].Sheet}))
	}
	base := strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	add("porting spec for R or Python: inputs, formula families in dependency order, outputs",
		call("excel_export", map[string]any{"to": "model", "out": filepath.Join(filepath.Dir(path), base+"_export")}))
	return steps
}

// --- Markdown ------------------------------------------------------------

func renderReport(rep *inspectReport, a *inspectArgs) *tool.Result {
	r := tool.New()
	hidden := 0
	for _, s := range rep.Sheets {
		if s.Visibility != "visible" {
			hidden++
		}
	}
	r.Heading(2, "%s", filepath.Base(rep.File))
	summary := fmt.Sprintf("%d sheets", len(rep.Sheets))
	if a.Sheet != "" {
		summary = fmt.Sprintf("1 of %d sheets", rep.SheetCount)
	}
	if hidden > 0 {
		summary += fmt.Sprintf(" (%d hidden)", hidden)
	}
	summary += fmt.Sprintf(" · %d defined names", rep.Names.Count)
	if rep.Names.Count > 0 {
		summary += " (" + healthString(rep.Names.Health) + ")"
	}
	summary += fmt.Sprintf(" · %s · %s · %s · backend %s · %.2f s",
		countOr(rep.Charts.Count, "chart", "charts", rep.Charts.Unavailable),
		countOr(rep.VBA.WithCode, "VBA module with code", "VBA modules with code", rep.VBA.Unavailable),
		countOr(rep.Links.Count, "external link", "external links", rep.Links.Unavailable), rep.Backend, rep.Seconds)
	r.Linef("%s", summary)

	r.Heading(3, "Sheets")
	rows := make([][]string, 0, len(rep.Sheets))
	for _, s := range rep.Sheets {
		vis := s.Visibility
		if vis == "veryHidden" {
			vis = "**veryHidden**"
		}
		if s.ChartSheet {
			vis += ", chart sheet"
		}
		cells := fmt.Sprintf("%d / %d", s.Formulas, s.Constants)
		if s.Read != "" {
			cells += " (" + s.Read + ")"
		}
		extra := []string{}
		for _, c := range []struct {
			n         int
			one, many string
		}{{s.Tables, "table", "tables"}, {s.Pivots, "pivot", "pivots"}, {s.Charts, "chart", "charts"}, {s.Errors, "error cell", "error cells"}} {
			if c.n > 0 {
				extra = append(extra, countOr(c.n, c.one, c.many, ""))
			}
		}
		if s.Error != "" {
			extra = append(extra, "unreadable: "+s.Error)
		}
		rows = append(rows, []string{fmt.Sprint(s.Index), s.Name, s.UsedRange, vis, s.Role, cells, fmt.Sprint(s.Families),
			strings.Join(s.Reads, ", "), strings.Join(extra, "; ")})
	}
	r.Table([]string{"#", "Sheet", "Used range", "Visibility", "Role", "Formulas / constants", "Families", "Reads from", "Other"}, rows)

	if len(rep.TemplateGroups) > 0 {
		r.Heading(3, "Sheets built from one template")
		for _, g := range rep.TemplateGroups {
			r.Bullet("%s: same formula structure; read one, know all", strings.Join(g, ", "))
		}
	}
	if len(rep.Dependencies) > 0 {
		r.Heading(3, "Cross-sheet dependencies")
		var lines []string
		for i, e := range rep.Dependencies {
			if i == 25 {
				lines = append(lines, fmt.Sprintf("… %d more", len(rep.Dependencies)-i))
				break
			}
			via := ""
			if len(e.Names) > 0 {
				via = " via " + strings.Join(e.Names, ", ")
			}
			lines = append(lines, fmt.Sprintf("%s → %s (%d formula cells%s)", e.From, e.To, e.Cells, via))
		}
		for _, l := range lines {
			r.Bullet("%s", l)
		}
		for _, h := range rep.Hubs {
			r.Linef("Hub: **%s** is read by %d sheets (%s).", h.Sheet, len(h.Readers), strings.Join(h.Readers, ", "))
		}
	}
	if len(rep.AddIns) > 0 {
		r.Heading(3, "Add-in and VBA functions")
		for _, u := range rep.AddIns {
			r.Bullet("%s (%s): %s on %s", u.Name, u.Source, countOr(u.Cells, "cell", "cells", ""), strings.Join(u.Sheets, ", "))
		}
		r.Note("Excel cannot evaluate these without the add-in: cells show #NAME? and everything downstream fails. Read their last saved results with excel_read source=saved (the default), and re-implement them when porting.")
	}
	if len(rep.UnknownNames) > 0 {
		var parts []string
		for n, c := range rep.UnknownNames {
			parts = append(parts, fmt.Sprintf("%s (%d cells)", n, c))
		}
		slices.Sort(parts)
		r.Note("Names used in formulas but not defined (they evaluate to #NAME?): %s", strings.Join(parts, ", "))
	}
	if rep.Links.Count > 0 && rep.Links.List == nil {
		r.Linef("")
		r.Linef("External links: %d (include links for targets and uses).", rep.Links.Count)
	}

	renderNames(r, rep.Names.List)
	renderFormulas(r, rep.Formulas)
	renderCharts(r, rep.Charts.List)
	renderVBA(r, rep.VBA.List)
	renderLinks(r, rep.Links.List)
	renderFeatures(r, rep.Features)
	renderTables(r, rep.Tables, a.has("tables"))

	for _, n := range rep.Notes {
		r.Note("%s", n)
	}
	r.Heading(3, "Next steps")
	for _, s := range rep.NextSteps {
		r.Bullet("%s", s)
	}
	return r
}

func renderNames(r *tool.Result, names []nameRow) {
	if names == nil {
		return
	}
	r.Heading(3, "Defined names")
	rows := make([][]string, 0, len(names))
	for _, n := range names {
		flags := []string{}
		if n.Hidden {
			flags = append(flags, "hidden")
		}
		if n.Builtin {
			flags = append(flags, "built-in")
		}
		status := n.Status
		if len(flags) > 0 {
			status += " (" + strings.Join(flags, ", ") + ")"
		}
		rows = append(rows, []string{n.Name, firstOf(n.Scope, "workbook"), n.RefersTo, status, fmt.Sprint(n.Uses), n.Detail})
	}
	r.Table([]string{"Name", "Scope", "Refers to", "Status", "Used by (cells)", "Detail"}, rows)
}

func renderFormulas(r *tool.Result, sheets []sheetFormula) {
	const maxFamilies = 30
	for _, s := range sheets {
		title := fmt.Sprintf("Formula families: %s (%d formulas, %d families)", s.Sheet, s.Formulas, len(s.Families))
		if s.Sampled {
			title += " — sampled"
		}
		r.Heading(3, "%s", title)
		rows := [][]string{}
		for i, f := range s.Families {
			if i == maxFamilies {
				r.Linef("%d smaller families not shown; excel_export to=model lists them all.", len(s.Families)-i)
				break
			}
			uses := strings.Join(f.Functions, ", ")
			if len(f.AddIns) > 0 {
				uses += " ⚠ add-in: " + strings.Join(f.AddIns, ", ")
			}
			reads := strings.Join(append(slices.Clone(f.Sheets), f.Names...), ", ")
			rows = append(rows, []string{fmt.Sprint(f.ID), fmt.Sprint(f.Cells), strings.Join(f.Ranges, ", "), "`" + f.Example + "`", uses, reads})
		}
		r.Table([]string{"#", "Cells", "Ranges", "Example", "Functions", "Reads sheets / names"}, rows)
		r.Linef("")
		for i, f := range s.Families {
			if i == maxFamilies {
				break
			}
			for _, adv := range f.Advice {
				r.Bullet("#%d: %s", f.ID, adv)
			}
		}
	}
}

func renderCharts(r *tool.Result, charts []chartRow) {
	if charts == nil {
		return
	}
	r.Heading(3, "Charts")
	for _, c := range charts {
		r.Bullet("%s #%d %q (%s)", c.Sheet, c.Index, c.Title, c.Type)
		for _, s := range c.Series {
			r.Linef("  - %s: values %s, categories %s", firstOf(s.Name, "(unnamed)"), s.Values, firstOf(s.Categories, "none"))
		}
	}
}

func renderVBA(r *tool.Result, mods []vbaModule) {
	for _, m := range mods {
		if m.Source == "" {
			continue
		}
		r.Heading(3, "VBA: %s (%d lines)", m.Name, m.Lines)
		r.Block("vba", m.Source)
	}
}

func renderLinks(r *tool.Result, links []linkRow) {
	if links == nil {
		return
	}
	r.Heading(3, "External links")
	rows := [][]string{}
	for _, l := range links {
		rows = append(rows, []string{fmt.Sprintf("[%d]", l.Index), l.Target, strings.Join(l.Sheets, ", "), fmt.Sprint(l.Cells), strings.Join(l.Names, ", ")})
	}
	r.Table([]string{"Index", "Target", "Sheets", "Formula cells", "Names"}, rows)
}

func renderFeatures(r *tool.Result, feats []sheetFeature) {
	for _, f := range feats {
		r.Heading(3, "Features: %s", f.Sheet)
		if f.Error != "" {
			r.Linef("Not available: %s", f.Error)
			continue
		}
		sf := f.SheetFeatures
		if fp := sf.FreezePanes; fp != nil {
			r.Bullet("Frozen panes: %d rows, %d columns (first scrolling cell %s)", fp.FrozenRows, fp.FrozenCols, fp.TopLeftCell)
		}
		if sf.Protection.Protected {
			r.Bullet("Protected (password: %v)", sf.Protection.PasswordProtected)
		}
		listed := func(what string, n int, item func(i int) string) {
			if n == 0 {
				return
			}
			r.Bullet("%s: %d", what, n)
			for i := 0; i < n && i < 20; i++ {
				r.Linef("  - %s", item(i))
			}
			if n > 20 {
				r.Linef("  - … %d more (format=json lists all)", n-20)
			}
		}
		listed("Merged cells", len(sf.MergedCells), func(i int) string { return sf.MergedCells[i].Range + " " + quoteIf(sf.MergedCells[i].Value) })
		listed("Comments", len(sf.Comments), func(i int) string {
			c := sf.Comments[i]
			return fmt.Sprintf("%s (%s): %s", c.Cell, firstOf(c.Author, "unknown"), c.Text)
		})
		listed("Hyperlinks", len(sf.Hyperlinks), func(i int) string {
			h := sf.Hyperlinks[i]
			return h.Cell + " → " + firstOf(h.Address, h.SubAddress)
		})
		listed("Data validation", len(sf.DataValidations), func(i int) string {
			v := sf.DataValidations[i]
			return strings.TrimSpace(fmt.Sprintf("%s %s %s %s %s", v.Range, v.Type, v.Operator, v.Formula1, v.Formula2))
		})
		listed("Conditional formats", len(sf.ConditionalFormats), func(i int) string {
			c := sf.ConditionalFormats[i]
			return strings.TrimSpace(fmt.Sprintf("%s %s %s %s", c.Range, c.Type, c.Operator, c.Formula))
		})
		listed("Pictures", len(sf.Pictures), func(i int) string {
			p := sf.Pictures[i]
			return strings.TrimSpace(fmt.Sprintf("%s at %s %s %s", p.Name, p.AnchorCell, p.Extension, p.AltText))
		})
		if len(sf.Unsupported) > 0 {
			r.Bullet("Not checked (an empty list above means unknown): %s", strings.Join(sf.Unsupported, ", "))
		}
		if len(sf.Truncated) > 0 {
			r.Bullet("Truncated: %s", strings.Join(sf.Truncated, ", "))
		}
	}
}

func renderTables(r *tool.Result, tables []tableRow, asked bool) {
	if !asked {
		return
	}
	r.Heading(3, "Tables and pivots")
	if len(tables) == 0 {
		r.Linef("None.")
		return
	}
	rows := [][]string{}
	for _, t := range tables {
		rows = append(rows, []string{t.Sheet, t.Kind, t.Name, t.Range, strings.Join(t.Columns, ", "), t.Source})
	}
	r.Table([]string{"Sheet", "Kind", "Name", "Range", "Columns / row fields", "Source"}, rows)
}

func healthString(h map[string]int) string {
	var parts []string
	for _, s := range analysis.NameStatuses {
		if h[string(s)] > 0 {
			parts = append(parts, fmt.Sprintf("%s %d", s, h[string(s)]))
		}
	}
	return strings.Join(parts, " · ")
}

func countOr(n int, one, many, unavailable string) string {
	if unavailable != "" {
		return many + " unavailable (" + unavailable + ")"
	}
	if n == 1 {
		return "1 " + one
	}
	return fmt.Sprintf("%d %s", n, many)
}

func errText(err error) string {
	if err == nil {
		return ""
	}
	return err.Error()
}

func firstOf(vals ...string) string {
	for _, v := range vals {
		if v != "" {
			return v
		}
	}
	return ""
}

func quoteIf(s string) string {
	if s == "" {
		return ""
	}
	return fmt.Sprintf("%q", s)
}

func appendUniqueString(s []string, v string) []string {
	if slices.Contains(s, v) {
		return s
	}
	return append(s, v)
}
