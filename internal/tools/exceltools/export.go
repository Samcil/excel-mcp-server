package exceltools

import (
	"bytes"
	"context"
	"encoding/csv"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"time"

	"office-mcp/internal/analysis"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

type exportArgs struct {
	tool.Workbook
	To        string `json:"to,omitempty" jsonschema:"Required. csv: one sheet or range of saved values; model: a JSON porting spec of the whole workbook; vba: each VBA module as a .bas or .cls file,enum=csv,enum=model,enum=vba"`
	Sheet     string `json:"sheet,omitempty" jsonschema:"For csv: the sheet to export (or give a sheet-qualified range or a defined name as range)"`
	Range     string `json:"range,omitempty" jsonschema:"For csv: an A1 range, sheet-qualified range or defined name. Default: the sheet's used range"`
	Out       string `json:"out,omitempty" jsonschema:"Absolute path of the folder to write into, or of a file ending .csv (to=csv) or .json (to=model). Default: a folder named <workbook>_export beside the workbook"`
	Overwrite bool   `json:"overwrite,omitempty" jsonschema:"Replace files that already exist. Default false: an existing file is an error"`
}

func (a *exportArgs) Normalize() error {
	if a.To == "" {
		return errors.New("to is required: csv, model or vba")
	}
	if a.Out != "" && !filepath.IsAbs(a.Out) {
		return fmt.Errorf("out must be an absolute path (a folder, or a file ending .csv or .json), not %q", a.Out)
	}
	return tool.First(a.ResolvePath(), tool.OneOf("to", a.To, "csv", "model", "vba"))
}

var exportSpec = tool.Spec[exportArgs]{
	Name:   "excel_export",
	Title:  "Export a workbook",
	Effect: tool.Destroys,
	Description: `Write a workbook's contents out to new files, to move the model elsewhere. The workbook itself is never changed, and existing files are not replaced unless overwrite=true.

to=csv writes the saved values of one sheet or range (dates as ISO-8601, numbers at full precision).
to=model writes a JSON porting spec: the input cells formulas read (with values), defined names, every formula family (R1C1 pattern, representative cell and formula, cells, ranges, precedents), the calculation order (families in dependency order, recurrences flagged as loops), the cell order per sheet, the outputs nothing else reads, and every add-in or VBA function call. It is what an agent needs to rewrite the workbook in R or Python; a Markdown summary comes back.
to=vba writes each VBA module with code as a .bas (standard) or .cls (class or document) file.`,
	Run: runExport,
}

func runExport(ctx context.Context, env *tool.Env, a *exportArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadWorkbook(ctx, a.Path, store.Saved, func(wb excel.Workbook) error {
		var err error
		switch a.To {
		case "csv":
			res, err = exportCSV(ctx, wb, a)
		case "model":
			res, err = exportModel(ctx, wb, a)
		case "vba":
			res, err = exportVBA(ctx, wb, a)
		}
		return err
	})
	return res, err
}

// destination resolves out to a file path: a file when out has the given
// extension, otherwise name inside out (or inside the default folder).
func destination(a *exportArgs, ext, name string) string {
	if strings.EqualFold(filepath.Ext(a.Out), ext) {
		return a.Out
	}
	return filepath.Join(outDir(a), name)
}

func outDir(a *exportArgs) string {
	if a.Out != "" {
		return a.Out
	}
	base := strings.TrimSuffix(filepath.Base(a.Path), filepath.Ext(a.Path))
	return filepath.Join(filepath.Dir(a.Path), base+"_export")
}

// writeNew writes files after checking none would replace an existing file
// (unless overwrite). Without overwrite each file is created exclusively, so
// one appearing after the check is not clobbered, and if any write fails the
// files this call created are removed again. Files replaced under overwrite
// cannot be restored.
func writeNew(files map[string][]byte, overwrite bool) (err error) {
	var exists []string
	for p := range files {
		if _, err := os.Stat(p); err == nil {
			exists = append(exists, p)
		}
	}
	if len(exists) > 0 && !overwrite {
		slices.Sort(exists)
		return fmt.Errorf("not replacing existing files (set overwrite=true to replace them): %s", strings.Join(exists, ", "))
	}
	var created []string
	defer func() {
		if err != nil {
			for _, p := range created {
				os.Remove(p)
			}
		}
	}()
	flags := os.O_WRONLY | os.O_CREATE | os.O_EXCL
	if overwrite {
		flags = os.O_WRONLY | os.O_CREATE | os.O_TRUNC
	}
	for p, data := range files {
		if err := os.MkdirAll(filepath.Dir(p), 0o755); err != nil {
			return err
		}
		f, err := os.OpenFile(p, flags, 0o644)
		if err != nil {
			return err
		}
		if !overwrite {
			created = append(created, p)
		}
		_, werr := f.Write(data)
		if cerr := f.Close(); werr == nil {
			werr = cerr
		}
		if werr != nil {
			return fmt.Errorf("write %s: %w", p, werr)
		}
	}
	return nil
}

func safeFileName(s string) string {
	return strings.Map(func(r rune) rune {
		if strings.ContainsRune(`<>:"/\|?*`, r) || r < 32 {
			return '_'
		}
		return r
	}, s)
}

// --- CSV -----------------------------------------------------------------------

func exportCSV(ctx context.Context, wb excel.Workbook, a *exportArgs) (*tool.Result, error) {
	sheetName, rect, err := excel.ResolveTarget(ctx, wb, a.Sheet, a.Range)
	if err != nil {
		return nil, err
	}
	sh, err := wb.Sheet(ctx, sheetName)
	if err != nil {
		return nil, err
	}
	if rect.IsZero() {
		if rect, err = sh.UsedRange(ctx); err != nil {
			return nil, err
		}
		if rect.IsZero() {
			return nil, fmt.Errorf("sheet %q is empty", sheetName)
		}
	}
	g, err := sh.Read(ctx, rect, excel.Values)
	if err != nil {
		return nil, err
	}
	var buf bytes.Buffer
	w := csv.NewWriter(&buf)
	for i := 0; i < rect.Rows(); i++ {
		row := g.Row(i)
		rec := make([]string, len(row))
		for j := range row {
			rec[j] = row[j].Value
		}
		if err := w.Write(rec); err != nil {
			return nil, err
		}
	}
	w.Flush()
	name := safeFileName(sheetName)
	if a.Range != "" {
		name += "_" + strings.ReplaceAll(rect.String(), ":", "-")
	}
	path := destination(a, ".csv", name+".csv")
	if err := writeNew(map[string][]byte{path: buf.Bytes()}, a.Overwrite); err != nil {
		return nil, err
	}
	return tool.Text("Wrote %s!%s (%d rows × %d columns of saved values) to `%s`.", excel.QuoteSheet(sheetName), rect, rect.Rows(), rect.Cols(), path), nil
}

// --- VBA -------------------------------------------------------------------------

func exportVBA(ctx context.Context, wb excel.Workbook, a *exportArgs) (*tool.Result, error) {
	vr, ok := wb.(excel.VBAReader)
	if !ok {
		return nil, fmt.Errorf("the %s backend cannot read VBA: %w", wb.Backend(), excel.ErrUnsupported)
	}
	mods, err := vr.VBA(ctx)
	if errors.Is(err, ooxml.ErrNoVBA) {
		return tool.Text("%s has no VBA project; nothing written.", filepath.Base(a.Path)), nil
	}
	if err != nil {
		return nil, err
	}
	files := map[string][]byte{}
	var written, empty []string
	for name, src := range mods {
		if !hasCode(src) {
			empty = append(empty, name)
			continue
		}
		ext := ".bas"
		if strings.Contains(src, "Attribute VB_Base") || strings.Contains(src, "VB_PredeclaredId") {
			ext = ".cls"
		}
		p := filepath.Join(outDir(a), safeFileName(name)+ext)
		files[p] = []byte(src)
		written = append(written, fmt.Sprintf("%s (%d lines)", filepath.Base(p), strings.Count(src, "\n")+1))
	}
	if err := writeNew(files, a.Overwrite); err != nil {
		return nil, err
	}
	slices.Sort(written)
	slices.Sort(empty)
	r := tool.Text("Wrote %d VBA modules to `%s`:", len(written), outDir(a))
	for _, w := range written {
		r.Bullet("%s", w)
	}
	if len(empty) > 0 {
		r.Linef("Skipped %d modules with no code (sheet and workbook modules Excel creates empty): %s.", len(empty), strings.Join(empty, ", "))
	}
	return r, nil
}

// --- Model -----------------------------------------------------------------------

// Limits that keep the spec readable on very large workbooks; each one that
// bites is reported in the spec's notes.
const (
	maxInlineInputCells = 400
	maxRunsPerSheet     = 2000
	cellOrderBudget     = 50_000_000
)

type portModel struct {
	Workbook    string          `json:"workbook"`
	Generated   string          `json:"generated"`
	HowToRead   string          `json:"howToRead"`
	Sheets      []portSheet     `json:"sheets"`
	Names       []portName      `json:"names"`
	Inputs      []portInput     `json:"inputs"`
	Families    []portFamily    `json:"families"`
	Calculation []portStep      `json:"calculation"`
	CellOrder   []portCellOrder `json:"cellOrder,omitempty"`
	Outputs     []portOutput    `json:"outputs"`
	UDFCalls    []portUDF       `json:"udfCalls,omitempty"`
	Circular    [][]string      `json:"circularReferences,omitempty"`
	External    []portExternal  `json:"externalLinks,omitempty"`
	Notes       []string        `json:"notes,omitempty"`
}

type portSheet struct {
	Index      int    `json:"index"`
	Name       string `json:"name"`
	Visibility string `json:"visibility"`
	UsedRange  string `json:"usedRange,omitempty"`
	ChartSheet bool   `json:"chartSheet,omitempty"`
	Formulas   int    `json:"formulas"`
	Constants  int    `json:"constants"`
}

type portName struct {
	Name     string   `json:"name"`
	Scope    string   `json:"scope,omitempty"`
	RefersTo string   `json:"refersTo"`
	Status   string   `json:"status"`
	Ranges   []string `json:"ranges,omitempty"`
	Uses     int      `json:"uses"`
	Hidden   bool     `json:"hidden,omitempty"`
}

type portInput struct {
	Sheet  string   `json:"sheet"`
	Range  string   `json:"range"`
	Cells  int      `json:"cells"`
	Names  []string `json:"names,omitempty"`
	Values [][]any  `json:"values,omitempty"`
	Note   string   `json:"note,omitempty"`
}

type portFamily struct {
	ID             string   `json:"id"`
	Sheet          string   `json:"sheet"`
	R1C1           string   `json:"r1c1"`
	Representative string   `json:"representativeCell"`
	Formula        string   `json:"representativeFormula"`
	Cells          int      `json:"cells"`
	Ranges         []string `json:"ranges"`
	Precedents     []string `json:"precedents"`
	Functions      []string `json:"functions,omitempty"`
	UDFs           []string `json:"udfs,omitempty"`
	Names          []string `json:"names,omitempty"`
	Volatile       bool     `json:"volatile,omitempty"`
	ErrorCells     int      `json:"errorCells,omitempty"`
}

type portStep struct {
	Step      int      `json:"step"`
	Families  []string `json:"families"`
	Ranges    []string `json:"ranges"`
	Recurrent bool     `json:"recurrent,omitempty"`
}

type portCellOrder struct {
	Sheet     string   `json:"sheet"`
	Runs      []string `json:"runs"` // "C2:C6 Calc#1"
	Truncated bool     `json:"truncated,omitempty"`
}

type portOutput struct {
	Sheet  string   `json:"sheet"`
	Range  string   `json:"range"`
	Family string   `json:"family"`
	Names  []string `json:"names,omitempty"`
}

type portUDF struct {
	Function string   `json:"function"`
	Source   string   `json:"source"`
	Families []string `json:"families"`
	Cells    int      `json:"cells"`
}

type portExternal struct {
	Index  int    `json:"index"`
	Target string `json:"target"`
	Cells  int    `json:"formulaCells"`
}

func familyID(s *analysis.Sheet, f *analysis.Family) string {
	return fmt.Sprintf("%s#%d", s.Name(), f.ID)
}

func exportModel(ctx context.Context, wb excel.Workbook, a *exportArgs) (*tool.Result, error) {
	start := time.Now()
	snap, err := takeSnapshot(ctx, wb, readPlan{})
	if err != nil {
		return nil, err
	}
	m := snap.model
	g := m.Graph()
	steps := g.Steps()
	pm := &portModel{
		Workbook:  wb.Path(),
		Generated: time.Now().UTC().Format(time.RFC3339),
		HowToRead: "Compute inputs first, then each calculation step in order. A family is one formula filled over its ranges: port it as one vectorised expression using its R1C1 pattern (R[-1]C = the row above, RC[2] = two columns right, R5C3 = fixed cell C5). A recurrent step reads its own earlier cells: port it as a loop. Precedents are the cells a family reads over all its cells. Outputs are formula cells nothing else reads.",
	}
	for _, in := range m.Infos {
		ps := portSheet{Index: in.Index, Name: in.Name, Visibility: in.Visibility.String(), UsedRange: in.UsedRange.String(), ChartSheet: in.IsChart}
		if s := m.Sheet(in.Name); s != nil {
			ps.Formulas, ps.Constants = len(s.Formulas), len(s.Constants)
			if s.Err != nil {
				pm.Notes = append(pm.Notes, fmt.Sprintf("Sheet %s could not be read: %v", s.Name(), s.Err))
			}
		}
		pm.Sheets = append(pm.Sheets, ps)
	}
	for _, n := range m.Names.Sorted() {
		pn := portName{Name: n.Name, Scope: n.Scope, RefersTo: n.RefersTo, Status: string(n.Status), Uses: n.Uses, Hidden: n.Hidden}
		for _, ar := range n.Areas {
			pn.Ranges = append(pn.Ranges, ar.String())
		}
		pm.Names = append(pm.Names, pn)
	}
	cov := g.Coverage(nil)
	pm.Inputs = portInputs(m, cov)
	pm.Families = portFamilies(m)
	for i, st := range steps {
		ps := portStep{Step: i + 1, Recurrent: st.Recurrent}
		for _, bi := range st.Blocks {
			b := g.Blocks[bi]
			ps.Families = appendUniqueString(ps.Families, familyID(b.Sheet, b.Family))
			ps.Ranges = append(ps.Ranges, analysis.Area{Sheet: b.Sheet.Name(), Rect: b.Rect}.String())
		}
		pm.Calculation = append(pm.Calculation, ps)
	}
	order, cycles, err := g.CellOrder(steps, cellOrderBudget)
	switch {
	case errors.Is(err, analysis.ErrBudget):
		pm.Notes = append(pm.Notes, "cellOrder omitted: expanding this workbook's range references cell by cell exceeded the work budget. The calculation steps are complete and give a valid order at family level.")
	case err != nil:
		return nil, err
	default:
		pm.CellOrder = portCellOrders(m, order)
		for _, c := range cycles {
			var cells []string
			for _, cr := range c {
				fc := cr.Cell()
				cells = append(cells, analysis.Area{Sheet: cr.Sheet.Name(), Rect: excel.Rect{Col1: int(fc.Col), Row1: int(fc.Row), Col2: int(fc.Col), Row2: int(fc.Row)}}.String())
			}
			pm.Circular = append(pm.Circular, cells)
		}
	}
	pm.Outputs = portOutputs(m, cov)
	pm.UDFCalls = portUDFs(m)
	links := readLinks(ctx, wb, m)
	for _, l := range links.List {
		pm.External = append(pm.External, portExternal{Index: l.Index, Target: l.Target, Cells: l.Cells})
	}
	if unk := m.UnknownNames(); len(unk) > 0 {
		pm.Notes = append(pm.Notes, fmt.Sprintf("Formulas use %d names that are not defined (they evaluate to #NAME?): %v", len(unk), unk))
	}

	data, err := json.MarshalIndent(pm, "", "  ")
	if err != nil {
		return nil, err
	}
	base := strings.TrimSuffix(filepath.Base(a.Path), filepath.Ext(a.Path))
	path := destination(a, ".json", base+".model.json")
	if err := writeNew(map[string][]byte{path: data}, a.Overwrite); err != nil {
		return nil, err
	}
	return modelSummary(pm, path, len(data), time.Since(start)), nil
}

func portInputs(m *analysis.Model, cov *analysis.Coverage) []portInput {
	var out []portInput
	for si, s := range m.Sheets {
		var cells [][2]int32
		for i, c := range s.Constants {
			if cov.ConstantRead[si][i] {
				cells = append(cells, [2]int32{c.Col, c.Row})
			}
		}
		for _, r := range analysis.CompressCells(cells) {
			in := portInput{Sheet: s.Name(), Range: r.String(), Cells: r.Cells()}
			for _, n := range m.Names.List {
				for _, ar := range n.Areas {
					if _, ok := ar.Rect.Intersect(r); ok && strings.EqualFold(ar.Sheet, s.Name()) && !n.Builtin {
						in.Names = appendUniqueString(in.Names, n.Name)
					}
				}
			}
			if r.Cells() <= maxInlineInputCells {
				in.Values = valuesIn(s, r)
			} else {
				in.Note = fmt.Sprintf("%d cells: too many to inline; export with excel_export to=csv range=%s", r.Cells(), analysis.Area{Sheet: s.Name(), Rect: r})
			}
			out = append(out, in)
		}
	}
	return out
}

// valuesIn returns the constants of r as a 2-D array: numbers as JSON
// numbers, everything else as text.
func valuesIn(s *analysis.Sheet, r excel.Rect) [][]any {
	vals := make([][]any, r.Rows())
	for i := range vals {
		vals[i] = make([]any, r.Cols())
	}
	lo, _ := slices.BinarySearchFunc(s.Constants, int32(r.Row1), func(c analysis.ConstCell, row int32) int { return int(c.Row - row) })
	for _, c := range s.Constants[lo:] {
		if int(c.Row) > r.Row2 {
			break
		}
		if !r.Contains(int(c.Col), int(c.Row)) {
			continue
		}
		var v any = c.Value
		if c.Kind == excel.Number {
			if f, err := strconv.ParseFloat(c.Value, 64); err == nil {
				v = f
			}
		}
		vals[int(c.Row)-r.Row1][int(c.Col)-r.Col1] = v
	}
	return vals
}

func portFamilies(m *analysis.Model) []portFamily {
	var out []portFamily
	for _, s := range m.Sheets {
		for _, f := range s.Families() {
			p := f.Pattern
			pf := portFamily{ID: familyID(s, f), Sheet: s.Name(), R1C1: p.Key, Cells: f.Count, ErrorCells: f.Errors,
				Representative: excel.CellName(int(f.First.Col), int(f.First.Row)), Formula: f.First.Formula,
				Functions: p.Functions, Volatile: p.Volatile}
			for _, r := range f.Rects {
				pf.Ranges = append(pf.Ranges, r.String())
				for _, ar := range m.AreasOver(s, p, r) {
					pf.Precedents = appendUniqueString(pf.Precedents, ar.String())
				}
			}
			for _, u := range p.UDFs {
				pf.UDFs = append(pf.UDFs, u.Name)
			}
			for _, n := range p.Names {
				pf.Names = appendUniqueString(pf.Names, n.Name)
			}
			out = append(out, pf)
		}
	}
	return out
}

func portCellOrders(m *analysis.Model, order []analysis.CellRef) []portCellOrder {
	bySheet := map[*analysis.Sheet]*portCellOrder{}
	var out []*portCellOrder
	for _, run := range analysis.Runs(order) {
		po := bySheet[run.Sheet]
		if po == nil {
			po = &portCellOrder{Sheet: run.Sheet.Name()}
			bySheet[run.Sheet] = po
			out = append(out, po)
		}
		if len(po.Runs) == maxRunsPerSheet {
			po.Truncated = true
			continue
		}
		po.Runs = append(po.Runs, run.Rect.String()+" "+familyID(run.Sheet, run.Sheet.FamilyOf(run.Pattern)))
	}
	res := make([]portCellOrder, 0, len(out))
	for _, s := range m.Sheets {
		if po := bySheet[s]; po != nil {
			res = append(res, *po)
		}
	}
	return res
}

func portOutputs(m *analysis.Model, cov *analysis.Coverage) []portOutput {
	var out []portOutput
	for si, s := range m.Sheets {
		cells := map[int32][][2]int32{}
		var pats []int32
		for i, c := range s.Formulas {
			if cov.FormulaRead[si][i] {
				continue
			}
			if _, ok := cells[c.Pattern]; !ok {
				pats = append(pats, c.Pattern)
			}
			cells[c.Pattern] = append(cells[c.Pattern], [2]int32{c.Col, c.Row})
		}
		for _, p := range pats {
			f := s.FamilyOf(p)
			for _, r := range analysis.CompressCells(cells[p]) {
				po := portOutput{Sheet: s.Name(), Range: r.String(), Family: familyID(s, f)}
				for _, n := range m.Names.List {
					for _, ar := range n.Areas {
						if _, ok := ar.Rect.Intersect(r); ok && strings.EqualFold(ar.Sheet, s.Name()) && !n.Builtin {
							po.Names = appendUniqueString(po.Names, n.Name)
						}
					}
				}
				out = append(out, po)
			}
		}
	}
	return out
}

func portUDFs(m *analysis.Model) []portUDF {
	byName := map[string]*portUDF{}
	var out []*portUDF
	for _, s := range m.Sheets {
		for _, f := range s.Families() {
			for _, u := range f.Pattern.UDFs {
				pu := byName[u.Name]
				if pu == nil {
					pu = &portUDF{Function: u.Name, Source: u.Source}
					byName[u.Name] = pu
					out = append(out, pu)
				}
				pu.Families = append(pu.Families, familyID(s, f))
				pu.Cells += f.Count
			}
		}
	}
	res := make([]portUDF, len(out))
	for i, u := range out {
		res[i] = *u
	}
	return res
}

func modelSummary(pm *portModel, path string, size int, took time.Duration) *tool.Result {
	r := tool.New()
	r.Linef("Wrote the porting spec to `%s` (%s, %.2f s).", path, humanBytes(size), took.Seconds())
	inputCells, recurrent, outputs := 0, 0, 0
	for _, in := range pm.Inputs {
		inputCells += in.Cells
	}
	for _, st := range pm.Calculation {
		if st.Recurrent {
			recurrent++
		}
	}
	for range pm.Outputs {
		outputs++
	}
	r.Bullet("%d sheets, %d defined names", len(pm.Sheets), len(pm.Names))
	r.Bullet("Inputs: %d constant cells in %d blocks that formulas read", inputCells, len(pm.Inputs))
	r.Bullet("Formula families: %d, in %d calculation steps (%d recurrent: port as loops)", len(pm.Families), len(pm.Calculation), recurrent)
	r.Bullet("Outputs: %d ranges of formula cells nothing else reads", outputs)
	if len(pm.UDFCalls) > 0 {
		var names []string
		for _, u := range pm.UDFCalls {
			names = append(names, fmt.Sprintf("%s (%s, %d cells)", u.Function, u.Source, u.Cells))
		}
		r.Bullet("Add-in/VBA functions to re-implement: %s", strings.Join(names, ", "))
	}
	if len(pm.Circular) > 0 {
		r.Bullet("Circular references: %d (iterative calculation)", len(pm.Circular))
	}
	if pm.CellOrder == nil {
		r.Bullet("Cell-level order: omitted (see notes in the file)")
	}
	for _, n := range pm.Notes {
		r.Note("%s", n)
	}
	r.Linef("")
	r.Linef("The file's `howToRead` explains the fields. Largest families:")
	fams := slices.Clone(pm.Families)
	slices.SortStableFunc(fams, func(x, y portFamily) int { return y.Cells - x.Cells })
	rows := [][]string{}
	for i, f := range fams {
		if i == 10 {
			break
		}
		rows = append(rows, []string{f.ID, fmt.Sprint(f.Cells), strings.Join(firstN(f.Ranges, 3), ", "), "`" + f.Formula + "`"})
	}
	r.Table([]string{"Family", "Cells", "Ranges", "Representative formula"}, rows)
	return r
}

func firstN(s []string, n int) []string {
	if len(s) <= n {
		return s
	}
	return append(slices.Clone(s[:n]), fmt.Sprintf("+%d more", len(s)-n))
}

func humanBytes(n int) string {
	switch {
	case n >= 1<<20:
		return fmt.Sprintf("%.1f MB", float64(n)/(1<<20))
	case n >= 1<<10:
		return fmt.Sprintf("%.1f KB", float64(n)/(1<<10))
	}
	return fmt.Sprintf("%d bytes", n)
}
