package exceltools

import (
	"encoding/csv"
	"encoding/json"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

type excelWorkbook = excel.Workbook

func resultData(r *tool.Result) any { return r.Data() }

type normalizer interface{ Normalize() error }

func run[A any](t *testing.T, env *tool.Env, spec tool.Spec[A], args *A) (string, error) {
	t.Helper()
	if n, ok := any(args).(normalizer); ok {
		if err := n.Normalize(); err != nil {
			return "", err
		}
	}
	res, err := spec.Run(ctx, env, args)
	if err != nil {
		return "", err
	}
	return res.String(), nil
}

func mustRun[A any](t *testing.T, env *tool.Env, spec tool.Spec[A], args *A) string {
	t.Helper()
	out, err := run(t, env, spec, args)
	if err != nil {
		t.Fatal(err)
	}
	return out
}

func inspectJSON(t *testing.T, env *tool.Env, a inspectArgs) *inspectReport {
	t.Helper()
	a.Format = tool.Format{Value: "json"}
	if err := a.Normalize(); err != nil {
		t.Fatal(err)
	}
	var rep *inspectReport
	err := env.Store.ReadWorkbook(ctx, a.Path, "", func(wb excelWorkbook) error {
		snap, err := takeSnapshot(ctx, wb, readPlan{sample: !a.has("formulas"), sheets: sheetsOf(a.Sheet)})
		if err != nil {
			return err
		}
		rep = buildReport(ctx, snap, &a)
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}
	// Round-trip through JSON, as a client sees it.
	b, err := json.Marshal(rep)
	if err != nil {
		t.Fatal(err)
	}
	var back inspectReport
	if err := json.Unmarshal(b, &back); err != nil {
		t.Fatal(err)
	}
	return &back
}

func sheetsOf(s string) []string {
	if s == "" {
		return nil
	}
	return []string{s}
}

func TestInspectMapsTheWorkbook(t *testing.T) {
	env := newEnv(t)
	path := modelFixture(t)
	rep := inspectJSON(t, env, inspectArgs{Workbook: tool.Workbook{Path: path}})

	byName := map[string]sheetRow{}
	for _, s := range rep.Sheets {
		byName[s.Name] = s
	}
	wantRole := map[string]string{"Inputs": "input/config", "Calc": "calc engine", "Summary": "results/summary", "Scratch": "notes", "Settings": "notes"}
	for name, role := range wantRole {
		if byName[name].Role != role {
			t.Errorf("%s role = %s, want %s", name, byName[name].Role, role)
		}
	}
	if byName["Settings"].Visibility != "veryHidden" || byName["Scratch"].Visibility != "hidden" {
		t.Errorf("visibility: %+v %+v", byName["Settings"], byName["Scratch"])
	}
	if c := byName["Calc"]; c.Formulas != 101 || c.Families != 4 {
		t.Errorf("Calc: %d formulas in %d families, want 101 in 4", c.Formulas, c.Families)
	}
	var edges []string
	for _, e := range rep.Dependencies {
		edges = append(edges, e.From+"->"+e.To)
	}
	slices.Sort(edges)
	if want := []string{"Calc->Inputs", "Summary->Calc"}; !slices.Equal(edges, want) {
		t.Errorf("dependencies %v, want %v", edges, want)
	}
	if len(rep.AddIns) != 1 || rep.AddIns[0].Name != "Spline" || rep.AddIns[0].Source != "xll" {
		t.Errorf("add-ins %+v", rep.AddIns)
	}
	if rep.Names.Count != 3 || rep.Names.Health["BROKEN"] != 1 || rep.Names.Health["NO_DATA"] != 1 || rep.Names.Health["OK"] != 1 {
		t.Errorf("names %+v", rep.Names)
	}
	if rep.Charts.Count != 1 || byName["Summary"].Charts != 1 {
		t.Errorf("charts %+v", rep.Charts)
	}
	if byName["Summary"].Errors != 1 {
		t.Errorf("Summary error cells = %d", byName["Summary"].Errors)
	}
	steps := strings.Join(rep.NextSteps, "\n")
	for _, want := range []string{`excel_inspect {"include":["formulas"],"path":`, `"sheet":"Calc"`, `excel_find {"path":`, `"what":"errors"`, `excel_export {"out":`, `"to":"model"`, `"include":["names"]`} {
		if !strings.Contains(steps, want) {
			t.Errorf("next steps lack %s:\n%s", want, steps)
		}
	}

	md := mustRun(t, env, inspectSpec, &inspectArgs{Workbook: tool.Workbook{Path: path}})
	for _, want := range []string{"**veryHidden**", "Calc → Inputs", "Spline (xll)", "source=saved", "BROKEN 1", "### Next steps"} {
		if !strings.Contains(md, want) {
			t.Errorf("markdown lacks %q:\n%s", want, md)
		}
	}
}

func TestInspectDetailSections(t *testing.T) {
	env := newEnv(t)
	path := modelFixture(t)
	rep := inspectJSON(t, env, inspectArgs{Workbook: tool.Workbook{Path: path}, Include: []string{"names", "formulas", "charts", "features", "tables", "links"}})

	status := map[string]string{}
	for _, n := range rep.Names.List {
		status[n.Name] = n.Status
	}
	if status["rate"] != "OK" || status["gone"] != "BROKEN" || status["blank"] != "NO_DATA" {
		t.Errorf("name statuses %v", status)
	}
	var calc *sheetFormula
	for i := range rep.Formulas {
		if rep.Formulas[i].Sheet == "Calc" {
			calc = &rep.Formulas[i]
		}
	}
	if calc == nil || len(calc.Families) != 4 {
		t.Fatalf("Calc families: %+v", calc)
	}
	top := calc.Families[0]
	if top.Cells != 50 || top.Ranges[0] != "C2:C51" || top.R1C1 != "=R[0]C[-1]*rate" && top.R1C1 != "=RC[-1]*rate" {
		t.Errorf("largest family %+v", top)
	}
	if rec := calc.Families[1]; rec.Cells != 49 || rec.Example != "B3: =B2*(1+rate)" {
		t.Errorf("recurrence family %+v", rec)
	}
	if len(rep.Charts.List) != 1 || rep.Charts.List[0].Series[0].Values != "Calc!$B$2:$B$51" {
		t.Errorf("charts %+v", rep.Charts.List)
	}
	feats := map[string]sheetFeature{}
	for _, f := range rep.Features {
		feats[f.Sheet] = f
	}
	in, calcF, sum := feats["Inputs"], feats["Calc"], feats["Summary"]
	switch {
	case in.SheetFeatures == nil || calcF.SheetFeatures == nil || sum.SheetFeatures == nil:
		t.Fatalf("features missing: %+v", rep.Features)
	case len(in.Comments) != 1 || in.Comments[0].Text == "" || in.Comments[0].Cell != "B1":
		t.Errorf("comments %+v", in.Comments)
	case len(in.DataValidations) != 1 || in.DataValidations[0].Type != "decimal":
		t.Errorf("validation %+v", in.DataValidations)
	case len(calcF.ConditionalFormats) != 1 || calcF.ConditionalFormats[0].Range != "C2:C51":
		t.Errorf("conditional formats %+v", calcF.ConditionalFormats)
	case calcF.FreezePanes == nil || calcF.FreezePanes.FrozenRows != 1:
		t.Errorf("panes %+v", calcF.FreezePanes)
	case len(sum.MergedCells) != 1 || sum.MergedCells[0].Value != "Merged title":
		t.Errorf("merges %+v", sum.MergedCells)
	case !sum.Protection.Protected || !sum.Protection.PasswordProtected:
		t.Errorf("protection %+v", sum.Protection)
	case len(sum.Hyperlinks) != 1 || sum.Hyperlinks[0].SubAddress != "Calc!A1":
		t.Errorf("hyperlinks %+v", sum.Hyperlinks)
	}

	md := mustRun(t, env, inspectSpec, &inspectArgs{Workbook: tool.Workbook{Path: path}, Sheet: "Calc", Include: []string{"formulas"}})
	for _, want := range []string{"Formula families: Calc", "B3: =B2*(1+rate)", "add-in: Spline"} {
		if !strings.Contains(md, want) {
			t.Errorf("narrowed markdown lacks %q:\n%s", want, md)
		}
	}
	if strings.Contains(md, "| 1 | Inputs |") || !strings.Contains(md, "1 of 5 sheets") {
		t.Errorf("narrowed report should list only Calc:\n%s", md)
	}
	if _, err := run(t, env, inspectSpec, &inspectArgs{Workbook: tool.Workbook{Path: path}, Include: []string{"everything"}}); err == nil {
		t.Error("an unknown section must be rejected")
	}
	if _, err := run(t, env, inspectSpec, &inspectArgs{Workbook: tool.Workbook{Path: path}, Sheet: "Nope"}); err == nil || !strings.Contains(err.Error(), `"Calc"`) {
		t.Errorf("unknown sheet should list the sheets, got %v", err)
	}
}

func findJSON(t *testing.T, env *tool.Env, a findArgs) findResult {
	t.Helper()
	a.Format = tool.Format{Value: "json"}
	if err := a.Normalize(); err != nil {
		t.Fatal(err)
	}
	res, err := findSpec.Run(ctx, env, &a)
	if err != nil {
		t.Fatal(err)
	}
	var out findResult
	b, _ := json.Marshal(resultData(res))
	if err := json.Unmarshal(b, &out); err != nil {
		t.Fatal(err)
	}
	return out
}

func cellsOf(r findResult) []string {
	var out []string
	for _, s := range r.Sheets {
		for _, c := range s.Cells {
			out = append(out, s.Sheet+"!"+c.Cell)
		}
	}
	return out
}

func TestFind(t *testing.T) {
	env := newEnv(t)
	path := modelFixture(t)
	wb := tool.Workbook{Path: path}

	text := findJSON(t, env, findArgs{Workbook: wb, Query: "rate", In: "formulas", MaxResults: 500})
	if text.Total != 99 {
		t.Errorf("formulas containing rate: %d, want 99", text.Total)
	}
	values := findJSON(t, env, findArgs{Workbook: wb, Query: "^(rate|start)$", Regex: true, In: "values"})
	if got := cellsOf(values); !slices.Equal(got, []string{"Inputs!A1", "Inputs!A2"}) {
		t.Errorf("regex over values: %v", got)
	}

	errs := findJSON(t, env, findArgs{Workbook: wb, What: "errors"})
	if got := cellsOf(errs); !slices.Equal(got, []string{"Summary!B3"}) || errs.Sheets[0].Errors["#DIV/0!"] != 1 {
		t.Errorf("errors: %v %+v", got, errs.Sheets)
	}

	byName := findJSON(t, env, findArgs{Workbook: wb, What: "references", Query: "rate", MaxResults: 500})
	if byName.Total != 99 {
		t.Errorf("references to name rate: %d, want 99", byName.Total)
	}
	cell := findJSON(t, env, findArgs{Workbook: wb, What: "references", Query: "Calc!B51"})
	if got := cellsOf(cell); !slices.Equal(got, []string{"Calc!C51", "Summary!B2"}) {
		t.Errorf("references to Calc!B51: %v", got)
	}
	// Inside a range: Summary!B1 sums C2:C51, so it reads C10 without naming
	// it. sheet locates an unqualified range; every sheet is still searched.
	for _, q := range []findArgs{{Query: "C10", Sheet: "Calc"}, {Query: "Calc!C10"}} {
		q.Workbook, q.What = wb, "references"
		if got := cellsOf(findJSON(t, env, q)); !slices.Equal(got, []string{"Summary!B1"}) {
			t.Errorf("references to %s on %q: %v", q.Query, q.Sheet, got)
		}
	}
	sheet := findJSON(t, env, findArgs{Workbook: wb, What: "references", Query: "Inputs", MaxResults: 500})
	if sheet.Total != 100 { // B2 directly, B3:B51 and C2:C51 through the name rate
		t.Errorf("references to sheet Inputs: %d, want 100", sheet.Total)
	}
	limited := findJSON(t, env, findArgs{Workbook: wb, Query: "rate", In: "formulas", MaxResults: 5})
	if limited.Total != 99 || limited.Listed != 5 || !limited.Truncated {
		t.Errorf("maxResults: total %d listed %d truncated %v", limited.Total, limited.Listed, limited.Truncated)
	}
	if _, err := run(t, env, findSpec, &findArgs{Workbook: wb, What: "references", Query: "nothing_here"}); err == nil {
		t.Error("an unresolvable reference target must be an error")
	}
}

func TestExportCSV(t *testing.T) {
	env := newEnv(t)
	path := modelFixture(t)
	out := t.TempDir()
	a := exportArgs{Workbook: tool.Workbook{Path: path}, To: "csv", Sheet: "Calc", Range: "A1:C4", Out: out}
	mustRun(t, env, exportSpec, &a)
	f, err := os.Open(filepath.Join(out, "Calc_A1-C4.csv"))
	if err != nil {
		t.Fatal(err)
	}
	recs, err := csv.NewReader(f).ReadAll()
	f.Close()
	if err != nil {
		t.Fatal(err)
	}
	if len(recs) != 4 || !slices.Equal(recs[0], []string{"year", "balance", "interest"}) || recs[1][0] != "1" {
		t.Errorf("csv %v", recs)
	}
	again := exportArgs{Workbook: tool.Workbook{Path: path}, To: "csv", Sheet: "Calc", Range: "A1:C4", Out: out}
	if _, err := run(t, env, exportSpec, &again); err == nil || !strings.Contains(err.Error(), "overwrite") {
		t.Errorf("existing file must not be replaced silently, got %v", err)
	}
	again.Overwrite = true
	mustRun(t, env, exportSpec, &again)

	named := exportArgs{Workbook: tool.Workbook{Path: path}, To: "csv", Range: "rate", Out: filepath.Join(out, "rate.csv")}
	mustRun(t, env, exportSpec, &named)
	if b, _ := os.ReadFile(filepath.Join(out, "rate.csv")); strings.TrimSpace(string(b)) != "0.05" {
		t.Errorf("rate.csv = %q", b)
	}
}

func TestExportModel(t *testing.T) {
	env := newEnv(t)
	path := modelFixture(t)
	out := filepath.Join(t.TempDir(), "spec.json")
	md := mustRun(t, env, exportSpec, &exportArgs{Workbook: tool.Workbook{Path: path}, To: "model", Out: out})
	if !strings.Contains(md, "spec.json") || !strings.Contains(md, "Spline") {
		t.Errorf("summary:\n%s", md)
	}
	b, err := os.ReadFile(out)
	if err != nil {
		t.Fatal(err)
	}
	var pm portModel
	if err := json.Unmarshal(b, &pm); err != nil {
		t.Fatal(err)
	}
	var rate *portInput
	for i, in := range pm.Inputs {
		if in.Sheet == "Inputs" && in.Range == "B1:B2" || in.Range == "B1" {
			rate = &pm.Inputs[i]
		}
	}
	if rate == nil || !slices.Contains(rate.Names, "rate") || rate.Values[0][0] != 0.05 {
		t.Errorf("inputs %+v", pm.Inputs)
	}
	stepOf := map[string]int{}
	recurrent := map[string]bool{}
	for _, st := range pm.Calculation {
		for _, r := range st.Ranges {
			stepOf[r] = st.Step
			recurrent[r] = st.Recurrent
		}
	}
	order := []string{"Calc!B2", "Calc!B3:B51", "Calc!C2:C51", "Summary!B1"}
	for i := 1; i < len(order); i++ {
		if stepOf[order[i-1]] == 0 || stepOf[order[i-1]] >= stepOf[order[i]] {
			t.Errorf("%s (step %d) should precede %s (step %d)", order[i-1], stepOf[order[i-1]], order[i], stepOf[order[i]])
		}
	}
	if !recurrent["Calc!B3:B51"] || recurrent["Calc!C2:C51"] {
		t.Errorf("recurrence flags %v", recurrent)
	}
	var outputs []string
	for _, o := range pm.Outputs {
		outputs = append(outputs, o.Sheet+"!"+o.Range)
	}
	for _, want := range []string{"Summary!B1", "Summary!B2", "Summary!B3", "Calc!D2"} {
		if !slices.Contains(outputs, want) {
			t.Errorf("outputs %v lack %s", outputs, want)
		}
	}
	if len(pm.UDFCalls) != 1 || pm.UDFCalls[0].Function != "Spline" {
		t.Errorf("udf calls %+v", pm.UDFCalls)
	}
	if len(pm.CellOrder) == 0 || len(pm.Circular) != 0 {
		t.Errorf("cell order %+v circular %v", pm.CellOrder, pm.Circular)
	}
	var fam *portFamily
	for i := range pm.Families {
		if pm.Families[i].Representative == "B3" && pm.Families[i].Sheet == "Calc" {
			fam = &pm.Families[i]
		}
	}
	if fam == nil || !slices.Contains(fam.Precedents, "Calc!B2:B50") || !slices.Contains(fam.Precedents, "Inputs!B1") {
		t.Errorf("recurrence family %+v", fam)
	}
	if _, err := run(t, env, exportSpec, &exportArgs{Workbook: tool.Workbook{Path: path}, To: "model", Out: out}); err == nil {
		t.Error("re-export without overwrite must fail")
	}
	vba := mustRun(t, env, exportSpec, &exportArgs{Workbook: tool.Workbook{Path: path}, To: "vba", Out: t.TempDir()})
	if !strings.Contains(vba, "no VBA project") {
		t.Errorf("vba on an .xlsx: %s", vba)
	}
}

func TestSnapshotReadsEachSheetOnceAndCaches(t *testing.T) {
	env := newEnv(t)
	path := modelFixture(t)
	var first, second *snapshot
	for _, dst := range []**snapshot{&first, &second} {
		err := env.Store.ReadWorkbook(ctx, path, "", func(wb excelWorkbook) error {
			s, err := takeSnapshot(ctx, wb, readPlan{})
			*dst = s
			return err
		})
		if err != nil {
			t.Fatal(err)
		}
	}
	if first.model.Sheets[1] != second.model.Sheets[1] {
		t.Error("an unchanged workbook should reuse its scanned sheets")
	}
}

func TestWriteNewIsAllOrNothing(t *testing.T) {
	dir := t.TempDir()
	blocker := filepath.Join(dir, "blocker")
	if err := os.WriteFile(blocker, []byte("x"), 0o644); err != nil {
		t.Fatal(err)
	}
	good := filepath.Join(dir, "a.bas")
	bad := filepath.Join(blocker, "b.bas") // parent is a file: cannot be created
	if err := writeNew(map[string][]byte{good: []byte("1"), bad: []byte("2")}, false); err == nil {
		t.Fatal("expected a failure")
	}
	if _, err := os.Stat(good); !os.IsNotExist(err) {
		t.Errorf("a failed export must not leave %s behind", good)
	}
}

// TestExportOutMustBeAbsolute: a relative out landed wherever the server
// process happened to run.
func TestExportOutMustBeAbsolute(t *testing.T) {
	env := newEnv(t)
	path := modelFixture(t)
	for _, out := range []string{"exports", "model.json", filepath.Join("a", "b.csv")} {
		a := exportArgs{Workbook: tool.Workbook{Path: path}, To: "csv", Sheet: "Calc", Out: out}
		if _, err := run(t, env, exportSpec, &a); err == nil || !strings.Contains(err.Error(), "absolute") {
			t.Errorf("out=%q: err = %v, want a refusal asking for an absolute path", out, err)
		}
	}
}
