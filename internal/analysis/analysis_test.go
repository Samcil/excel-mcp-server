package analysis

import (
	"slices"
	"strconv"
	"strings"
	"testing"

	"office-mcp/internal/excel"
)

func TestFilledDownFormulasShareOneKey(t *testing.T) {
	a := ParseFormula("=B2*C2+$D$1+Inputs!B2", 5, 2)
	b := ParseFormula("=B3*C3+$D$1+Inputs!B3", 5, 3)
	right := ParseFormula("=C2*D2+$D$1+Inputs!C2", 6, 2)
	if a.Key != b.Key || a.Key != right.Key {
		t.Fatalf("keys differ:\n%s\n%s\n%s", a.Key, b.Key, right.Key)
	}
	if want := "=RC[-3]*RC[-2]+R1C4+Inputs!RC[-3]"; a.Key != want {
		t.Errorf("key = %s, want %s", a.Key, want)
	}
}

func TestKeyDistinguishesAnchoring(t *testing.T) {
	if ParseFormula("=$B2", 3, 2).Key == ParseFormula("=B$2", 3, 2).Key {
		t.Error("mixed anchors should give different keys")
	}
}

func TestLexerTokens(t *testing.T) {
	tests := []struct {
		formula   string
		functions []string
		udfs      []string
		names     []string
		sheets    []string
		books     []string
		refs      int
		refError  bool
		volatile  bool
	}{
		{formula: `=SUM(A1:A10)+rate`, functions: []string{"SUM"}, names: []string{"rate"}, refs: 1},
		{formula: `="A1 is text"&B2`, refs: 1},
		{formula: `='Rates 2025'!$B$2*'It''s'!C3`, sheets: []string{"It's", "Rates 2025"}, refs: 2},
		{formula: `=_xll.CurveFit($A$5:$A$13,$B$5:$B$13,D5,FALSE)`, functions: []string{"CurveFit"}, udfs: []string{"CurveFit"}, refs: 3},
		{formula: `=_xlfn.XLOOKUP(A1,B:B,C:C)`, functions: []string{"XLOOKUP"}, refs: 3},
		{formula: `=[1]Setup!$B$6+[2]!AddinFn(1)`, functions: []string{"AddinFn"}, udfs: []string{"AddinFn"}, books: []string{"1", "2"}, refs: 1},
		{formula: `=OFFSET(B$5,1,0,COUNT(B$5:B$1048576)-1)`, functions: []string{"COUNT", "OFFSET"}, refs: 2, volatile: true},
		{formula: `=#REF!+Sheet2!#REF!`, refError: true, sheets: []string{"Sheet2"}},
		{formula: `=LOG10(A1)+MyUdf(2)`, functions: []string{"LOG10", "MyUdf"}, udfs: []string{"MyUdf"}, refs: 1},
		{formula: `=SUM(Table1[Amount])+1.5E+3`, functions: []string{"SUM"}},
		{formula: `=Sheet1:Sheet3!A1`, sheets: []string{"Sheet1:Sheet3"}, refs: 1},
		{formula: `=AAA!B2+A!C2`, sheets: []string{"A", "AAA"}, refs: 2},
		{formula: `=LAMBDA(_xlpm.x,_xlpm.x+1)(2)`, functions: []string{"LAMBDA"}},
	}
	for _, tt := range tests {
		p := ParseFormula(tt.formula, 1, 1)
		var udfs []string
		for _, u := range p.UDFs {
			udfs = append(udfs, u.Name)
		}
		var names []string
		for _, n := range p.Names {
			names = append(names, n.Name)
		}
		check := func(what string, got, want []string) {
			if !slices.Equal(got, want) {
				t.Errorf("%s: %s = %v, want %v", tt.formula, what, got, want)
			}
		}
		check("functions", p.Functions, tt.functions)
		check("udfs", udfs, tt.udfs)
		check("names", names, tt.names)
		check("sheets", p.Sheets, tt.sheets)
		check("books", p.Books, tt.books)
		if len(p.Refs) != tt.refs {
			t.Errorf("%s: %d refs, want %d", tt.formula, len(p.Refs), tt.refs)
		}
		if p.RefError != tt.refError || p.Volatile != tt.volatile {
			t.Errorf("%s: refError=%v volatile=%v", tt.formula, p.RefError, p.Volatile)
		}
	}
}

func TestRefTemplateResolves(t *testing.T) {
	p := ParseFormula("=SUM($B$2:B4)+C:C+Data!3:3", 4, 4)
	at := func(i, col, row int) string {
		r, ok := p.Refs[i].At(col, row)
		if !ok {
			return "#REF!"
		}
		return r.String()
	}
	if got := at(0, 4, 10); got != "B2:B10" {
		t.Errorf("running range at D10 = %s", got)
	}
	if got := at(1, 5, 1); got != "D1:D1048576" {
		t.Errorf("whole column at E1 = %s", got)
	}
	if got := at(2, 4, 4); got != "A3:XFD3" {
		t.Errorf("whole row = %s", got)
	}
	if over, _ := p.Refs[0].Over(excel.MustParseRect("D4:D10")); over.String() != "B2:B10" {
		t.Errorf("over block = %s", over)
	}
	up := ParseFormula("=A1", 2, 2) // relative (-1,-1)
	if _, ok := up.Refs[0].At(1, 1); ok {
		t.Error("reference off the grid should not resolve")
	}
}

func TestCompressCells(t *testing.T) {
	var cells [][2]int32
	for col := int32(2); col <= 4; col++ {
		for row := int32(5); row <= 9; row++ {
			cells = append(cells, [2]int32{col, row})
		}
	}
	cells = append(cells, [2]int32{6, 5})
	got := RectsString(CompressCells(cells), 0)
	if got != "B5:D9, F5" {
		t.Errorf("got %s", got)
	}
}

// grid builds a grid from a map of A1 cell -> content ("=..." for formulas).
func grid(cells map[string]string) *excel.Grid {
	var r excel.Rect
	for a1 := range cells {
		c, rw, _ := excel.ParseCell(a1)
		r = r.Union(excel.Rect{Col1: c, Row1: rw, Col2: c, Row2: rw})
	}
	g := excel.NewGrid(r)
	for a1, v := range cells {
		c, rw, _ := excel.ParseCell(a1)
		cell := g.At(c, rw)
		if strings.HasPrefix(v, "=") {
			cell.Formula, cell.Kind, cell.Value = v, excel.Number, "0"
		} else {
			cell.Kind, cell.Value = excel.Number, v
			if _, err := strconv.ParseFloat(v, 64); err != nil {
				cell.Kind = excel.Text
			}
		}
	}
	return g
}

func info(name string, g *excel.Grid) excel.SheetInfo {
	return excel.SheetInfo{Name: name, UsedRange: g.Rect}
}

// model: Inputs!B1 rate, B2 start; Calc A2:A6 years, B2 = Inputs!B2, B3:B6
// recurrence on B, C2:C6 = B*rate; Summary!B1 = SUM(Calc!C2:C6).
func testModel(t *testing.T) *Model {
	t.Helper()
	in := grid(map[string]string{"A1": "rate", "B1": "0.05", "A2": "start", "B2": "100"})
	calc := map[string]string{"B2": "=Inputs!B2"}
	for row := 2; row <= 6; row++ {
		r := itoa(row)
		calc["A"+r] = itoa(row - 1)
		if row > 2 {
			calc["B"+r] = "=B" + itoa(row-1) + "*(1+rate)"
		}
		calc["C"+r] = "=B" + r + "*rate"
	}
	cg := grid(calc)
	sum := grid(map[string]string{"A1": "total", "B1": "=SUM(Calc!C2:C6)"})
	sheets := []*Sheet{Scan(info("Inputs", in), in, false), Scan(info("Calc", cg), cg, false), Scan(info("Summary", sum), sum, false)}
	infos := []excel.SheetInfo{sheets[0].Info, sheets[1].Info, sheets[2].Info}
	names := []excel.DefinedName{
		{Name: "rate", RefersTo: "Inputs!$B$1"},
		{Name: "gone", RefersTo: "#REF!"},
		{Name: "elsewhere", RefersTo: "Nowhere!$A$1"},
		{Name: "ext", RefersTo: "[1]Setup!$B$6"},
		{Name: "solver_cvg", RefersTo: "0.0001", Scope: "Calc"},
		{Name: "blank", RefersTo: "Inputs!$Z$50"},
		{Name: "dyn", RefersTo: "OFFSET(Inputs!$A$1,0,0,2,1)"},
	}
	return NewModel(infos, sheets, names)
}

func TestFamiliesCollapseFilledDown(t *testing.T) {
	m := testModel(t)
	fams := m.Sheet("Calc").Families()
	if len(fams) != 3 {
		for _, f := range fams {
			t.Logf("%s %d %s", f.Pattern.Key, f.Count, RectsString(f.Rects, 0))
		}
		t.Fatalf("got %d families, want 3", len(fams))
	}
	if fams[0].Count != 5 || RectsString(fams[0].Rects, 0) != "C2:C6" {
		t.Errorf("largest family = %d cells at %s", fams[0].Count, RectsString(fams[0].Rects, 0))
	}
	if fams[1].Count != 4 || fams[1].First.Formula != "=B2*(1+rate)" {
		t.Errorf("recurrence family = %+v", fams[1].First)
	}
}

func TestNameStatuses(t *testing.T) {
	m := testModel(t)
	want := map[string]NameStatus{
		"rate": NameOK, "gone": NameBroken, "elsewhere": NameMissingSheet, "ext": NameExternal,
		"solver_cvg": NameConstant, "blank": NameNoData, "dyn": NameFormula,
	}
	for _, n := range m.Names.List {
		if n.Status != want[n.Name] {
			t.Errorf("%s: %s (%s), want %s", n.Name, n.Status, n.Detail, want[n.Name])
		}
	}
	if n := m.Names.Lookup("RATE", "Calc", ""); n == nil || n.Uses != 9 {
		t.Errorf("rate uses = %+v, want 9 formula cells", n)
	}
}

func TestSheetEdgesAndRoles(t *testing.T) {
	m := testModel(t)
	edges := m.SheetEdges()
	var got []string
	for _, e := range edges {
		got = append(got, e.From+"->"+e.To)
	}
	slices.Sort(got)
	if want := []string{"Calc->Inputs", "Summary->Calc"}; !slices.Equal(got, want) {
		t.Errorf("edges %v, want %v", got, want)
	}
	if hubs := Hubs(edges); len(hubs) != 0 {
		t.Errorf("unexpected hubs %v", hubs)
	}
	role := func(name string, reads, readBy int) Role {
		s := m.Sheet(name)
		f, c := s.CountIn(s.Read)
		return ClassifyRole(RoleFacts{Formulas: f, Constants: c, TextOnly: s.TextOnly(), Reads: reads, ReadBy: readBy})
	}
	if r := role("Inputs", 0, 1); r != RoleInput {
		t.Errorf("Inputs: %s", r)
	}
	if r := role("Calc", 1, 1); r != RoleCalc {
		t.Errorf("Calc: %s", r)
	}
	if r := role("Summary", 1, 0); r != RoleResults {
		t.Errorf("Summary: %s", r)
	}
	if r := ClassifyRole(RoleFacts{Constants: 9000}); r != RoleData {
		t.Errorf("big constant block: %s", r)
	}
	if r := ClassifyRole(RoleFacts{IsChart: true}); r != RoleChart {
		t.Errorf("chart sheet: %s", r)
	}
}

func TestCalculationOrder(t *testing.T) {
	m := testModel(t)
	g := m.Graph()
	steps := g.Steps()
	pos := map[string]int{}
	recurrent := map[string]bool{}
	for i, st := range steps {
		for _, bi := range st.Blocks {
			b := g.Blocks[bi]
			k := b.Sheet.Name() + "!" + b.Rect.String()
			pos[k] = i
			recurrent[k] = st.Recurrent
		}
	}
	order := []string{"Calc!B2", "Calc!B3:B6", "Calc!C2:C6", "Summary!B1"}
	for i := 1; i < len(order); i++ {
		if pos[order[i-1]] >= pos[order[i]] {
			t.Errorf("%s should come before %s: %v", order[i-1], order[i], pos)
		}
	}
	if !recurrent["Calc!B3:B6"] || recurrent["Calc!C2:C6"] {
		t.Errorf("recurrence flags wrong: %v", recurrent)
	}

	cells, cycles, err := g.CellOrder(steps, 1_000_000)
	if err != nil || len(cycles) != 0 {
		t.Fatalf("err=%v cycles=%v", err, cycles)
	}
	seen := map[string]int{}
	for i, cr := range cells {
		fc := cr.Cell()
		seen[cr.Sheet.Name()+"!"+excel.CellName(int(fc.Col), int(fc.Row))] = i
	}
	if len(seen) != 11 {
		t.Fatalf("ordered %d cells, want 11", len(seen))
	}
	for _, pair := range [][2]string{{"Calc!B2", "Calc!B3"}, {"Calc!B5", "Calc!B6"}, {"Calc!B6", "Calc!C6"}, {"Calc!C6", "Summary!B1"}} {
		if seen[pair[0]] >= seen[pair[1]] {
			t.Errorf("%s should precede %s", pair[0], pair[1])
		}
	}

	cov := g.Coverage(nil)
	calc := m.Sheet("Calc")
	ci := slices.IndexFunc(m.Sheets, func(s *Sheet) bool { return s == calc })
	for i, fc := range calc.Formulas {
		if fc.Col == 3 && !cov.FormulaRead[ci][i] {
			t.Errorf("C%d should be read by Summary", fc.Row)
		}
	}
	si := len(m.Sheets) - 1
	if cov.FormulaRead[si][0] {
		t.Error("Summary!B1 is an output: nothing reads it")
	}
	in := m.Sheets[0]
	for i, c := range in.Constants {
		read := cov.ConstantRead[0][i]
		if wantRead := c.Col == 2; read != wantRead {
			t.Errorf("Inputs constant %s read=%v", excel.CellName(int(c.Col), int(c.Row)), read)
		}
	}
}

func TestCircularReferenceFound(t *testing.T) {
	g := grid(map[string]string{"A1": "=B1+1", "B1": "=A1*2", "C1": "=C1+1", "D1": "=A1"})
	s := Scan(info("S", g), g, false)
	m := NewModel([]excel.SheetInfo{s.Info}, []*Sheet{s}, nil)
	gr := m.Graph()
	steps := gr.Steps()
	order, cycles, err := gr.CellOrder(steps, 1000)
	if err != nil {
		t.Fatal(err)
	}
	if len(order) != 4 {
		t.Errorf("order has %d cells", len(order))
	}
	var found []string
	for _, c := range cycles {
		var cells []string
		for _, cr := range c {
			cells = append(cells, excel.CellName(int(cr.Cell().Col), 1))
		}
		slices.Sort(cells)
		found = append(found, strings.Join(cells, "+"))
	}
	slices.Sort(found)
	if want := []string{"A1+B1", "C1"}; !slices.Equal(found, want) {
		t.Errorf("cycles %v, want %v", found, want)
	}
	last := order[len(order)-1].Cell()
	if last.Col != 4 {
		t.Errorf("D1 reads the A1/B1 cycle and should come last, got col %d", last.Col)
	}
}

func TestCellOrderBudget(t *testing.T) {
	cells := map[string]string{}
	for row := 1; row <= 200; row++ {
		cells["A"+itoa(row)] = "=SUM($B$1:$B$200)"
		cells["B"+itoa(row)] = "=" + itoa(row)
	}
	g := grid(cells)
	s := Scan(info("S", g), g, false)
	m := NewModel([]excel.SheetInfo{s.Info}, []*Sheet{s}, nil)
	gr := m.Graph()
	if _, _, err := gr.CellOrder(gr.Steps(), 50); err != ErrBudget {
		t.Errorf("err = %v, want ErrBudget", err)
	}
	// The same absolute range is expanded once, not once per cell.
	if _, _, err := gr.CellOrder(gr.Steps(), 1000); err != nil {
		t.Errorf("memoised ranges should fit the budget: %v", err)
	}
}

func TestFingerprintGroupsTemplateSheets(t *testing.T) {
	mk := func(name, src, label string) *Sheet {
		g := grid(map[string]string{"A1": label, "B2": "=" + src + "!B2*2", "B3": "=" + src + "!B3*2", "C2": `="x"&B2`})
		return Scan(info(name, g), g, false)
	}
	a, b, c := mk("North", "Rates", "north"), mk("South", "Real", "south"), mk("Odd", "Rates", "odd")
	c.Formulas[0].Pattern = c.Patterns.Intern("=Rates!B2*3", 2, 2)
	m := NewModel([]excel.SheetInfo{a.Info, b.Info, c.Info}, []*Sheet{a, b, c}, nil)
	groups := m.TemplateGroups()
	if len(groups) != 1 || !slices.Equal(groups[0], []string{"North", "South"}) {
		t.Errorf("groups %v", groups)
	}
}

func TestUDFsAndUnknownNames(t *testing.T) {
	g := grid(map[string]string{"A1": "=_xll.Spline(B1)", "A2": "=_xll.Spline(B2)", "A3": "=missing*2"})
	s := Scan(info("S", g), g, false)
	m := NewModel([]excel.SheetInfo{s.Info}, []*Sheet{s}, nil)
	udfs := m.UDFs()
	if len(udfs) != 1 || udfs[0].Name != "Spline" || udfs[0].Source != "xll" || udfs[0].Cells != 2 {
		t.Errorf("udfs %+v", udfs)
	}
	if unk := m.UnknownNames(); unk["missing"] != 1 {
		t.Errorf("unknown %v", unk)
	}
}

// Ported from v1's family renderer tests: the same advisories, now attached
// to patterns.

func TestAdvisoryRefError(t *testing.T) {
	adv := strings.Join(Advisories(ParseFormula("=#REF!+B2", 1, 1)), "\n")
	if !strings.Contains(adv, "#REF!") || !strings.Contains(adv, "excel_find") {
		t.Errorf("expected #REF! advisory naming excel_find; got:\n%s", adv)
	}
}

func TestAdvisoryOffsetVolatile(t *testing.T) {
	adv := strings.Join(Advisories(ParseFormula("=SUM(OFFSET(A1,0,0))", 2, 2)), "\n")
	if !strings.Contains(adv, "volatile") || !strings.Contains(adv, "source=saved") {
		t.Errorf("expected OFFSET volatile advisory; got:\n%s", adv)
	}
}

func TestAdvisoryColumnOffsetHorizon(t *testing.T) {
	adv := strings.Join(Advisories(ParseFormula("=PRODUCT(1+B5:OFFSET(B5,0,COLUMN(B5)-40))^(1/(COLUMN(B5)-39))-1", 40, 5)), "\n")
	for _, want := range []string{"COLUMN()", "volatile"} {
		if !strings.Contains(adv, want) {
			t.Errorf("expected %q in advisories:\n%s", want, adv)
		}
	}
}

func TestAdvisoryNoneForPlainSum(t *testing.T) {
	if adv := Advisories(ParseFormula("=SUM(A1:A10)", 2, 11)); len(adv) != 0 {
		t.Errorf("unexpected advisories %v", adv)
	}
}
