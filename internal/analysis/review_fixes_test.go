package analysis

import (
	"slices"
	"testing"

	"office-mcp/internal/excel"
)

func TestTableCalculatedColumnIsNotCircular(t *testing.T) {
	cells := map[string]string{"A1": "Item", "B1": "Qty", "C1": "Price", "D1": "Total"}
	for row := 2; row <= 5; row++ {
		r := itoa(row)
		cells["A"+r], cells["B"+r], cells["C"+r] = "x", r, "2"
		cells["D"+r] = "=Table1[[#This Row],[Qty]]*[@Price]"
	}
	cells["F1"] = "=SUM(Table1[Total])"
	g := grid(cells)
	in := info("S", g)
	in.Tables = []excel.Table{{Name: "Table1", Range: "A1:D5", Columns: []string{"Item", "Qty", "Price", "Total"}}}
	s := Scan(in, g, false)
	m := NewModel([]excel.SheetInfo{in}, []*Sheet{s}, nil)
	gr := m.Graph()
	steps := gr.Steps()
	for _, st := range steps {
		if st.Recurrent {
			t.Errorf("calculated column flagged recurrent: %+v", st)
		}
	}
	if _, cycles, err := gr.CellOrder(steps, 1000); err != nil || len(cycles) != 0 {
		t.Errorf("cycles %v err %v", cycles, err)
	}
	d3 := s.Formulas[slices.IndexFunc(s.Formulas, func(c FormulaCell) bool { return c.Col == 4 && c.Row == 3 })]
	var got []string
	for _, a := range m.AreasAt(s, s.Patterns.Get(d3.Pattern), 4, 3) {
		got = append(got, a.String())
	}
	if want := []string{"S!B3", "S!C3"}; !slices.Equal(got, want) {
		t.Errorf("D3 reads %v, want %v", got, want)
	}
	f1 := s.Formulas[0]
	if a := m.AreasAt(s, s.Patterns.Get(f1.Pattern), 6, 1); len(a) != 1 || a[0].String() != "S!D2:D5" {
		t.Errorf("SUM(Table1[Total]) reads %v", a)
	}
}

func TestThreeDReferencesExpand(t *testing.T) {
	mk := func(name string, cells map[string]string) *Sheet {
		g := grid(cells)
		return Scan(info(name, g), g, false)
	}
	jan, feb, mar := mk("Jan", map[string]string{"A1": "1"}), mk("Feb", map[string]string{"A1": "2"}), mk("Mar", map[string]string{"A1": "3"})
	sum := mk("Sum", map[string]string{"A1": "=SUM(Jan:Feb!A1)"})
	sheets := []*Sheet{jan, feb, mar, sum}
	infos := []excel.SheetInfo{jan.Info, feb.Info, mar.Info, sum.Info}
	m := NewModel(infos, sheets, []excel.DefinedName{{Name: "q1", RefersTo: "Jan:Mar!$A$1"}})
	var edges []string
	for _, e := range m.SheetEdges() {
		edges = append(edges, e.From+"->"+e.To)
	}
	slices.Sort(edges)
	if want := []string{"Sum->Feb", "Sum->Jan"}; !slices.Equal(edges, want) {
		t.Errorf("edges %v, want %v", edges, want)
	}
	if n := m.Names.List[0]; n.Status != NameOK || len(n.Areas) != 3 {
		t.Errorf("3-D name: %s %v %s", n.Status, n.Areas, n.Detail)
	}
	cov := m.Graph().Coverage(nil)
	if !cov.ConstantRead[0][0] || !cov.ConstantRead[1][0] || cov.ConstantRead[2][0] {
		t.Errorf("coverage of Jan/Feb/Mar A1: %v %v %v", cov.ConstantRead[0], cov.ConstantRead[1], cov.ConstantRead[2])
	}
}

func TestNestedNamesResolve(t *testing.T) {
	g := grid(map[string]string{"A1": "10", "B1": "=Nested+1"})
	s := Scan(info("S", g), g, false)
	m := NewModel([]excel.SheetInfo{s.Info}, []*Sheet{s}, []excel.DefinedName{
		{Name: "Tot", RefersTo: "S!$A$1"}, {Name: "Nested", RefersTo: "Tot*2"}, {Name: "Loop", RefersTo: "Loop+1"},
	})
	areas := m.AreasAt(s, s.Patterns.Get(s.Formulas[0].Pattern), 2, 1)
	if len(areas) != 1 || areas[0].String() != "S!A1" {
		t.Errorf("Nested should resolve through Tot to S!A1, got %v", areas)
	}
	if n := m.Names.Lookup("Loop", "S", ""); n == nil || len(n.Areas) != 0 {
		t.Errorf("self-referencing name: %+v", n)
	}
}

func TestLexerEdgeCases(t *testing.T) {
	if p := ParseFormula("=[0]!Local+1", 1, 1); len(p.Books) != 0 || len(p.Names) != 1 || p.Names[0].Book != "" {
		t.Errorf("[0] is this workbook: books %v names %+v", p.Books, p.Names)
	}
	if p := ParseFormula("=Table1[Col'[x]+A1", 2, 2); len(p.Refs) != 1 {
		t.Errorf("escaped bracket swallowed the rest: %d refs", len(p.Refs))
	}
}
