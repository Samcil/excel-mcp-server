package render

import (
	"bytes"
	"image"
	"image/color"
	"testing"

	"office-mcp/internal/excel"
)

func TestFormulaReach(t *testing.T) {
	cases := []struct {
		f               string
		sheet, workbook bool
	}{
		{"=A1+B2", false, false},
		{"=SUM(Data!A1:A9)", true, false},
		{"='My Sheet'!B2*2", true, false},
		{`="Total!"&A1`, false, false}, // "!" inside a string literal
		{"=[1]Rates!$C$4", true, true},
		{"='[2]Curve 2025'!A1", true, true},
		{`='C:\models\[Book.xlsx]Inputs'!A1`, true, true},
		{"=Table1[[#This Row],[Amount]]*Rates!A1", true, false},
		{"=Table1[2024]", false, false},
	}
	for _, c := range cases {
		s, w := formulaReach(c.f)
		if s != c.sheet || w != c.workbook {
			t.Errorf("formulaReach(%q) = %v,%v; want %v,%v", c.f, s, w, c.sheet, c.workbook)
		}
	}
}

func TestClassify(t *testing.T) {
	cases := []struct {
		c    excel.Cell
		want Class
	}{
		{excel.Cell{}, Empty},
		{excel.Cell{Kind: excel.Text, Value: "Label"}, Label},
		{excel.Cell{Kind: excel.Number, Value: "1"}, Input},
		{excel.Cell{Kind: excel.Bool, Value: "TRUE"}, Input},
		{excel.Cell{Kind: excel.Date, Value: "2026-01-30"}, DateInput},
		{excel.Cell{Kind: excel.Number, Value: "2", Formula: "=A1*2"}, Formula},
		{excel.Cell{Formula: `=IF(A1,"","")`}, Formula}, // evaluated to "": still a formula
		{excel.Cell{Kind: excel.Number, Formula: "=AA!B2"}, CrossSheet},
		{excel.Cell{Kind: excel.Number, Formula: "=[3]X!B2"}, External},
		{excel.Cell{Kind: excel.Error, Value: "#REF!", Formula: "=[3]X!B2"}, Error},
		{excel.Cell{Kind: excel.Error, Value: "#N/A"}, Error},
	}
	for _, c := range cases {
		if got := Classify(&c.c); got != c.want {
			t.Errorf("Classify(%+v) = %v, want %v", c.c, got, c.want)
		}
	}
}

func TestClassifierResolvesNamesTablesAndSelfSheet(t *testing.T) {
	names := []excel.DefinedName{
		{Name: "TaxRate", RefersTo: "Inputs!$B$5"},
		{Name: "LocalParam", Scope: "Projection", RefersTo: "Projection!$A$1"},
		{Name: "LocalParam", RefersTo: "Inputs!$B$2"}, // shadowed by sheet-scoped LocalParam
		{Name: "NetRate", RefersTo: "=1-TaxRate"},     // transitive cross-sheet via TaxRate
		{Name: "ExtCurve", RefersTo: "=[1]Rates!$A$1:$A$10"},
		{Name: "OtherLocal", Scope: "OtherSheet", RefersTo: "Inputs!$C$1"}, // out of scope
	}
	sheets := []excel.SheetInfo{
		{Name: "Inputs", Tables: []excel.Table{{Name: "Assumptions", Range: "A1:C7"}}},
		{Name: "Projection", Tables: []excel.Table{{Name: "ProjTable", Range: "A1:G11"}}},
	}
	cl := NewClassifier("Projection", names, sheets)
	cases := []struct {
		name    string
		formula string
		want    Class
	}{
		{"plain same-sheet", "=B2*2", Formula},
		{"explicit self-sheet qualifier", "=Projection!B2*2", Formula},
		{"quoted self-sheet qualifier", "='Projection'!B2*2", Formula},
		{"explicit other sheet", "=Inputs!$B$4*B2", CrossSheet},
		{"cross-sheet via defined name", "=C2*TaxRate", CrossSheet},
		{"case-insensitive defined name", "=C2*taxrate", CrossSheet},
		{"sheet-scoped name shadows global", "=B2*LocalParam", Formula},
		{"transitive defined name", "=C2*NetRate", CrossSheet},
		{"external workbook via defined name", "=SUM(ExtCurve)", External},
		{"external beats cross-sheet", "=TaxRate+SUM(ExtCurve)", External},
		{"other-sheet table reference", "=SUM(Assumptions[Value])", CrossSheet},
		{"same-sheet table reference", "=SUM(ProjTable[Revenue])", Formula},
		{"out-of-scope name ignored", "=OtherLocal", Formula},
		{"name inside string literal ignored", `="TaxRate"&A1`, Formula},
		{"function with matching name ignored", "=TaxRate(A1)", Formula},
		{"3D sheet span counts as cross-sheet", "=SUM(Projection:Summary!B2)", CrossSheet},
	}
	for _, tc := range cases {
		cell := excel.Cell{Kind: excel.Number, Value: "1", Formula: tc.formula}
		if got := cl.Classify(&cell); got != tc.want {
			t.Errorf("%s (%q): got %v, want %v", tc.name, tc.formula, got, tc.want)
		}
	}
}

func TestAggregationRule(t *testing.T) {
	block := func(kv ...int) Counts {
		var c Counts
		for i := 0; i < len(kv); i += 2 {
			c[kv[i]] += kv[i+1]
		}
		return c
	}
	cases := []struct {
		name string
		c    Counts
		want Class
	}{
		{"all empty", block(int(Empty), 16), Empty},
		{"empty majority does not win", block(int(Empty), 15, int(Formula), 1), Formula},
		{"most common non-empty wins", block(int(Input), 3, int(Formula), 5), Formula},
		{"tie goes to the rarer class", block(int(Formula), 2, int(CrossSheet), 2), CrossSheet},
		{"one error beats everything", block(int(Formula), 99, int(Error), 1), Error},
	}
	for _, c := range cases {
		if got := c.c.Dominant(); got != c.want {
			t.Errorf("%s: Dominant = %v, want %v", c.name, got, c.want)
		}
	}
	full := block(int(Formula), 4)
	if full.Shade() != classColors[Formula] {
		t.Errorf("a full block is drawn in the pure class colour")
	}
	sparse := block(int(Formula), 1, int(Empty), 99)
	if s := sparse.Shade(); s == classColors[Formula] || s == classColors[Empty] {
		t.Errorf("a sparse block is washed but still visible, got %v", s)
	}
	errs := block(int(Error), 1, int(Empty), 99)
	if errs.Shade() != classColors[Error] {
		t.Errorf("errors are never washed")
	}
}

// gridOf builds a grid over rng from a map of A1 names to cells.
func gridOf(rng string, cells map[string]excel.Cell) *excel.Grid {
	g := excel.NewGrid(excel.MustParseRect(rng))
	for name, c := range cells {
		col, row, _ := excel.ParseCell(name)
		*g.At(col, row) = c
	}
	return g
}

func pixel(img *image.RGBA, x, y int) color.RGBA { return img.RGBAAt(x, y) }

func TestLayoutSmallSheetPixels(t *testing.T) {
	g := gridOf("A1:F8", map[string]excel.Cell{
		"A1": {Kind: excel.Text, Value: "Inputs and results"},
		"A2": {Kind: excel.Text, Value: "rate"}, "B2": {Kind: excel.Number, Value: "0.0219745"},
		"A3": {Kind: excel.Text, Value: "start"}, "B3": {Kind: excel.Date, Value: "2026-01-30"},
		"C2": {Kind: excel.Number, Value: "4", Formula: "=B2*2"},
		"D2": {Kind: excel.Number, Value: "5", Formula: "=Data!A1"},
		"E2": {Kind: excel.Number, Value: "6", Formula: "=[1]Ext!A1"},
		"F2": {Kind: excel.Error, Value: "#DIV/0!", Formula: "=1/0"},
		"B5": {Kind: excel.Text, Value: "merged"},
	})
	app := &excel.Appearance{
		Rect: g.Rect, Merges: []excel.Rect{excel.MustParseRect("B5:C6")}, FrozenRows: 1,
		ColWidths: []float64{9, 9, 9, 0, 9, 9}, RowHeights: []float64{15, 15, 15, 15, 15, 15, 15, 15},
	}
	res := Layout(g, app, LayoutOptions{Title: "S!A1:F8", Regions: []Region{{Kind: "table", Name: "T1", Rect: excel.MustParseRect("A7:F8")}}})
	writeLook(t, "unit-layout-small.png", mustPNG(t, res.Image))
	if res.RowsPerPixel != 1 || res.ColsPerPixel != 1 || !res.TextShown {
		t.Fatalf("a small sheet should be drawn cell by cell with text: %+v", res)
	}
	want := Counts{Empty: 38, Label: 4, Input: 1, DateInput: 1, Formula: 1, CrossSheet: 1, External: 1, Error: 1}
	if res.Counts != want {
		t.Errorf("Counts = %v, want %v", res.Counts, want)
	}
	// Recover the grid origin from the geometry Layout chose.
	gutter := textWidth(faces{}.get(regular, layoutFont), "8") + pad
	at := func(col, row int) color.RGBA {
		x := gutter + (col-1)*res.CellWidth + res.CellWidth*3/4
		y := titleH + headH + (row-1)*res.CellHeight + 2
		return pixel(res.Image, x, y)
	}
	checks := map[string]Class{"B2": Input, "B3": DateInput, "C2": Formula, "D2": CrossSheet, "E2": External, "F2": Error, "C4": Empty, "C5": Label}
	for name, k := range checks {
		col, row, _ := excel.ParseCell(name)
		if got := at(col, row); got != classColors[k] {
			t.Errorf("%s pixel = %v, want %v (%v)", name, got, classColors[k], k)
		}
	}
	// The table outline, the frozen-pane dash and the hidden-column mark.
	tableTop := titleH + headH + 6*res.CellHeight
	if got := pixel(res.Image, gutter+res.CellWidth*4, tableTop); got != regionColors["table"] {
		t.Errorf("table outline pixel = %v", got)
	}
	frozenY := titleH + headH + res.CellHeight - 1
	if got := pixel(res.Image, gutter+1, frozenY); got != frozenColor {
		t.Errorf("frozen line pixel = %v", got)
	}
	if res.HiddenCols != 1 {
		t.Errorf("HiddenCols = %d, want 1", res.HiddenCols)
	}
}

func TestLayoutWholeLargeSheetFitsWithErrorsVisible(t *testing.T) {
	const rows, cols = 7160, 55
	g := excel.NewGrid(excel.Rect{Col1: 1, Row1: 1, Col2: cols, Row2: rows})
	for i := range g.Cells {
		switch c := i % cols; {
		case c == 0:
			g.Cells[i] = excel.Cell{Kind: excel.Date, Value: "2026-01-30"}
		case c < 10:
			g.Cells[i] = excel.Cell{Kind: excel.Number, Value: "1.5"}
		case c < 40:
			g.Cells[i] = excel.Cell{Kind: excel.Number, Value: "2", Formula: "=B1*2"}
		}
	}
	errRow, errCol := 5001, 20
	*g.At(errCol, errRow) = excel.Cell{Kind: excel.Error, Value: "#N/A", Formula: "=NA()"}
	res := Layout(g, nil, LayoutOptions{})
	b := res.Image.Bounds()
	if max(b.Dx(), b.Dy()) > 2000 {
		t.Fatalf("image %v exceeds 2000 px", b.Size())
	}
	if res.RowsPerPixel != 4 || res.ColsPerPixel != 1 {
		t.Fatalf("scale = %s, want 4 rows per pixel", res.Scale())
	}
	gutter := textWidth(faces{}.get(regular, layoutFont), "7160") + pad
	x := gutter + (errCol-1)*res.CellWidth + res.CellWidth/2
	y := titleH + headH + (errRow-1)/res.RowsPerPixel
	if got := pixel(res.Image, x, y); got != classColors[Error] {
		t.Errorf("the one error among 393,800 cells is not visible: pixel %v", got)
	}
	if got := pixel(res.Image, x, y+3); got != classColors[Formula] {
		t.Errorf("formula block pixel = %v", got)
	}
	writeLook(t, "unit-layout-large.png", mustPNG(t, res.Image))
	again := Layout(g, nil, LayoutOptions{})
	if !bytes.Equal(res.Image.Pix, again.Image.Pix) {
		t.Error("layout is not deterministic")
	}
}

func TestAppearancePixels(t *testing.T) {
	r := excel.MustParseRect("A1:C3")
	g := gridOf("A1:C3", map[string]excel.Cell{
		"A1": {Kind: excel.Text, Value: "A long heading that spills over", Display: "A long heading that spills over"},
		"B2": {Kind: excel.Number, Value: "0.0219745", Display: "2.20%"},
		"C3": {Kind: excel.Number, Value: "123456789.123", Display: "123456789.123"},
	})
	plain := excel.CellFormat{HAlign: "general", VAlign: "bottom", FontSize: 11}
	filled := plain
	filled.Fill = "#FFFF00"
	filled.Bold = true
	filled.Borders[3] = excel.Edge{Style: "medium", Color: "#FF0000"}
	app := &excel.Appearance{
		Rect: r, ColWidths: []float64{9.140625, 9.140625, 5}, RowHeights: []float64{15, 20, 15},
		Formats: []excel.CellFormat{plain, filled}, Styles: []uint32{0, 0, 0, 0, 1, 0, 0, 0, 0},
		ShowGridlines: true,
	}
	if got := FitAppearance(app, 2000); got != r {
		t.Errorf("FitAppearance = %s", got)
	}
	img := Appearance(g, app, AppearanceOptions{})
	writeLook(t, "unit-appearance.png", mustPNG(t, img))
	x0 := appGutter(faces{}, 3)
	colB := x0 + ColumnPixels(9.140625)
	rowB := appHeadH + RowPixels(15)
	if ColumnPixels(9.140625) != 64 || RowPixels(15) != 20 {
		t.Fatalf("default cell is %dx%d px, want 64x20", ColumnPixels(9.140625), RowPixels(15))
	}
	if got := pixel(img, colB+2, rowB+2); got != rgb(0xFFFF00) {
		t.Errorf("B2 fill pixel = %v", got)
	}
	if got := pixel(img, colB+10, rowB+RowPixels(20)-1); got != rgb(0xFF0000) {
		t.Errorf("B2 bottom border pixel = %v", got)
	}
	if got := pixel(img, colB-1, appHeadH+RowPixels(15)+RowPixels(20)+5); got != sheetGridColor {
		t.Errorf("gridline pixel = %v", got)
	}
	// A1's text overflows into the empty B1: some dark ink there.
	if !hasInk(img, image.Rect(colB+2, appHeadH+1, colB+60, rowB-1)) {
		t.Error("A1's text did not overflow into B1")
	}
	// C3 is too narrow for its number: General shrinks it rather than spilling.
	colC := colB + ColumnPixels(9.140625)
	rowC := rowB + RowPixels(20)
	if hasInk(img, image.Rect(colB+2, rowC+1, colC-2, rowC+RowPixels(15)-2)) {
		t.Error("a number spilled out of its cell into B3")
	}
	if !hasInk(img, image.Rect(colC, rowC, colC+ColumnPixels(5), rowC+RowPixels(15))) {
		t.Error("C3 shows nothing")
	}
}

func TestShrinkNumber(t *testing.T) {
	face := faces{}.get(regular, 14)
	general := &excel.Cell{Kind: excel.Number, Value: "0.000012345678", Display: "1.2345678E-05"}
	if got := shrinkNumber(face, general, general.Display, 60); textWidth(face, got) > 60 || got[0] == '#' {
		t.Errorf("General number shrank to %q", got)
	}
	formatted := &excel.Cell{Kind: excel.Number, Value: "1234567", Display: "£1,234,567.00"}
	if got := shrinkNumber(face, formatted, formatted.Display, 40); got[0] != '#' {
		t.Errorf("formatted number should become ####, got %q", got)
	}
}

func TestWrapLines(t *testing.T) {
	face := faces{}.get(regular, 14)
	lines := wrapLines(face, "the quick brown fox jumps over the lazy dog", 80)
	if len(lines) < 3 {
		t.Fatalf("lines = %q", lines)
	}
	for _, l := range lines {
		if textWidth(face, l) > 80 {
			t.Errorf("line %q is wider than 80 px", l)
		}
	}
}

func hasInk(img *image.RGBA, r image.Rectangle) bool {
	r = r.Intersect(img.Rect)
	for y := r.Min.Y; y < r.Max.Y; y++ {
		for x := r.Min.X; x < r.Max.X; x++ {
			if c := img.RGBAAt(x, y); c.R < 120 && c.G < 120 && c.B < 120 {
				return true
			}
		}
	}
	return false
}

func mustPNG(t *testing.T, img image.Image) []byte {
	t.Helper()
	b, err := EncodePNG(img)
	if err != nil {
		t.Fatal(err)
	}
	return b
}
