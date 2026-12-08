package exceledit

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// twoSheets adds Sheet2 with formulas pointing at Sheet1 and a text label.
func twoSheets(f *excelize.File) {
	_, _ = f.NewSheet("Sheet2")
	_ = f.SetCellFormula("Sheet2", "A1", "Sheet1!A2+Sheet1!A3")
	_ = f.SetCellFormula("Sheet2", "A2", "SUM(Sheet1!B2:B4)")
	_ = f.SetCellValue("Sheet2", "B1", "rate 2025")
}

func TestReplacePreviewLeavesFileUntouched(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, twoSheets)
	before, _ := os.ReadFile(path)
	out := h.ok("excel_replace", map[string]any{"path": path, "find": "sheet1!", "replace": "Data!"})
	mustContain(t, out, "Preview: would replace", "in 2 cells", "Sheet2!A1", "=Data!A2+Data!A3", "Nothing was saved")
	after, _ := os.ReadFile(path)
	if !bytes.Equal(before, after) {
		t.Fatal("preview changed the file")
	}
}

func TestReplaceApply(t *testing.T) {
	tests := []struct {
		name  string
		args  map[string]any
		sheet string
		check string
		want  []string
		out   string
	}{
		{
			name:  "plain, case-insensitive, all sheets, shared group kept",
			args:  map[string]any{"find": "*2", "replace": "*3"},
			sheet: "Sheet1", check: "B2:B4",
			want: []string{"=A2*3", "=A3*3", "=A4*3"},
			out:  "Replaced",
		},
		{
			name:  "regex with capture groups",
			args:  map[string]any{"find": `Sheet1!([A-Z])(\d+)`, "replace": "Sheet1!$$${1}$$$2", "regex": true},
			sheet: "Sheet2", check: "A1",
			want: []string{"=Sheet1!$A$2+Sheet1!$A$3"},
		},
		{
			name:  "match case finds nothing",
			args:  map[string]any{"find": "sheet1", "replace": "X", "matchCase": true},
			sheet: "Sheet2", check: "A1",
			want: []string{"=Sheet1!A2+Sheet1!A3"},
			out:  "No matches",
		},
		{
			name:  "values only, within one sheet",
			args:  map[string]any{"find": "2025", "replace": "2026", "in": "values", "sheet": "Sheet2"},
			sheet: "Sheet2", check: "A1:B1",
			want: []string{"=Sheet1!A2+Sheet1!A3", "rate 2026"},
		},
		{
			name:  "range limits the change",
			args:  map[string]any{"find": "*2", "replace": "*5", "range": "Sheet1!B3:B3"},
			sheet: "Sheet1", check: "B2:B4",
			want: []string{"=A2*2", "=A3*5", "=A4*2"},
		},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			h := newHarness(t)
			path := fixture(t, twoSheets)
			args := map[string]any{"path": path, "preview": false}
			for k, v := range tt.args {
				args[k] = v
			}
			out := h.ok("excel_replace", args)
			mustContain(t, out, tt.out)
			if got := cells(t, path, tt.sheet, tt.check); !slices.Equal(got, tt.want) {
				t.Errorf("%s!%s = %q, want %q\n%s", tt.sheet, tt.check, got, tt.want, out)
			}
		})
	}
}

func TestReplaceErrors(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, nil)
	for args, want := range map[string]string{
		`{"find":"x"}`:                            "replace (the replacement",
		`{"replace":"y"}`:                         "find (the text to look for)",
		`{"find":"(","replace":"","regex":true}`:  "not a valid regular expression",
		`{"find":"a","replace":"b","in":"cells"}`: "in must be one of formulas, values, both",
	} {
		var m map[string]any
		_ = json.Unmarshal([]byte(args), &m)
		m["path"] = path
		text, isErr := h.call("excel_replace", m)
		if !isErr || !strings.Contains(text, want) {
			t.Errorf("%s: got %q (error %v), want %q", args, text, isErr, want)
		}
	}
}

func TestFormat(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, func(f *excelize.File) {
		pct, _ := f.NewStyle(&excelize.Style{NumFmt: 10})
		_ = f.SetCellStyle("Sheet1", "A2", "A2", pct)
	})
	out := h.ok("excel_format", map[string]any{"path": path, "range": "Sheet1!A1:C2",
		"style": map[string]any{
			"font":      map[string]any{"bold": true, "color": "#1F4E79"},
			"fill":      map[string]any{"color": "#FFFF00"},
			"border":    []any{map[string]any{"edge": "all", "style": "thick"}},
			"alignment": map[string]any{"horizontal": "center", "wrapText": true},
		},
		"columnWidth": 14, "rowHeight": 20})
	mustContain(t, out, "Formatted Sheet1!A1:C2", "column width 14 (A:C)", "row height 20 (1:2)")
	h.ok("excel_format", map[string]any{"path": path, "sheet": "Sheet1", "range": "B2", "numberFormat": "0.00%"})
	h.ok("excel_format", map[string]any{"path": path, "sheet": "Sheet1", "range": "A4:B4",
		"styles": []any{[]any{map[string]any{"font": map[string]any{"italic": true}}, nil}}})

	f, _ := excelize.OpenFile(path)
	defer f.Close()
	style := func(cell string) *excelize.Style {
		id, _ := f.GetCellStyle("Sheet1", cell)
		s, _ := f.GetStyle(id)
		return s
	}
	a2 := style("A2")
	if a2.Font == nil || !a2.Font.Bold || a2.Font.Color != "1F4E79" {
		t.Errorf("A2 font = %+v", a2.Font)
	}
	if a2.NumFmt != 10 {
		t.Errorf("A2 lost its 0.00%% format: NumFmt %d", a2.NumFmt)
	}
	if len(a2.Fill.Color) != 1 || a2.Fill.Color[0] != "FFFF00" || a2.Fill.Pattern != 1 {
		t.Errorf("A2 fill = %+v", a2.Fill)
	}
	if len(a2.Border) != 4 || a2.Border[0].Style != 5 {
		t.Errorf("A2 borders = %+v", a2.Border)
	}
	if a2.Alignment == nil || a2.Alignment.Horizontal != "center" || !a2.Alignment.WrapText {
		t.Errorf("A2 alignment = %+v", a2.Alignment)
	}
	b2 := style("B2")
	if b2.CustomNumFmt == nil || *b2.CustomNumFmt != "0.00%" || b2.Font == nil || !b2.Font.Bold {
		t.Errorf("B2 = numFmt %v font %+v; want 0.00%% and still bold", b2.CustomNumFmt, b2.Font)
	}
	if a4, b4 := style("A4"), style("B4"); a4.Font == nil || !a4.Font.Italic || (b4.Font != nil && b4.Font.Italic) {
		t.Errorf("per-cell styles: A4 %+v B4 %+v", a4.Font, b4.Font)
	}
	if w, _ := f.GetColWidth("Sheet1", "B"); w != 14 {
		t.Errorf("column B width = %g", w)
	}
	if ht, _ := f.GetRowHeight("Sheet1", 2); ht != 20 {
		t.Errorf("row 2 height = %g", ht)
	}
}

func TestFormatErrors(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, nil)
	tests := []struct {
		args map[string]any
		want string
	}{
		{map[string]any{"range": "Sheet1!A1"}, "nothing to do"},
		{map[string]any{"numberFormat": "0"}, "range is required"},
		{map[string]any{"range": "Sheet1!A1", "style": map[string]any{"fill": map[string]any{"color": "yellow"}}}, "style.fill.color must be a colour as #RRGGBB"},
		{map[string]any{"range": "Sheet1!A1", "style": map[string]any{"font": map[string]any{"colour": "#000000"}}}, `unknown field "colour"`},
		{map[string]any{"range": "Sheet1!A1", "style": map[string]any{"border": []any{map[string]any{"edge": "outside"}}}}, "style.border[0].edge must be one of"},
		{map[string]any{"range": "Sheet1!A1", "style": map[string]any{}}, "style is empty"},
		{map[string]any{"range": "Sheet1!A1", "style": map[string]any{"font": map[string]any{"bold": true}}, "styles": []any{}}, "not both"},
	}
	for _, tt := range tests {
		tt.args["path"] = path
		text, isErr := h.call("excel_format", tt.args)
		if !isErr || !strings.Contains(text, tt.want) {
			t.Errorf("%v: got %q, want error containing %q", tt.args, text, tt.want)
		}
	}
}

func sheetList(t *testing.T, path string) []string {
	f, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	return f.GetSheetList()
}

func TestSheetOps(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, twoSheets)
	steps := []struct {
		args  map[string]any
		order []string
		out   string
	}{
		{map[string]any{"op": "add", "name": "Notes", "before": "Sheet2"}, []string{"Sheet1", "Notes", "Sheet2"}, "Sheets: 1 Sheet1 · 2 Notes · 3 Sheet2"},
		{map[string]any{"op": "copy", "sheet": "Sheet1", "name": "Sheet1 copy"}, []string{"Sheet1", "Sheet1 copy", "Notes", "Sheet2"}, "Copied"},
		{map[string]any{"op": "move", "sheet": "Sheet2", "position": 1}, []string{"Sheet2", "Sheet1", "Sheet1 copy", "Notes"}, "position 1"},
		{map[string]any{"op": "rename", "sheet": "Sheet1", "name": "Rates 2025"}, []string{"Sheet2", "Rates 2025", "Sheet1 copy", "Notes"}, "Renamed"},
		{map[string]any{"op": "hide", "sheet": "Notes"}, []string{"Sheet2", "Rates 2025", "Sheet1 copy", "Notes"}, "Notes (hidden)"},
		{map[string]any{"op": "unhide", "sheet": "Notes"}, []string{"Sheet2", "Rates 2025", "Sheet1 copy", "Notes"}, "Unhid"},
		{map[string]any{"op": "delete", "sheet": "Notes"}, []string{"Sheet2", "Rates 2025", "Sheet1 copy"}, "Deleted sheet"},
	}
	for _, st := range steps {
		st.args["path"] = path
		out := h.ok("excel_sheet", st.args)
		mustContain(t, out, st.out)
		if got := sheetList(t, path); !slices.Equal(got, st.order) {
			t.Fatalf("after %v: sheets %q, want %q", st.args, got, st.order)
		}
	}
	if got := cells(t, path, "Sheet2", "A1:A2"); !slices.Equal(got, []string{"='Rates 2025'!A2+'Rates 2025'!A3", "=SUM('Rates 2025'!B2:B4)"}) {
		t.Errorf("formulas after rename: %q", got)
	}
	if got := cells(t, path, "Sheet1 copy", "B2:B4"); !slices.Equal(got, []string{"=A2*2", "=A3*2", "=A4*2"}) {
		t.Errorf("copied sheet formulas: %q", got)
	}
}

func TestSheetErrors(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, nil)
	for _, tt := range []struct {
		args map[string]any
		want string
	}{
		{map[string]any{"op": "copy", "sheet": "Sheet1"}, "op=copy needs name (the new sheet name)"},
		{map[string]any{"op": "rename"}, "op=rename needs sheet (the sheet to rename) and name"},
		{map[string]any{"op": "move", "sheet": "Sheet1"}, "op=move needs position"},
		{map[string]any{"op": "add", "name": "a/b"}, "which Excel does not allow"},
		{map[string]any{"op": "add", "name": "Sheet1"}, "already exists"},
		{map[string]any{"op": "delete", "sheet": "Sheet1"}, "only sheet"},
		{map[string]any{"op": "hide", "sheet": "Missing"}, "not found"},
	} {
		tt.args["path"] = path
		text, isErr := h.call("excel_sheet", tt.args)
		if !isErr || !strings.Contains(text, tt.want) {
			t.Errorf("%v: got %q, want error containing %q", tt.args, text, tt.want)
		}
	}
}

func definedNames(t *testing.T, path string) map[string]string {
	f, _ := excelize.OpenFile(path)
	defer f.Close()
	out := map[string]string{}
	for _, n := range f.GetDefinedName() {
		out[n.Scope+"/"+n.Name] = n.RefersTo
	}
	return out
}

func TestNameOps(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, nil)
	h.ok("excel_name", map[string]any{"path": path, "op": "set", "name": "rate", "refersTo": "=Sheet1!$A$2", "comment": "base rate"})
	h.ok("excel_name", map[string]any{"path": path, "op": "set", "name": "rate", "refersTo": "Sheet1!$A$3", "scope": "Sheet1"})
	if got := definedNames(t, path); got["Workbook/rate"] != "Sheet1!$A$2" || got["Sheet1/rate"] != "Sheet1!$A$3" {
		t.Fatalf("names = %v", got)
	}
	text, isErr := h.call("excel_name", map[string]any{"path": path, "op": "set", "name": "rate", "refersTo": "Sheet1!$A$4"})
	if !isErr || !strings.Contains(text, "set replace to repoint it") {
		t.Errorf("duplicate without replace: %q", text)
	}
	out := h.ok("excel_name", map[string]any{"path": path, "op": "set", "name": "rate", "refersTo": "Sheet1!$A$4", "replace": true})
	mustContain(t, out, "Repointed defined name rate")
	h.ok("excel_name", map[string]any{"path": path, "op": "delete", "name": "rate", "scope": "Sheet1"})
	if got := definedNames(t, path); len(got) != 1 || got["Workbook/rate"] != "Sheet1!$A$4" {
		t.Fatalf("names after replace and delete = %v", got)
	}
	for _, tt := range []struct {
		args map[string]any
		want string
	}{
		{map[string]any{"op": "set", "name": "x"}, "op=set needs refersTo"},
		{map[string]any{"op": "delete", "name": "nope"}, "not found"},
		{map[string]any{"op": "set", "name": "x", "refersTo": "Missing!$A$1"}, `"Missing"`},
		{map[string]any{"op": "delete", "name": "rate", "refersTo": "Sheet1!A1"}, "op=delete does not take refersTo"},
	} {
		tt.args["path"] = path
		text, isErr := h.call("excel_name", tt.args)
		if !isErr || !strings.Contains(text, tt.want) {
			t.Errorf("%v: got %q, want error containing %q", tt.args, text, tt.want)
		}
	}
}

func TestTableOps(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, nil)
	tables := func() []excelize.Table {
		f, _ := excelize.OpenFile(path)
		defer f.Close()
		ts, _ := f.GetTables("Sheet1")
		return ts
	}
	h.ok("excel_table", map[string]any{"path": path, "op": "create", "range": "Sheet1!A1:C3", "name": "Data"})
	if ts := tables(); len(ts) != 1 || ts[0].Range != "A1:C3" {
		t.Fatalf("after create: %+v", ts)
	}
	h.ok("excel_table", map[string]any{"path": path, "op": "resize", "name": "data", "range": "A1:C4"})
	if ts := tables(); len(ts) != 1 || ts[0].Range != "A1:C4" {
		t.Fatalf("after resize: %+v", ts)
	}
	text, isErr := h.call("excel_table", map[string]any{"path": path, "op": "resize", "name": "Data", "range": "A1:D4"})
	if !isErr || !strings.Contains(text, "only its last row") {
		t.Errorf("column change: %q", text)
	}
	h.ok("excel_table", map[string]any{"path": path, "op": "delete", "name": "Data"})
	if ts := tables(); len(ts) != 0 {
		t.Fatalf("after delete: %+v", ts)
	}
	if got := cells(t, path, "Sheet1", "A1:A2"); !slices.Equal(got, []string{"x", "20"}) {
		t.Errorf("cells after table delete: %q", got)
	}
	text, isErr = h.call("excel_table", map[string]any{"path": path, "op": "delete"})
	if !isErr || !strings.Contains(text, "op=delete needs name") {
		t.Errorf("missing name: %q", text)
	}
}

// TestToolSchemas checks every tool lists a schema and the documented
// shared arguments.
func TestToolSchemas(t *testing.T) {
	h := newHarness(t)
	reply := h.srv.HandleMessage(ctx, []byte(`{"jsonrpc":"2.0","id":1,"method":"tools/list"}`))
	b, _ := json.Marshal(reply)
	for _, name := range []string{"excel_create", "excel_write", "excel_replace", "excel_format", "excel_sheet", "excel_name", "excel_table", "excel_feature"} {
		if !strings.Contains(string(b), `"name":"`+name+`"`) {
			t.Errorf("%s not listed", name)
		}
	}
	if strings.Count(string(b), "Sheet name. Not needed when range is sheet-qualified") != 6 {
		t.Errorf("shared sheet argument should appear in write, replace, format, sheet, table, feature")
	}
	if !strings.Contains(string(b), "e.g. 0.00%, #,##0, yyyy-mm-dd or General") {
		t.Errorf("a comma in a description was split")
	}
}

func TestHideActiveSheetTool(t *testing.T) {
	f := excelize.NewFile()
	_, _ = f.NewSheet("Sheet2")
	path := filepath.Join(t.TempDir(), "hide.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()
	h := newHarness(t)
	out := h.ok("excel_sheet", map[string]any{"path": path, "op": "hide", "sheet": "Sheet1"})
	mustContain(t, out, "Sheet1 (hidden)")
	g, _ := excelize.OpenFile(path)
	defer g.Close()
	if v, _ := g.GetSheetVisible("Sheet1"); v {
		t.Errorf("tool reported Sheet1 hidden but it is still visible")
	}
	text, isErr := h.call("excel_sheet", map[string]any{"path": path, "op": "hide", "sheet": "Sheet2"})
	if !isErr || !strings.Contains(text, "only visible sheet") {
		t.Errorf("hiding the last visible sheet: error=%v %s", isErr, text)
	}
}

// TestWriteToNameUsesItsScope: writing to a defined name picked another
// sheet's local name whenever it was listed first.
func TestWriteToNameUsesItsScope(t *testing.T) {
	f := excelize.NewFile()
	_, _ = f.NewSheet("Sheet2")
	_ = f.SetDefinedName(&excelize.DefinedName{Name: "rate", RefersTo: "Sheet2!$B$2", Scope: "Sheet2"})
	_ = f.SetDefinedName(&excelize.DefinedName{Name: "rate", RefersTo: "Sheet1!$A$1"})
	path := filepath.Join(t.TempDir(), "names.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()
	h := newHarness(t)
	h.ok("excel_write", map[string]any{"path": path, "range": "rate", "values": []any{[]any{42}}})
	if got := cells(t, path, "Sheet1", "A1"); got[0] != "42" {
		t.Errorf("workbook-scope rate: Sheet1!A1 = %q", got[0])
	}
	h.ok("excel_write", map[string]any{"path": path, "sheet": "Sheet2", "range": "rate", "values": []any{[]any{43}}})
	if got := cells(t, path, "Sheet2", "B2"); got[0] != "43" {
		t.Errorf("Sheet2's rate: Sheet2!B2 = %q", got[0])
	}
	if got := cells(t, path, "Sheet1", "A1"); got[0] != "42" {
		t.Errorf("writing Sheet2's rate changed Sheet1!A1 to %q", got[0])
	}
}
