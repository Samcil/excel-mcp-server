package exceledit

import (
	"fmt"
	"path/filepath"
	"slices"
	"strings"
	"sync"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestWriteOps(t *testing.T) {
	tests := []struct {
		name    string
		args    map[string]any
		check   string // range on Sheet1 to compare
		want    []string
		outputs []string
	}{
		{
			name:    "set from a single cell",
			args:    map[string]any{"range": "E1", "values": []any{[]any{"a", 1, true}, []any{nil, 2.5, "=E2*2"}}},
			check:   "E1:G2",
			want:    []string{"a", "1", "TRUE", "", "2.5", "=E2*2"},
			outputs: []string{"Sheet1!E1:G2", "=E2*2"},
		},
		{
			name:  "set filling a range exactly",
			args:  map[string]any{"range": "D1:D2", "values": []any{[]any{"h"}, []any{7}}},
			check: "D1:D2",
			want:  []string{"h", "7"},
		},
		{
			name:  "integers stay exact",
			args:  map[string]any{"range": "D1", "values": []any{[]any{4294967297, 123456789012, 0.1}}},
			check: "D1:F1",
			want:  []string{"4294967297", "123456789012", "0.1"},
		},
		{
			name:    "append below the data",
			args:    map[string]any{"op": "append", "values": []any{[]any{50, "=A5*2", "row5"}}},
			check:   "A1:C5",
			want:    []string{"x", "double", "label", "20", "=A2*2", "row2", "30", "=A3*2", "row3", "40", "=A4*2", "row4", "50", "=A5*2", "row5"},
			outputs: []string{"Appended 1 rows at Sheet1!A5:C5"},
		},
		{
			name:  "insert rows by row numbers",
			args:  map[string]any{"op": "insert_rows", "range": "3:4"},
			check: "A2:B6",
			want:  []string{"20", "=A2*2", "", "", "", "", "30", "=A5*2", "40", "=A6*2"},
		},
		{
			name:    "delete the shared master's row keeps the group",
			args:    map[string]any{"op": "delete_rows", "range": "A2"},
			check:   "A2:B3",
			want:    []string{"30", "=A2*2", "40", "=A3*2"},
			outputs: []string{"Deleted rows 2:2", "(3 non-empty cells)"},
		},
		{
			name:  "insert columns by letters",
			args:  map[string]any{"op": "insert_cols", "range": "A"},
			check: "A2:C2",
			want:  []string{"", "20", "=B2*2"},
		},
		{
			name:  "delete a column",
			args:  map[string]any{"op": "delete_cols", "range": "C:C"},
			check: "A2:C2",
			want:  []string{"20", "=A2*2", ""},
		},
		{
			name:    "clear contents",
			args:    map[string]any{"op": "clear", "range": "B2:C3"},
			check:   "A2:C4",
			want:    []string{"20", "", "", "30", "", "", "40", "=A4*2", "row4"},
			outputs: []string{"(4 non-empty cells)"},
		},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			h := newHarness(t)
			path := fixture(t, nil)
			args := map[string]any{"path": path, "sheet": "Sheet1"}
			for k, v := range tt.args {
				args[k] = v
			}
			out := h.ok("excel_write", args)
			mustContain(t, out, tt.outputs...)
			if got := cells(t, path, "Sheet1", tt.check); !slices.Equal(got, tt.want) {
				t.Errorf("%s = %q\nwant %q\noutput:\n%s", tt.check, got, tt.want, out)
			}
		})
	}
}

func TestClearFormats(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, func(f *excelize.File) {
		bold, _ := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
		_ = f.SetCellStyle("Sheet1", "C2", "C2", bold)
	})
	h.ok("excel_write", map[string]any{"path": path, "range": "Sheet1!C2", "op": "clear", "formats": true})
	f, _ := excelize.OpenFile(path)
	defer f.Close()
	if id, _ := f.GetCellStyle("Sheet1", "C2"); id != 0 {
		t.Errorf("C2 style = %d after clearing formats, want 0", id)
	}
}

func tableFixture(t *testing.T, below string) string {
	return fixture(t, func(f *excelize.File) {
		if err := f.AddTable("Sheet1", &excelize.Table{Range: "A1:C4", Name: "Data", StyleName: "TableStyleLight9"}); err != nil {
			t.Fatal(err)
		}
		if below != "" {
			_ = f.SetCellValue("Sheet1", below, "in the way")
		}
	})
}

func TestAppendToTable(t *testing.T) {
	h := newHarness(t)
	path := tableFixture(t, "")
	out := h.ok("excel_write", map[string]any{"path": path, "op": "append", "table": "data",
		"values": []any{[]any{50, "=A5*2", "row5"}, []any{60, "=A6*2", "row6"}}})
	mustContain(t, out, "table Data", "now covers A1:C6", "=A6*2")
	f, _ := excelize.OpenFile(path)
	defer f.Close()
	tables, _ := f.GetTables("Sheet1")
	if len(tables) != 1 || tables[0].Range != "A1:C6" || tables[0].StyleName != "TableStyleLight9" {
		t.Errorf("table after append = %+v", tables)
	}
	if got := cells(t, path, "Sheet1", "A6:C6"); !slices.Equal(got, []string{"60", "=A6*2", "row6"}) {
		t.Errorf("A6:C6 = %q", got)
	}
}

func TestAppendToTableRefusesToOverwrite(t *testing.T) {
	h := newHarness(t)
	path := tableFixture(t, "B5")
	text, isErr := h.call("excel_write", map[string]any{"path": path, "op": "append", "table": "Data", "values": []any{[]any{1}}})
	if !isErr {
		t.Fatalf("append over data below a table succeeded: %s", text)
	}
	mustContain(t, text, "already holds 1 non-empty cells", "op=insert_rows range=5:5")
	if got := cells(t, path, "Sheet1", "B5"); got[0] != "in the way" {
		t.Errorf("B5 = %q; a failed call must not change the file", got[0])
	}
}

func TestWriteArgumentErrors(t *testing.T) {
	path := fixture(t, nil)
	tests := []struct {
		args map[string]any
		want string
	}{
		{map[string]any{"sheet": "Sheet1", "range": "A1"}, "op=set needs values (the rows to write)"},
		{map[string]any{"sheet": "Sheet1", "values": []any{[]any{1}}}, "op=set needs range"},
		{map[string]any{"op": "append", "values": []any{[]any{1}}}, "op=append needs sheet"},
		{map[string]any{"op": "delete_rows", "sheet": "Sheet1"}, "op=delete_rows needs range"},
		{map[string]any{"op": "delete_rows", "sheet": "Sheet1", "range": "2:3", "values": []any{[]any{1}}}, "op=delete_rows does not take values"},
		{map[string]any{"op": "bogus"}, "op must be one of set, append"},
		{map[string]any{"sheet": "Sheet1", "range": "A1", "values": []any{[]any{map[string]any{"a": 1}}}}, "values[0][0]"},
		{map[string]any{"sheet": "Sheet1", "range": "A1:B2", "values": []any{[]any{1}}}, "values are 1 rows × 1 columns but range A1:B2 is 2 × 2"},
		{map[string]any{"sheet": "Nope", "range": "A1", "values": []any{[]any{1}}}, `"Nope"`},
		{map[string]any{"sheet": "Sheet1", "range": "A1", "values": []any{[]any{1}}, "colour": 1}, `unknown argument "colour"`},
	}
	for _, tt := range tests {
		t.Run(tt.want, func(t *testing.T) {
			h := newHarness(t)
			tt.args["path"] = path
			text, isErr := h.call("excel_write", tt.args)
			if !isErr {
				t.Fatalf("expected an error, got: %s", text)
			}
			mustContain(t, text, tt.want)
		})
	}
}

// TestAppendAfterInsertRowsKeepsLastRow: excelize does not move a sheet's
// <dimension> when rows are inserted, so append used to land on the last
// real row and overwrite it.
func TestAppendAfterInsertRowsKeepsLastRow(t *testing.T) {
	f := excelize.NewFile()
	for r := 1; r <= 10; r++ {
		_ = f.SetSheetRow("Sheet1", fmt.Sprintf("A%d", r), &[]any{fmt.Sprintf("r%d", r), r})
	}
	_ = f.SetSheetDimension("Sheet1", "A1:B10") // what Excel records
	path := filepath.Join(t.TempDir(), "dim.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()

	h := newHarness(t)
	h.ok("excel_write", map[string]any{"path": path, "sheet": "Sheet1", "op": "insert_rows", "range": "5:5"})
	h.ok("excel_write", map[string]any{"path": path, "sheet": "Sheet1", "op": "append", "values": []any{[]any{"NEW", 99}}})
	got := cells(t, path, "Sheet1", "A10:A12")
	if want := []string{"r9", "r10", "NEW"}; !slices.Equal(got, want) {
		t.Errorf("A10:A12 after insert then append = %q, want %q", got, want)
	}
	read := h.ok("excel_read", map[string]any{"path": path, "sheet": "Sheet1"})
	mustContain(t, read, "r10", "NEW")
}

// TestConcurrentAppendsKeepEveryRow: the store serialises edits per file, so
// parallel appends must neither collide nor lose rows.
func TestConcurrentAppendsKeepEveryRow(t *testing.T) {
	h := newHarness(t)
	path := fixture(t, nil)
	const n = 12
	var wg sync.WaitGroup
	for i := range n {
		wg.Add(1)
		go func() {
			defer wg.Done()
			if text, isErr := h.call("excel_write", map[string]any{"path": path, "sheet": "Sheet1", "op": "append",
				"values": []any{[]any{fmt.Sprintf("item%02d", i)}}}); isErr {
				t.Errorf("append %d: %s", i, text)
			}
		}()
	}
	wg.Wait()
	got := cells(t, path, "Sheet1", fmt.Sprintf("A5:A%d", 4+n))
	slices.Sort(got)
	for i := range n {
		if want := fmt.Sprintf("item%02d", i); got[i] != want {
			t.Fatalf("after %d concurrent appends A5:A%d sorted = %q", n, 4+n, got)
		}
	}
}

// TestFormulaOverConstantDropsOldValue: excelize keeps a cell's cached value
// when a formula is set on it, so the read-back showed the old constant as
// the new formula's result.
func TestFormulaOverConstantDropsOldValue(t *testing.T) {
	f := excelize.NewFile()
	_ = f.SetCellValue("Sheet1", "A2", 3)
	_ = f.SetCellValue("Sheet1", "B2", 7)
	path := filepath.Join(t.TempDir(), "stale.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	f.Close()
	h := newHarness(t)
	out := h.ok("excel_write", map[string]any{"path": path, "sheet": "Sheet1", "range": "B2", "values": []any{[]any{"=A2*100"}}})
	mustContain(t, out, "no value until the workbook is recalculated")
	if strings.Contains(out, "→ 7") {
		t.Errorf("read-back shows the old constant as the formula's value:\n%s", out)
	}
	read := h.ok("excel_read", map[string]any{"path": path, "sheet": "Sheet1", "range": "A2:B2"})
	if strings.Contains(read, "7") {
		t.Errorf("excel_read still shows the old constant:\n%s", read)
	}
	g, _ := excelize.OpenFile(path)
	defer g.Close()
	if props, err := g.GetCalcProps(); err != nil || props.FullCalcOnLoad == nil || !*props.FullCalcOnLoad {
		t.Errorf("calcPr fullCalcOnLoad not set after writing a formula: %+v %v", props, err)
	}
}
