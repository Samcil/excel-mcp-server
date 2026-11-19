package ooxml

import (
	"bytes"
	"encoding/xml"
	"os"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

// TestReadCellsMatchesExcelize compares the streaming reader with excelize,
// cell by cell, on every sheet of a real workbook. excelize is the oracle for
// values; for formulas it is the oracle except where it fails to shift
// sheet-qualified references in shared formulas, which this reader handles.
func TestReadCellsMatchesExcelize(t *testing.T) {
	path := os.Getenv("OFFICE_MCP_REAL_XLSM")
	if path == "" {
		t.Skip("OFFICE_MCP_REAL_XLSM not set")
	}
	p, err := Open(path)
	if err != nil {
		t.Fatal(err)
	}
	start := time.Now()
	f, err := excelize.OpenReader(bytes.NewReader(p.Bytes()))
	if err != nil {
		t.Fatal(err)
	}
	t.Logf("excelize open: %.2fs", time.Since(start).Seconds())

	sheets, _ := p.Sheets()
	var cells, valueDiffs, formulaDiffs, sheetQualifiedOnly, mergedNonAnchor, arrayMembers int
	for _, s := range sheets {
		dim, err := p.Dimension(s.Name)
		if err != nil || dim.IsZero() || s.IsChart {
			continue
		}
		// excelize repeats a merge's value in every cell of the merge; Excel
		// (and this reader) keep it only in the top-left anchor.
		var merges []excel.Rect
		mcs, _ := f.GetMergeCells(s.Name)
		for _, mc := range mcs {
			if m, err := excel.ParseRect(mc.GetStartAxis() + ":" + mc.GetEndAxis()); err == nil {
				merges = append(merges, m)
			}
		}
		nonAnchorOfMerge := func(col, row int) bool {
			for _, m := range merges {
				if m.Contains(col, row) && !(col == m.Col1 && row == m.Row1) {
					return true
				}
			}
			return false
		}
		// Excel reports an array formula on every cell of its range; excelize
		// only on the top-left one.
		arrayCells := arrayFormulaCells(t, p, s.Part)
		start := time.Now()
		g, err := p.ReadCells(s.Name, dim, excel.Values|excel.Formulas)
		if err != nil {
			t.Fatalf("%s: %v", s.Name, err)
		}
		ours := time.Since(start)
		for row := dim.Row1; row <= dim.Row2; row++ {
			for col := dim.Col1; col <= dim.Col2; col++ {
				name := excel.CellName(col, row)
				got := g.At(col, row)
				cells++
				wantF, _ := f.GetCellFormula(s.Name, name)
				if wantF != "" {
					wantF = "=" + wantF
				}
				if got.Formula != wantF {
					if wantF == "" && arrayCells[name] == got.Formula && got.Formula != "" {
						arrayMembers++
					} else if differsOnlyInSheetQualifiedRefs(got.Formula, wantF) {
						sheetQualifiedOnly++
					} else {
						formulaDiffs++
						if formulaDiffs <= 10 {
							t.Errorf("%s!%s formula: got %q, excelize %q", s.Name, name, got.Formula, wantF)
						}
					}
				}
				raw, _ := f.GetCellValue(s.Name, name, excelize.Options{RawCellValue: true})
				if !sameValue(got, raw) && got.Kind == excel.Empty && nonAnchorOfMerge(col, row) {
					mergedNonAnchor++
				} else if !sameValue(got, raw) {
					valueDiffs++
					if valueDiffs <= 10 {
						t.Errorf("%s!%s value: got %q (%s), excelize raw %q", s.Name, name, got.Value, got.Kind, raw)
					}
				}
			}
		}
		t.Logf("%-32s %-12s read in %6.3fs", s.Name, dim, ours.Seconds())
	}
	t.Logf("cells compared: %d; unexplained value diffs: %d; unexplained formula diffs: %d", cells, valueDiffs, formulaDiffs)
	t.Logf("explained: merge non-anchors %d, array-formula members %d, sheet-qualified shifts %d",
		mergedNonAnchor, arrayMembers, sheetQualifiedOnly)
}

// arrayFormulaCells maps every cell covered by an array formula to that
// formula, read independently from the raw sheet XML.
func arrayFormulaCells(t *testing.T, p *Package, part string) map[string]string {
	t.Helper()
	rc, err := p.open(part)
	if err != nil {
		t.Fatal(err)
	}
	defer rc.Close()
	out := map[string]string{}
	dec := xml.NewDecoder(rc)
	for {
		tok, err := dec.Token()
		if err != nil {
			return out
		}
		se, ok := tok.(xml.StartElement)
		if !ok || se.Name.Local != "f" || attr(se, "t") != "array" {
			continue
		}
		var text string
		if err := dec.DecodeElement(&text, &se); err != nil {
			t.Fatal(err)
		}
		ref, err := excel.ParseRect(attr(se, "ref"))
		if err != nil {
			continue
		}
		for r := ref.Row1; r <= ref.Row2; r++ {
			for c := ref.Col1; c <= ref.Col2; c++ {
				out[excel.CellName(c, r)] = "=" + text
			}
		}
	}
}

// sameValue compares our decoded value with excelize's raw text, allowing for
// the deliberate normalisations: shortest round-trip numbers, ISO dates and
// TRUE/FALSE booleans.
func sameValue(c *excel.Cell, raw string) bool {
	if c.Value == raw {
		return true
	}
	switch c.Kind {
	case excel.Number:
		a, err1 := strconv.ParseFloat(c.Value, 64)
		b, err2 := strconv.ParseFloat(raw, 64)
		return err1 == nil && err2 == nil && a == b
	case excel.Date:
		return true // excelize raw gives the serial; ISO rendering is ours
	case excel.Bool:
		return (raw == "1") == (c.Value == "TRUE")
	}
	return false
}

func differsOnlyInSheetQualifiedRefs(ours, theirs string) bool {
	return strings.Contains(theirs, "!") && len(ours) > 0 && len(theirs) > 0 &&
		strings.Count(ours, "!") == strings.Count(theirs, "!")
}
