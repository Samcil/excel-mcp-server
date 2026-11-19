package analysis

import (
	"regexp"
	"strings"

	"office-mcp/internal/excel"
)

// tableInfo is an Excel Table: its area (header row included) and columns.
type tableInfo struct {
	Area    Area
	Columns []string
}

var structuredItem = regexp.MustCompile(`\[([^\[\]]*)\]`)

// tableAreaOver resolves a structured reference for every cell of block on
// sheet: the named columns (or all), and the rows its specifiers select, with
// [#This Row] and [@Col] meaning each formula's own row.
func (m *Model) tableAreaOver(sheet string, t TableRef, block excel.Rect) (Area, bool) {
	info, ok := m.tables[strings.ToLower(t.Name)]
	if t.Name == "" {
		info, ok = m.tableAt(sheet, block.Col1, block.Row1)
	}
	if !ok {
		return Area{}, false
	}
	r := info.Area.Rect
	out := r
	if r.Rows() > 1 {
		out.Row1 = r.Row1 + 1 // data rows, the default
	}
	spec := strings.ToLower(t.Spec)
	switch {
	case strings.Contains(spec, "#this row") || strings.HasPrefix(t.Spec, "[@"):
		rows, ok := (excel.Rect{Col1: r.Col1, Row1: block.Row1, Col2: r.Col1, Row2: block.Row2}).Intersect(r)
		if !ok {
			return Area{}, false
		}
		out.Row1, out.Row2 = rows.Row1, rows.Row2
	case strings.Contains(spec, "#all"):
		out.Row1 = r.Row1
	case strings.Contains(spec, "#headers") && !strings.Contains(spec, "#data"):
		out.Row1, out.Row2 = r.Row1, r.Row1
	case strings.Contains(spec, "#totals") && !strings.Contains(spec, "#data"):
		out.Row1 = r.Row2
	}
	lo, hi := -1, -1
	for _, m := range structuredItem.FindAllStringSubmatch(t.Spec, -1) {
		item := strings.TrimPrefix(strings.TrimSpace(m[1]), "@")
		if item == "" || strings.HasPrefix(item, "#") {
			continue
		}
		i := columnIndex(info.Columns, unescapeStructured(item))
		if i < 0 {
			lo = -1
			break
		}
		if lo < 0 || i < lo {
			lo = i
		}
		hi = max(hi, i)
	}
	if lo >= 0 {
		out.Col1, out.Col2 = r.Col1+lo, r.Col1+hi
	}
	return Area{Sheet: info.Area.Sheet, Rect: out}, true
}

func (m *Model) tableAt(sheet string, col, row int) (tableInfo, bool) {
	for _, t := range m.tables {
		if strings.EqualFold(t.Area.Sheet, sheet) && t.Area.Rect.Contains(col, row) {
			return t, true
		}
	}
	return tableInfo{}, false
}

func columnIndex(cols []string, name string) int {
	for i, c := range cols {
		if strings.EqualFold(c, name) {
			return i
		}
	}
	return -1
}

// unescapeStructured removes the apostrophes that escape special characters
// in structured-reference column names.
func unescapeStructured(s string) string {
	var b strings.Builder
	for i := 0; i < len(s); i++ {
		if s[i] == 0x27 && i+1 < len(s) {
			i++
		}
		b.WriteByte(s[i])
	}
	return b.String()
}
