package ooxml

import (
	"strconv"
	"strings"

	"office-mcp/internal/excel"
)

// Shared formulas
//
// A column of identical formulas is stored once: the top-left cell carries the
// text (<f t="shared" ref="B2:B100" si="0">A2*2</f>) and every other cell only
// points at it (<f t="shared" si="0"/>). Each child's formula is the master's
// with every relative reference moved by the child's offset from the master;
// "$" pins a column or row.
//
// The master is compiled once into literal text and reference slots, so
// expanding a child is a single pass over a few slices with no tokenising.
// References keep any sheet prefix ("Rates!B2", "'Sheet 1'!B2"), which is
// why this does not reuse excelize's expansion: it leaves sheet-qualified
// references unshifted.

type refPart struct {
	col, row       int // 0 when absent: a whole-row ref has no column
	colAbs, rowAbs bool
}

type refSlot struct {
	start, end int // byte span of the reference in the master text
	parts      []refPart
}

type sharedFormula struct {
	text     string
	col, row int // master cell
	slots    []refSlot
}

func compileShared(text string, col, row int) *sharedFormula {
	return &sharedFormula{text: text, col: col, row: row, slots: scanRefs(text)}
}

// at renders the formula as seen from cell (col, row).
func (f *sharedFormula) at(col, row int) string {
	dc, dr := col-f.col, row-f.row
	if (dc == 0 && dr == 0) || len(f.slots) == 0 {
		return f.text
	}
	var b strings.Builder
	b.Grow(len(f.text) + 8)
	prev := 0
	for _, s := range f.slots {
		b.WriteString(f.text[prev:s.start])
		writeSlot(&b, s.parts, dc, dr)
		prev = s.end
	}
	b.WriteString(f.text[prev:])
	return b.String()
}

// writeSlot writes one shifted reference, or "#REF!" for the whole reference
// when any end moves off the grid, as Excel does.
func writeSlot(b *strings.Builder, parts []refPart, dc, dr int) {
	shifted := make([]refPart, len(parts))
	for i, p := range parts {
		if p.col > 0 && !p.colAbs {
			p.col += dc
		}
		if p.row > 0 && !p.rowAbs {
			p.row += dr
		}
		if (p.col != 0 && (p.col < 1 || p.col > excel.MaxCols)) ||
			(parts[i].col > 0 && p.col < 1) ||
			(p.row != 0 && (p.row < 1 || p.row > excel.MaxRows)) ||
			(parts[i].row > 0 && p.row < 1) {
			b.WriteString("#REF!")
			return
		}
		shifted[i] = p
	}
	for i, p := range shifted {
		if i > 0 {
			b.WriteByte(':')
		}
		if p.col > 0 {
			if p.colAbs {
				b.WriteByte('$')
			}
			b.WriteString(excel.ColumnName(p.col))
		}
		if p.row > 0 {
			if p.rowAbs {
				b.WriteByte('$')
			}
			b.WriteString(strconv.Itoa(p.row))
		}
	}
}

// scanRefs finds the A1 references in a formula: cells (B2, $B$2), ranges
// (B2:C3), whole columns (B:C) and whole rows (2:3), each optionally behind a
// sheet prefix that is left untouched. It skips string literals, structured
// references in brackets, external-book indices and function names.
func scanRefs(f string) []refSlot {
	var slots []refSlot
	i := 0
	for i < len(f) {
		c := f[i]
		switch {
		case c == '"': // string literal, "" escapes a quote
			i++
			for i < len(f) {
				if f[i] == '"' {
					if i+1 < len(f) && f[i+1] == '"' {
						i += 2
						continue
					}
					break
				}
				i++
			}
			i++
		case c == '\'': // quoted sheet name, '' escapes a quote
			i++
			for i < len(f) {
				if f[i] == '\'' {
					if i+1 < len(f) && f[i+1] == '\'' {
						i += 2
						continue
					}
					break
				}
				i++
			}
			i++
		case c == '[': // structured reference or external book index
			depth := 0
			for i < len(f) {
				if f[i] == '[' {
					depth++
				} else if f[i] == ']' {
					depth--
					if depth == 0 {
						break
					}
				}
				i++
			}
			i++
		case c == '$' || isDigit(c) || isAlpha(c):
			if i > 0 && isIdentChar(f[i-1]) {
				i++ // middle of a longer identifier
				continue
			}
			end, parts, ok := parseRefAt(f, i)
			if ok {
				slots = append(slots, refSlot{start: i, end: end, parts: parts})
				i = end
				continue
			}
			// Not a reference: skip the whole identifier or number.
			for i < len(f) && (isIdentChar(f[i]) || f[i] == '$') {
				i++
			}
		default:
			i++
		}
	}
	return slots
}

// parseRefAt parses a reference starting at f[i]; ok is false when the token
// there is not a reference (a name, a function, a number, a sheet name).
func parseRefAt(f string, i int) (end int, parts []refPart, ok bool) {
	p1, j, ok := parseRefPart(f, i)
	if !ok {
		return 0, nil, false
	}
	parts = []refPart{p1}
	if j < len(f) && f[j] == ':' {
		if p2, k, ok2 := parseRefPart(f, j+1); ok2 && sameShape(p1, p2) {
			parts = append(parts, p2)
			j = k
		} else if p1.col == 0 || p1.row == 0 {
			return 0, nil, false // half a whole-row/column range is not a ref
		}
	} else if p1.col == 0 || p1.row == 0 {
		return 0, nil, false // a bare column ("B") or number ("2") alone
	}
	if j < len(f) && (isIdentChar(f[j]) || f[j] == '(' || f[j] == '!' || f[j] == '$') {
		return 0, nil, false // part of a longer name, a function call, or a sheet name
	}
	return j, parts, true
}

func sameShape(a, b refPart) bool {
	return (a.col > 0) == (b.col > 0) && (a.row > 0) == (b.row > 0)
}

// parseRefPart reads [$]letters[$]digits, [$]letters or [$]digits.
func parseRefPart(f string, i int) (refPart, int, bool) {
	var p refPart
	j := i
	if j < len(f) && f[j] == '$' {
		p.colAbs = true
		j++
	}
	start := j
	for j < len(f) && isAlpha(f[j]) && j-start < 3 {
		p.col = p.col*26 + int(upperByte(f[j])-'A'+1)
		j++
	}
	if j > start && j < len(f) && isAlpha(f[j]) {
		return p, 0, false // four or more letters: a name, not a column
	}
	if j == start { // no letters: maybe a row-only part like "$2" or "2"
		p.rowAbs, p.colAbs = p.colAbs, false
	} else if p.col > excel.MaxCols {
		return p, 0, false
	} else if j < len(f) && f[j] == '$' {
		p.rowAbs = true
		j++
	}
	digits := j
	for j < len(f) && isDigit(f[j]) {
		j++
	}
	if j > digits {
		n, err := strconv.Atoi(f[digits:j])
		if err != nil || n < 1 || n > excel.MaxRows {
			return p, 0, false
		}
		p.row = n
	} else if p.rowAbs && start != j {
		return p, 0, false // "$B$" with no row
	}
	if p.col == 0 && p.row == 0 {
		return p, 0, false
	}
	return p, j, true
}

func isDigit(c byte) bool     { return c >= '0' && c <= '9' }
func isAlpha(c byte) bool     { return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') }
func isIdentChar(c byte) bool { return isAlpha(c) || isDigit(c) || c == '_' || c == '.' || c >= 0x80 }
func upperByte(c byte) byte {
	if c >= 'a' {
		return c - 'a' + 'A'
	}
	return c
}
