package analysis

import (
	"strconv"
	"strings"

	"office-mcp/internal/excel"
)

// The lexer makes one pass over a formula and produces two things: its R1C1
// key, in which every relative reference is written as an offset from the
// formula's own cell so that a filled-down or filled-right block shares one
// key, and the tokens a Pattern is built from. Only the key is needed for a
// pattern already seen, and that is the per-cell hot path.

type tokKind uint8

const (
	tokRef   tokKind = iota + 1 // A1, $B$2:C9, B:B, 3:5
	tokFunc                     // SUM(, _xll.Spline(, [1]!Udf(
	tokName                     // alpha, Sheet1!localName
	tokError                    // #REF!, #N/A
	tokTable                    // Table1[Col], [@Col]
)

// coord is one end of a reference. A missing column (whole-row reference) or
// row (whole-column reference) is 0.
type coord struct {
	col, row       int
	colAbs, rowAbs bool
}

type token struct {
	kind  tokKind
	text  string // function, name, error or table name, as written
	spec  string // a structured reference's bracketed part: [[#This Row],[Qty]]
	book  string // external book ("1" for [1]) or "" for this workbook
	sheet string // unquoted sheet name, or "" when the token has no prefix
	a, b  coord  // b == a for a single cell
}

type lexer struct {
	key  []byte
	toks []token
}

// lex tokenises f, a formula with or without its leading "=", as seen from
// cell (col, row). The key and tokens are left in l, valid until the next call.
func (l *lexer) lex(f string, col, row int) {
	l.key = l.key[:0]
	l.toks = l.toks[:0]
	last := 0 // f[last:] is not yet copied to the key
	emitRef := func(prefixEnd, end int, t token) {
		l.key = append(l.key, f[last:prefixEnd]...)
		l.key = appendR1C1(l.key, t.a, col, row)
		if t.b != t.a || t.a.col == 0 || t.a.row == 0 {
			l.key = append(l.key, ':')
			l.key = appendR1C1(l.key, t.b, col, row)
		}
		last = end
		l.toks = append(l.toks, t)
	}
	i := 0
	for i < len(f) {
		c := f[i]
		switch {
		case c == '"':
			i = skipQuoted(f, i, '"')
		case c == '#':
			if e := errorAt(f, i); e != "" {
				l.toks = append(l.toks, token{kind: tokError, text: e})
				i += len(e)
			} else {
				i++
			}
		case c == '\'':
			end := skipQuoted(f, i, '\'')
			if end < len(f) && f[end] == '!' {
				book, sheet := splitPrefix(unquote(f[i+1 : end-1]))
				if book == "0" {
					book = ""
				}
				i = l.target(f, end+1, book, sheet, emitRef)
			} else {
				i = end
			}
		case c == '[':
			end := skipBrackets(f, i)
			if end < len(f) && f[end] == '!' { // [1]!Name: a name or add-in function in another book
				i = l.target(f, end+1, bookOf(f[i:end]), "", emitRef)
				continue
			}
			if isBookIndex(f[i:end]) && end < len(f) && isWordStart(f[end]) {
				w := wordEnd(f, end)
				if w < len(f) && f[w] == '!' {
					i = l.target(f, w+1, bookOf(f[i:end]), f[end:w], emitRef)
					continue
				}
			}
			l.toks = append(l.toks, token{kind: tokTable, spec: f[i:end]}) // [@Col] inside a table
			i = end
		case c == '$' || isDigit(c) || isWordStart(c):
			if i > 0 && isIdentChar(f[i-1]) {
				i++
				continue
			}
			if end, a, b, ok := parseRefAt(f, i); ok {
				emitRef(i, end, token{kind: tokRef, a: a, b: b})
				i = end
				continue
			}
			if isDigit(c) || c == '$' {
				i = numberEnd(f, i)
				continue
			}
			w := wordEnd(f, i)
			word := f[i:w]
			switch {
			case w < len(f) && f[w] == '!':
				i = l.target(f, w+1, "", word, emitRef)
			case w < len(f) && f[w] == ':' && is3DPrefix(f, w+1):
				e := wordEnd(f, w+1)
				i = l.target(f, e+1, "", f[i:e], emitRef)
			case w < len(f) && f[w] == '(':
				l.toks = append(l.toks, token{kind: tokFunc, text: word})
				i = w + 1
			case w < len(f) && f[w] == '[':
				end := skipBrackets(f, w)
				l.toks = append(l.toks, token{kind: tokTable, text: word, spec: f[w:end]})
				i = end
			default:
				if !isBoolean(word) && !strings.HasPrefix(word, "_xlpm.") {
					l.toks = append(l.toks, token{kind: tokName, text: word})
				}
				i = w
			}
		default:
			i++
		}
	}
	l.key = append(l.key, f[last:]...)
}

// target lexes what follows a sheet or book prefix ending at pos: a
// reference, a broken #REF!, a function or a name. The prefix text stays in
// the key verbatim.
func (l *lexer) target(f string, pos int, book, sheet string, emitRef func(int, int, token)) int {
	if end, a, b, ok := parseRefAt(f, pos); ok {
		emitRef(pos, end, token{kind: tokRef, book: book, sheet: sheet, a: a, b: b})
		return end
	}
	if e := errorAt(f, pos); e != "" {
		l.toks = append(l.toks, token{kind: tokError, text: e, book: book, sheet: sheet})
		return pos + len(e)
	}
	if pos < len(f) && isWordStart(f[pos]) {
		w := wordEnd(f, pos)
		kind := tokName
		if w < len(f) && f[w] == '(' {
			kind = tokFunc
		}
		l.toks = append(l.toks, token{kind: kind, text: f[pos:w], book: book, sheet: sheet})
		return w
	}
	return pos
}

// appendR1C1 writes one end of a reference in R1C1 notation relative to
// (col, row): R[-1]C, R2C[3], C[1] for a whole column.
func appendR1C1(b []byte, p coord, col, row int) []byte {
	if p.row > 0 {
		b = append(b, 'R')
		b = appendAxis(b, p.row, row, p.rowAbs)
	}
	if p.col > 0 {
		b = append(b, 'C')
		b = appendAxis(b, p.col, col, p.colAbs)
	}
	return b
}

func appendAxis(b []byte, v, origin int, abs bool) []byte {
	if abs {
		return strconv.AppendInt(b, int64(v), 10)
	}
	if v == origin {
		return b
	}
	b = append(b, '[')
	b = strconv.AppendInt(b, int64(v-origin), 10)
	return append(b, ']')
}

// parseRefAt parses an A1 reference at f[i]: a cell, a range, whole columns
// (B:C) or whole rows (2:3). ok is false when the token there is a name, a
// function, a number or a sheet name instead.
func parseRefAt(f string, i int) (end int, a, b coord, ok bool) {
	a, j, ok := parseCoord(f, i)
	if !ok {
		return 0, a, b, false
	}
	b = a
	if j < len(f) && f[j] == ':' {
		if p2, k, ok2 := parseCoord(f, j+1); ok2 && (a.col > 0) == (p2.col > 0) && (a.row > 0) == (p2.row > 0) {
			b, j = p2, k
		} else if a.col == 0 || a.row == 0 {
			return 0, a, b, false
		}
	} else if a.col == 0 || a.row == 0 {
		return 0, a, b, false
	}
	if j < len(f) && (isIdentChar(f[j]) || f[j] == '(' || f[j] == '!' || f[j] == '$' || f[j] == '[') {
		return 0, a, b, false
	}
	return j, a, b, true
}

// parseCoord reads [$]letters[$]digits, [$]letters or [$]digits.
func parseCoord(f string, i int) (coord, int, bool) {
	var p coord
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
		return p, 0, false
	}
	if j == start {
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
		return p, 0, false
	}
	if p.col == 0 && p.row == 0 {
		return p, 0, false
	}
	return p, j, true
}

// errorAt returns the error literal starting at f[i], or "".
func errorAt(f string, i int) string {
	if i >= len(f) || f[i] != '#' {
		return ""
	}
	for _, e := range excel.ErrorValues {
		if len(f)-i >= len(e) && strings.EqualFold(f[i:i+len(e)], e) {
			return e
		}
	}
	return ""
}

// skipQuoted returns the index after the quoted run starting at f[i], where
// a doubled quote is an escaped one.
func skipQuoted(f string, i int, q byte) int {
	i++
	for i < len(f) {
		if f[i] == q {
			if i+1 < len(f) && f[i+1] == q {
				i += 2
				continue
			}
			return i + 1
		}
		i++
	}
	return i
}

// skipBrackets returns the index after the bracketed run starting at f[i].
// Inside a structured reference an apostrophe escapes the next character.
func skipBrackets(f string, i int) int {
	depth := 0
	for ; i < len(f); i++ {
		switch f[i] {
		case 0x27: // apostrophe
			i++
		case '[':
			depth++
		case ']':
			depth--
			if depth == 0 {
				return i + 1
			}
		}
	}
	return i
}

// bookOf returns the workbook a [n] prefix names; [0] is this workbook.
func bookOf(bracketed string) string {
	b := strings.Trim(bracketed, "[]")
	if b == "0" {
		return ""
	}
	return b
}

func unquote(s string) string { return strings.ReplaceAll(s, "''", "'") }

// splitPrefix separates a quoted prefix into its book and sheet:
// "[1]Rates" -> ("1", "Rates"), "C:\dir\[Book.xlsx]Rates" -> ("C:\dir\Book.xlsx", "Rates"),
// "C:\dir\addin.xlam" -> ("C:\dir\addin.xlam", "").
func splitPrefix(s string) (book, sheet string) {
	open := strings.IndexByte(s, '[')
	close := strings.IndexByte(s, ']')
	if open >= 0 && close > open {
		return s[:open] + s[open+1:close], s[close+1:]
	}
	if strings.ContainsAny(s, `\/`) {
		return s, ""
	}
	return "", s
}

func isBookIndex(s string) bool {
	s = strings.Trim(s, "[]")
	if s == "" {
		return false
	}
	for i := 0; i < len(s); i++ {
		if !isDigit(s[i]) {
			return false
		}
	}
	return true
}

// is3DPrefix reports whether f[i:] is "Sheet3!" completing a Sheet1:Sheet3! prefix.
func is3DPrefix(f string, i int) bool {
	if i >= len(f) || !isWordStart(f[i]) {
		return false
	}
	w := wordEnd(f, i)
	return w < len(f) && f[w] == '!'
}

func wordEnd(f string, i int) int {
	for i < len(f) && (isIdentChar(f[i]) || f[i] == '\\' || f[i] == '?') {
		i++
	}
	return i
}

func numberEnd(f string, i int) int {
	for i < len(f) && (isDigit(f[i]) || f[i] == '.' || f[i] == '$') {
		i++
	}
	if i < len(f) && (f[i] == 'E' || f[i] == 'e') {
		j := i + 1
		if j < len(f) && (f[j] == '+' || f[j] == '-') {
			j++
		}
		if j < len(f) && isDigit(f[j]) {
			for j < len(f) && isDigit(f[j]) {
				j++
			}
			return j
		}
	}
	return i
}

func isBoolean(w string) bool { return strings.EqualFold(w, "TRUE") || strings.EqualFold(w, "FALSE") }

func isDigit(c byte) bool     { return c >= '0' && c <= '9' }
func isAlpha(c byte) bool     { return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') }
func isWordStart(c byte) bool { return isAlpha(c) || c == '_' || c == '\\' || c >= 0x80 }
func isIdentChar(c byte) bool { return isAlpha(c) || isDigit(c) || c == '_' || c == '.' || c >= 0x80 }
func upperByte(c byte) byte {
	if c >= 'a' && c <= 'z' {
		return c - 'a' + 'A'
	}
	return c
}
