package render

import (
	"image/color"
	"strings"

	"office-mcp/internal/excel"
)

// Class is what a cell holds, as the layout picture colours it. The order is
// also the tie-break priority when a block of cells shares one pixel: later
// classes are rarer and say more about how a sheet works.
type Class uint8

const (
	Empty      Class = iota
	Label            // text constant
	Input            // number or boolean constant
	DateInput        // date constant
	Formula          // formula over this sheet only
	CrossSheet       // formula referring to another sheet
	External         // formula referring to another workbook
	Error            // any cell showing an error value
	NumClasses
)

var classNames = [NumClasses]string{
	"empty", "text", "input number", "input date", "formula", "formula → other sheet", "formula → other workbook", "error",
}

func (c Class) String() string { return classNames[c] }

// classColors are chosen to stay distinct for common colour-vision
// deficiencies by varying lightness as well as hue, and so that the
// financial-modelling convention (blue inputs, green links) still reads.
var classColors = [NumClasses]color.RGBA{
	Empty:      rgb(0xFFFFFF),
	Label:      rgb(0xFDE68A), // pale amber
	Input:      rgb(0x3B82F6), // blue
	DateInput:  rgb(0xC4B5FD), // lavender
	Formula:    rgb(0xB4B4BC), // grey
	CrossSheet: rgb(0x34D399), // green
	External:   rgb(0xF97316), // orange
	Error:      rgb(0xDC2626), // red
}

// ClassColor is the fill the layout picture gives class c.
func ClassColor(c Class) color.RGBA { return classColors[c] }

// Classify reports the class of one cell without workbook context (defined
// names and same-sheet qualifiers are not resolved).
func Classify(c *excel.Cell) Class {
	var zero Classifier
	return zero.Classify(c)
}

// Classifier classifies cells on a specific sheet, resolving defined names and
// table names so formulas that reach another sheet or workbook through them
// are coloured consistently with explicit sheet references, and ignoring
// explicit qualifiers that name the sheet itself.
// A nil or zero Classifier behaves identically to Classify.
type Classifier struct {
	sheet  string           // current sheet name (unquoted)
	names  map[string]Class // lower-case defined/table name -> CrossSheet or External
	hasMap bool
}

// NewClassifier builds a sheet-aware Classifier from the workbook's defined
// names and sheet metadata.
func NewClassifier(sheet string, definedNames []excel.DefinedName, sheets []excel.SheetInfo) *Classifier {
	cl := &Classifier{sheet: sheet}

	// Select the winning definition for each name visible from sheet: a
	// sheet-scoped name shadows a workbook-scoped one.
	visible := make(map[string]excel.DefinedName, len(definedNames))
	for _, dn := range definedNames {
		if dn.Scope != "" && !strings.EqualFold(dn.Scope, sheet) {
			continue
		}
		key := strings.ToLower(dn.Name)
		prev, exists := visible[key]
		if !exists || (dn.Scope != "" && prev.Scope == "") {
			visible[key] = dn
		}
	}

	reach := make(map[string]Class)

	// Tables living on other sheets count as CrossSheet when referenced by name.
	for _, info := range sheets {
		if strings.EqualFold(info.Name, sheet) {
			continue
		}
		for _, t := range info.Tables {
			if t.Name != "" {
				reach[strings.ToLower(t.Name)] = CrossSheet
			}
		}
	}

	// Direct reach of each visible defined name from its RefersTo expression.
	for key, dn := range visible {
		otherSheet, otherBook := formulaReachFor(dn.RefersTo, sheet)
		switch {
		case otherBook:
			reach[key] = External
		case otherSheet && reach[key] != External:
			reach[key] = CrossSheet
		}
	}

	// Propagate reach transitively through defined names that reference other
	// defined names or other-sheet tables (bounded by fixed-point iterations).
	if len(reach) > 0 && len(visible) > 0 {
		for range len(visible) {
			changed := false
			for key, dn := range visible {
				cur := reach[key]
				if cur == External {
					continue
				}
				if r := identReach(dn.RefersTo, reach); r > cur {
					reach[key] = r
					changed = true
				}
			}
			if !changed {
				break
			}
		}
	}

	if len(reach) > 0 {
		cl.names = reach
		cl.hasMap = true
	}
	return cl
}

// Classify reports the class of one cell using cl's sheet and name context.
func (cl *Classifier) Classify(c *excel.Cell) Class {
	switch {
	case c.Kind == excel.Error:
		return Error
	case c.Formula != "":
		sheet := ""
		var names map[string]Class
		if cl != nil {
			sheet = cl.sheet
			if cl.hasMap {
				names = cl.names
			}
		}
		switch otherSheet, otherBook := formulaReachWith(c.Formula, sheet, names); {
		case otherBook:
			return External
		case otherSheet:
			return CrossSheet
		}
		return Formula
	}
	switch c.Kind {
	case excel.Text:
		return Label
	case excel.Number, excel.Bool:
		return Input
	case excel.Date:
		return DateInput
	}
	return Empty
}

// formulaReach reports whether a formula refers to another sheet (a "!"
// outside string literals) and whether that sheet is in another workbook (a
// "[n]" link index or a "[Book.xlsx]" name before the "!").
func formulaReach(f string) (otherSheet, otherBook bool) {
	return formulaReachFor(f, "")
}

func formulaReachFor(f, selfSheet string) (otherSheet, otherBook bool) {
	return formulaReachWith(f, selfSheet, nil)
}

func formulaReachWith(f, selfSheet string, names map[string]Class) (otherSheet, otherBook bool) {
	hasBang := strings.IndexByte(f, '!') >= 0
	if !hasBang && len(names) == 0 {
		return false, false
	}

	// Pass 1: explicit sheet / workbook qualifiers before '!'.
	if hasBang {
		inString := false
		for i := 0; i < len(f); i++ {
			ch := f[i]
			switch {
			case ch == '"':
				inString = !inString
			case inString:
			case ch == '\'':
				// Quoted sheet/book prefix: 'Sheet Name'!A1 or '[1]Sheet'!A1.
				end := i + 1
				for end < len(f) {
					if f[end] == '\'' {
						if end+1 < len(f) && f[end+1] == '\'' {
							end += 2
							continue
						}
						break
					}
					end++
				}
				if end < len(f) && end+1 < len(f) && f[end+1] == '!' {
					raw := f[i+1 : end]
					if hasExternalBook(raw) {
						return true, true
					}
					sheetName := raw
					if strings.Contains(sheetName, "''") {
						sheetName = strings.ReplaceAll(sheetName, "''", "'")
					}
					if selfSheet == "" || !strings.EqualFold(sheetName, selfSheet) {
						otherSheet = true
					}
					i = end + 1
				} else {
					i = end
				}
			case ch == '[':
				end := strings.IndexByte(f[i:], ']')
				if end < 0 {
					continue
				}
				inner := f[i+1 : i+end]
				after := i + end + 1
				if isExternalBracket(inner) {
					// Check for [1]!Name or [1]Sheet!A1 (or [Book.xlsx]Sheet!A1).
					j := after
					for j < len(f) && isUnquotedSheetChar(f[j]) {
						j++
					}
					if j < len(f) && f[j] == '!' {
						return true, true
					}
				}
				i += end
			case ch == '!':
				// Unquoted sheet prefix immediately preceding '!'.
				start := i
				for start > 0 && isUnquotedSheetChar(f[start-1]) {
					start--
				}
				// Include 3-D sheet span (Sheet1:Sheet3!).
				if start > 0 && f[start-1] == ':' {
					otherSheet = true
					continue
				}
				prefix := f[start:i]
				if selfSheet == "" || !strings.EqualFold(prefix, selfSheet) {
					otherSheet = true
				}
			}
		}
	}

	if len(names) == 0 {
		return otherSheet, false
	}

	// Pass 2: identifiers matching defined names or other-sheet tables.
	if r := identReach(f, names); r == External {
		return true, true
	} else if r == CrossSheet {
		otherSheet = true
	}
	return otherSheet, false
}

// identReach scans f for standalone identifiers (outside strings, quoted sheet
// names, and bracketed specifiers, and not followed by '(') that match names.
func identReach(f string, names map[string]Class) Class {
	best := Formula
	var buf [64]byte
	for i := 0; i < len(f); {
		ch := f[i]
		switch {
		case ch == '"':
			i++
			for i < len(f) {
				if f[i] == '"' {
					i++
					if i < len(f) && f[i] == '"' {
						i++
						continue
					}
					break
				}
				i++
			}
		case ch == '\'':
			i++
			for i < len(f) {
				if f[i] == '\'' {
					i++
					if i < len(f) && f[i] == '\'' {
						i++
						continue
					}
					break
				}
				i++
			}
		case ch == '[':
			depth := 1
			i++
			for i < len(f) && depth > 0 {
				if f[i] == '[' {
					depth++
				} else if f[i] == ']' {
					depth--
				}
				i++
			}
		case isIdentStart(ch):
			start := i
			i++
			for i < len(f) && isIdentContinue(f[i]) {
				i++
			}
			// Function call (Name(...) ) or sheet qualifier (Name!...) or qualified member (Sheet!Name).
			if i < len(f) && (f[i] == '(' || f[i] == '!') {
				continue
			}
			if start > 0 && (f[start-1] == '!' || f[start-1] == '.') {
				continue
			}
			word := f[start:i]
			var key string
			if len(word) <= len(buf) {
				for k := 0; k < len(word); k++ {
					b := word[k]
					if b >= 'A' && b <= 'Z' {
						b += 'a' - 'A'
					}
					buf[k] = b
				}
				key = string(buf[:len(word)])
			} else {
				key = strings.ToLower(word)
			}
			if cls, ok := names[key]; ok {
				if cls == External {
					return External
				}
				if cls > best {
					best = cls
				}
			}
		default:
			i++
		}
	}
	return best
}

func hasExternalBook(quoted string) bool {
	for i := 0; i < len(quoted); i++ {
		if quoted[i] != '[' {
			continue
		}
		end := strings.IndexByte(quoted[i:], ']')
		if end < 0 {
			return false
		}
		if isExternalBracket(quoted[i+1 : i+end]) {
			return true
		}
		i += end
	}
	return false
}

func isExternalBracket(inner string) bool {
	return isLinkIndex(inner) || strings.Contains(strings.ToLower(inner), ".xl")
}

func isUnquotedSheetChar(c byte) bool {
	return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '_' || c == '.'
}

func isIdentStart(c byte) bool {
	return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || c == '_' || c == '\\' || c >= 0x80
}

func isIdentContinue(c byte) bool {
	return isIdentStart(c) || (c >= '0' && c <= '9') || c == '.'
}

func isLinkIndex(s string) bool {
	if s == "" {
		return false
	}
	for i := 0; i < len(s); i++ {
		if s[i] < '0' || s[i] > '9' {
			return false
		}
	}
	return true
}

// Counts tallies cells by class.
type Counts [NumClasses]int

// Total is the number of cells counted.
func (c *Counts) Total() int {
	n := 0
	for _, v := range c {
		n += v
	}
	return n
}

// Dominant is the class a block of cells is drawn as: an error anywhere in the
// block wins, so no error can hide inside an aggregate; otherwise the most
// common non-empty class, ties going to the rarer class; Empty only when
// every cell is empty.
func (c *Counts) Dominant() Class {
	if c[Error] > 0 {
		return Error
	}
	best, most := Empty, 0
	for k := Label; k < NumClasses; k++ {
		if c[k] > 0 && c[k] >= most {
			best, most = k, c[k]
		}
	}
	return best
}

// Shade is the colour of a block: its dominant class, washed towards white in
// proportion to the block's empty cells, so sparse blocks look sparse. The
// wash stops at 35% strength so a single cell in a large block stays visible.
// Errors are never washed.
func (c *Counts) Shade() color.RGBA {
	d := c.Dominant()
	if d == Empty || d == Error {
		return classColors[d]
	}
	total := c.Total()
	filled := float64(total-c[Empty]) / float64(total)
	return mix(classColors[Empty], classColors[d], 0.35+0.65*filled)
}
