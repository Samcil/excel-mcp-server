package excel

import (
	"fmt"
	"strings"
)

// ParseSheetRef splits a sheet-qualified reference such as "Data!$A$1:$C$9"
// or "'Rates 2025'!B2" into its sheet name and rectangle. A leading "=" is
// ignored. References to other workbooks ("[1]Sheet!A1"), multi-area
// references and named formulas are rejected with an explanation.
func ParseSheetRef(ref string) (sheet string, r Rect, err error) {
	ref = strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(ref), "="))
	if ref == "" {
		return "", Rect{}, fmt.Errorf("empty reference")
	}
	if strings.ContainsAny(ref, "(") {
		return "", Rect{}, fmt.Errorf("%q is a formula, not a cell range", ref)
	}
	if strings.HasPrefix(ref, "[") || strings.HasPrefix(ref, "'[") {
		return "", Rect{}, fmt.Errorf("%q refers to another workbook", ref)
	}
	if hasUnquotedComma(ref) {
		return "", Rect{}, fmt.Errorf("%q has several areas; read them one at a time", ref)
	}
	bang := strings.LastIndex(ref, "!")
	if bang < 0 {
		return "", Rect{}, fmt.Errorf("%q has no sheet name", ref)
	}
	sheet, cells := ref[:bang], ref[bang+1:]
	if strings.HasPrefix(sheet, "'") && strings.HasSuffix(sheet, "'") && len(sheet) >= 2 {
		sheet = strings.ReplaceAll(sheet[1:len(sheet)-1], "''", "'")
	}
	if strings.Contains(cells, "#REF!") {
		return "", Rect{}, fmt.Errorf("%q is broken (#REF!): the cells it pointed to were deleted", ref)
	}
	r, err = ParseRect(cells)
	return sheet, r, err
}

// QuoteSheet returns a sheet name as it must appear in a formula, quoted when
// it contains anything but letters, digits, underscores and dots.
func QuoteSheet(name string) string {
	plain := name != ""
	for i := 0; i < len(name); i++ {
		c := name[i]
		if !(isLetter(c) || (c >= '0' && c <= '9') || c == '_' || c == '.') {
			plain = false
			break
		}
	}
	if plain && !(name[0] >= '0' && name[0] <= '9') {
		return name
	}
	return "'" + strings.ReplaceAll(name, "'", "''") + "'"
}

func hasUnquotedComma(s string) bool {
	quoted := false
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '\'':
			quoted = !quoted
		case ',':
			if !quoted {
				return true
			}
		}
	}
	return false
}
