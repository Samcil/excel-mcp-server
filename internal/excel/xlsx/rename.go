package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"html"
	"io"
	"regexp"
	"strings"

	"office-mcp/internal/excel"
)

// renameSheetRefs rewrites references to sheet from in formula so they name
// sheet to, quoted as needed, as Excel does on rename. Text inside string
// literals ("Data!A1" passed to INDIRECT) and references into other
// workbooks ([1]Data!A1) are left alone, as Excel leaves them.
func renameSheetRefs(formula, from, to string) string {
	quoted := "'" + strings.ReplaceAll(from, "'", "''") + "'!"
	plain := ""
	if excel.QuoteSheet(from) == from {
		plain = from + "!"
	}
	replacement := excel.QuoteSheet(to) + "!"
	var b strings.Builder
	inString := false
	for i := 0; i < len(formula); {
		c := formula[i]
		if c == '"' {
			inString = !inString
		}
		if !inString && startsRef(formula, i) {
			if n := matchFold(formula[i:], quoted); n > 0 {
				b.WriteString(replacement)
				i += n
				continue
			}
			if n := matchFold(formula[i:], plain); n > 0 {
				b.WriteString(replacement)
				i += n
				continue
			}
		}
		b.WriteByte(c)
		i++
	}
	return b.String()
}

// startsRef reports whether a sheet reference could begin at i: not in the
// middle of a name, and not after the ] of an external workbook.
func startsRef(s string, i int) bool {
	if i == 0 {
		return true
	}
	p := s[i-1]
	return !(p == '_' || p == '.' || p == ']' || p == '\'' || p == '!' || p >= '0' && p <= '9' || p >= 'A' && p <= 'Z' || p >= 'a' && p <= 'z' || p >= 0x80)
}

// matchFold returns len(prefix) when s starts with prefix ignoring case, as
// sheet names are case-insensitive, and 0 otherwise.
func matchFold(s, prefix string) int {
	if prefix == "" || len(s) < len(prefix) || !strings.EqualFold(s[:len(prefix)], prefix) {
		return 0
	}
	return len(prefix)
}

// sheetRename is one RenameSheet, replayed over the saved package.
type sheetRename struct{ from, to string }

// Formula-bearing places outside cell formulas that name sheets: data
// validation and conditional formatting formulas (x14 ones in <xm:f>,
// sparklines too), hyperlink locations, chart series references, pivot
// cache sources, table column formulas, and defined names. excelize renames
// none of them except defined names, and those only when the sheet needs no
// quotes and the reference stands alone ('My Data'!A1 and OFFSET(Data!A1,..)
// keep the old name), so names are rewritten here too; a reference excelize
// did rename no longer matches the old name.
var (
	sheetFormulaText = regexp.MustCompile(`(<(?:(?:\w+:)?(?:formula|formula1|formula2)|xm:f)(?:\s[^>]*)?>)([^<]*)(</)`)
	hyperlinkTarget  = regexp.MustCompile(`(<(?:\w+:)?hyperlink\b[^>]*?\slocation=")([^"]*)(")`)
	chartFormulaText = regexp.MustCompile(`(<(?:\w+:)?f(?:\s[^>]*)?>)([^<]*)(</)`)
	pivotSourceSheet = regexp.MustCompile(`(<(?:\w+:)?worksheetSource\b[^>]*?\ssheet=")([^"]*)(")`)
	definedNameText  = regexp.MustCompile(`(<(?:\w+:)?definedName\b[^>]*>)([^<]*)(</)`)
	tableFormulaText = regexp.MustCompile(`(<(?:\w+:)?(?:calculatedColumnFormula|totalsRowFormula)\b[^>]*>)([^<]*)(</)`)
)

// renamePart applies renames to the sheet references in one package part,
// or returns nil when the part has none to change.
func renamePart(name string, data []byte, renames []sheetRename) []byte {
	var patterns []*regexp.Regexp
	formula := true
	switch {
	case strings.HasPrefix(name, "xl/worksheets/") && strings.HasSuffix(name, ".xml"):
		patterns = []*regexp.Regexp{sheetFormulaText, hyperlinkTarget}
	case strings.HasPrefix(name, "xl/charts/") && strings.HasSuffix(name, ".xml"):
		patterns = []*regexp.Regexp{chartFormulaText}
	case strings.HasPrefix(name, "xl/pivotCache/") && strings.HasSuffix(name, ".xml"):
		patterns, formula = []*regexp.Regexp{pivotSourceSheet}, false
	case name == "xl/workbook.xml":
		patterns = []*regexp.Regexp{definedNameText}
	case strings.HasPrefix(name, "xl/tables/") && strings.HasSuffix(name, ".xml"):
		patterns = []*regexp.Regexp{tableFormulaText}
	default:
		return nil
	}
	changed := false
	for _, re := range patterns {
		data = re.ReplaceAllFunc(data, func(m []byte) []byte {
			sub := re.FindSubmatch(m)
			text := html.UnescapeString(string(sub[2]))
			next := text
			for _, r := range renames {
				if formula {
					next = renameSheetRefs(next, r.from, r.to)
				} else if strings.EqualFold(next, r.from) {
					next = r.to
				}
			}
			if next == text {
				return m
			}
			changed = true
			var b bytes.Buffer
			b.Write(sub[1])
			_ = xml.EscapeText(&b, []byte(next))
			b.Write(sub[3])
			return b.Bytes()
		})
	}
	if !changed {
		return nil
	}
	return data
}

// applyRenames rewrites the parts of a saved package that renamePart
// changes, copying every other part as it is.
func applyRenames(pkg []byte, renames []sheetRename) ([]byte, error) {
	zr, err := zip.NewReader(bytes.NewReader(pkg), int64(len(pkg)))
	if err != nil {
		return nil, err
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		var next []byte
		if strings.HasSuffix(zf.Name, ".xml") {
			rc, err := zf.Open()
			if err != nil {
				return nil, err
			}
			data, err := io.ReadAll(rc)
			rc.Close()
			if err != nil {
				return nil, fmt.Errorf("%s: %w", zf.Name, err)
			}
			next = renamePart(zf.Name, data, renames)
		}
		if next == nil {
			if err := zw.Copy(zf); err != nil {
				return nil, err
			}
			continue
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: zf.Name, Method: zip.Deflate, Modified: zf.Modified})
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(next); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}
