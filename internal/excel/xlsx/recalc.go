package xlsx

import (
	"archive/zip"
	"bytes"
	"context"
	"encoding/xml"
	"io"
	"regexp"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

type cachedCellVal struct {
	val      string
	cellType string // "", "b", "e", "str"
}

const maxAutoCacheFormulas = 15000

// computeCachedValues evaluates formula cells in f via excelize's pure-Go
// engine so saved workbooks open with populated values in every viewer
// (QuickLook, SharePoint, Google Sheets, excel_render appearance) even before
// Excel opens them.
func computeCachedValues(f *excelize.File) map[string]map[string]cachedCellVal {
	if f == nil {
		return nil
	}
	out := map[string]map[string]cachedCellVal{}
	evaluated := 0
	for _, sheet := range f.GetSheetList() {
		if evaluated >= maxAutoCacheFormulas {
			break
		}
		rows, err := f.Rows(sheet)
		if err != nil {
			continue
		}
		sheetMap := map[string]cachedCellVal{}
		rowNum := 0
		for rows.Next() {
			rowNum++
			cols, _ := rows.Columns(excelize.Options{RawCellValue: true})
			for cIdx := range cols {
				if evaluated >= maxAutoCacheFormulas {
					break
				}
				cellRef := excel.CellName(cIdx+1, rowNum)
				formula, _ := f.GetCellFormula(sheet, cellRef)
				if formula == "" {
					continue
				}
				evaluated++
				val, calcErr := f.CalcCellValue(sheet, cellRef, excelize.Options{RawCellValue: true})
				if calcErr != nil {
					if code := extractExcelError(calcErr.Error()); code != "" {
						sheetMap[cellRef] = cachedCellVal{val: code, cellType: "e"}
					}
					continue
				}
				if excel.IsErrorValue(val) {
					sheetMap[cellRef] = cachedCellVal{val: val, cellType: "e"}
				} else if strings.EqualFold(val, "TRUE") {
					sheetMap[cellRef] = cachedCellVal{val: "1", cellType: "b"}
				} else if strings.EqualFold(val, "FALSE") {
					sheetMap[cellRef] = cachedCellVal{val: "0", cellType: "b"}
				} else if _, err := strconv.ParseFloat(val, 64); err == nil {
					sheetMap[cellRef] = cachedCellVal{val: val, cellType: ""}
				} else if val != "" {
					sheetMap[cellRef] = cachedCellVal{val: val, cellType: "str"}
				}
			}
		}
		_ = rows.Close()
		if len(sheetMap) > 0 {
			out[sheet] = sheetMap
		}
	}
	return out
}

var (
	reCellElement = regexp.MustCompile(`(?s)<c\b[^>]*>.*?</c>`)
	reCellRefAttr = regexp.MustCompile(`\br="([A-Z]+\d+)"`)
	reCellType    = regexp.MustCompile(`\bt="[^"]*"`)
	reValElem     = regexp.MustCompile(`(?s)<v>.*?</v>|<v/>`)
)

// injectCachedValues writes cached <v> values into matching worksheet XML
// parts of zipBytes while keeping every formula <f> and style untouched.
func injectCachedValues(zipBytes []byte, bySheet map[string]map[string]cachedCellVal) ([]byte, error) {
	if len(bySheet) == 0 {
		return zipBytes, nil
	}
	zr, err := zip.NewReader(bytes.NewReader(zipBytes), int64(len(zipBytes)))
	if err != nil {
		return nil, err
	}
	partBySheet := resolveSheetParts(zr)
	byPart := make(map[string]map[string]cachedCellVal, len(bySheet))
	for name, vals := range bySheet {
		if part, ok := partBySheet[name]; ok {
			byPart[part] = vals
		}
	}
	if len(byPart) == 0 {
		return zipBytes, nil
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			return nil, err
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			return nil, err
		}
		name := strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")
		if vals, ok := byPart[name]; ok {
			data = patchSheetCachedValues(data, vals)
		}
		w, err := zw.Create(f.Name)
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(data); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

func resolveSheetParts(zr *zip.Reader) map[string]string {
	read := func(target string) []byte {
		for _, f := range zr.File {
			if strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/") == target {
				rc, err := f.Open()
				if err != nil {
					return nil
				}
				b, _ := io.ReadAll(rc)
				rc.Close()
				return b
			}
		}
		return nil
	}
	var rels struct {
		Items []struct {
			ID     string `xml:"Id,attr"`
			Target string `xml:"Target,attr"`
		} `xml:"Relationship"`
	}
	_ = xml.Unmarshal(read("xl/_rels/workbook.xml.rels"), &rels)
	idToTarget := map[string]string{}
	for _, r := range rels.Items {
		t := strings.TrimPrefix(strings.ReplaceAll(r.Target, "\\", "/"), "/")
		if !strings.HasPrefix(t, "xl/") {
			t = "xl/" + strings.TrimPrefix(t, "./")
		}
		idToTarget[r.ID] = t
	}
	var wb struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			RID  string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	_ = xml.Unmarshal(read("xl/workbook.xml"), &wb)
	out := make(map[string]string, len(wb.Sheets))
	for _, s := range wb.Sheets {
		if part, ok := idToTarget[s.RID]; ok {
			out[s.Name] = part
		}
	}
	return out
}

func patchSheetCachedValues(sheetXML []byte, vals map[string]cachedCellVal) []byte {
	res := reCellElement.ReplaceAllStringFunc(string(sheetXML), func(cell string) string {
		if !strings.Contains(cell, "<f") {
			return cell
		}
		m := reCellRefAttr.FindStringSubmatch(cell)
		if m == nil {
			return cell
		}
		cv, ok := vals[m[1]]
		if !ok {
			return cell
		}
		// Update opening <c ...> tag's t attribute.
		gt := strings.IndexByte(cell, '>')
		if gt < 0 {
			return cell
		}
		openTag := cell[:gt+1]
		body := cell[gt+1:]
		openTag = reCellType.ReplaceAllString(openTag, "")
		if cv.cellType != "" {
			openTag = openTag[:len(openTag)-1] + ` t="` + cv.cellType + `">`
		}
		var esc bytes.Buffer
		_ = xml.EscapeText(&esc, []byte(cv.val))
		vTag := "<v>" + esc.String() + "</v>"
		if reValElem.MatchString(body) {
			body = reValElem.ReplaceAllString(body, vTag)
		} else if endIdx := strings.LastIndex(body, "</c>"); endIdx >= 0 {
			body = body[:endIdx] + vTag + body[endIdx:]
		}
		return openTag + body
	})
	return []byte(res)
}

// readRecalc reads r from the package and evaluates every formula cell using
// excelize's pure-Go formula engine. Cells whose formulas call add-ins or
// functions excelize cannot evaluate keep their last saved value.
func (s *Sheet) readRecalc(ctx context.Context, r excel.Rect, want excel.Want) (*excel.Grid, error) {
	g, err := s.wb.pkg.ReadCells(s.name, r, want|excel.Formulas)
	if err != nil {
		return nil, err
	}
	f, err := s.wb.excelize()
	if err != nil {
		return nil, err
	}
	date1904 := false
	if props, err := f.GetWorkbookProps(); err == nil && props.Date1904 != nil {
		date1904 = *props.Date1904
	}
	isDate := map[int]bool{}
	var firstErr error
	n := 0
	g.Each(func(col, row int, c *excel.Cell) {
		if firstErr != nil || c.Formula == "" {
			return
		}
		if n++; n%256 == 0 {
			if err := ctx.Err(); err != nil {
				firstErr = err
				return
			}
		}
		cellName := excel.CellName(col, row)
		val, calcErr := f.CalcCellValue(s.name, cellName, excelize.Options{RawCellValue: true})
		if calcErr != nil {
			if errCode := extractExcelError(calcErr.Error()); errCode != "" {
				c.Kind, c.Value = excel.Error, errCode
			}
			return
		}
		if excel.IsErrorValue(val) {
			c.Kind, c.Value = excel.Error, val
			return
		}
		if val == "" {
			c.Kind, c.Value = excel.Empty, ""
			return
		}
		if strings.EqualFold(val, "TRUE") || strings.EqualFold(val, "FALSE") {
			c.Kind, c.Value = excel.Bool, strings.ToUpper(val)
			return
		}
		if num, perr := strconv.ParseFloat(val, 64); perr == nil {
			style, _ := f.GetCellStyle(s.name, cellName)
			date, seen := isDate[style]
			if !seen {
				date = styleIsDate(f, style)
				isDate[style] = date
			}
			if date {
				c.Kind, c.Value = excel.Date, excel.FormatSerialISO(num, date1904)
			} else {
				c.Kind, c.Value = excel.Number, excel.FormatNumber(num)
			}
			return
		}
		c.Kind, c.Value = excel.Text, val
	})
	if firstErr != nil {
		return nil, firstErr
	}
	if !want.Has(excel.Formulas) {
		for i := range g.Cells {
			g.Cells[i].Formula = ""
		}
	}
	return g, nil
}

func extractExcelError(msg string) string {
	for _, code := range []string{"#DIV/0!", "#REF!", "#NAME?", "#VALUE!", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"} {
		if strings.Contains(msg, code) {
			return code
		}
	}
	if strings.Contains(strings.ToLower(msg), "divide by zero") || strings.Contains(strings.ToLower(msg), "division by zero") {
		return "#DIV/0!"
	}
	return ""
}
