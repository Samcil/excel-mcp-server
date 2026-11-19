package ooxml

import (
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"strconv"
	"strings"
	"sync"

	"office-mcp/internal/excel"
)

// cellDecoding holds the workbook-wide tables needed to turn raw <c> elements
// into values: shared strings, which styles are dates, and the date system.
type cellDecoding struct {
	once     sync.Once
	strings  []string
	isDate   []bool // by cellXfs index (the s attribute)
	date1904 bool
	err      error
}

func (p *Package) decoding() (*cellDecoding, error) {
	d := &p.dec
	d.once.Do(func() {
		if d.strings, d.err = p.readSharedStrings(); d.err != nil {
			return
		}
		if d.isDate, d.err = p.readDateStyles(); d.err != nil {
			return
		}
		d.date1904, d.err = p.readDate1904()
	})
	return d, d.err
}

func (p *Package) open(part string) (io.ReadCloser, error) {
	f, ok := p.files[part]
	if !ok {
		return nil, fmt.Errorf("part %s: %w", part, excel.ErrNotFound)
	}
	return f.Open()
}

func (p *Package) readSharedStrings() ([]string, error) {
	rc, err := p.open("xl/sharedStrings.xml")
	if errors.Is(err, excel.ErrNotFound) {
		return nil, nil
	}
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	var out []string
	var cur strings.Builder
	inT, inPhonetic := false, false
	dec := xml.NewDecoder(rc)
	for {
		tok, err := dec.RawToken()
		if err == io.EOF {
			return out, nil
		}
		if err != nil {
			return nil, fmt.Errorf("sharedStrings.xml: %w", err)
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "si":
				cur.Reset()
			case "t":
				inT = true
			case "rPh": // phonetic guide text is not part of the string
				inPhonetic = true
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "si":
				out = append(out, unescapeXString(cur.String()))
			case "t":
				inT = false
			case "rPh":
				inPhonetic = false
			}
		case xml.CharData:
			if inT && !inPhonetic {
				cur.Write(t)
			}
		}
	}
}

func (p *Package) readDateStyles() ([]bool, error) {
	var doc struct {
		NumFmts struct {
			NumFmt []struct {
				ID   int    `xml:"numFmtId,attr"`
				Code string `xml:"formatCode,attr"`
			} `xml:"numFmt"`
		} `xml:"numFmts"`
		CellXfs struct {
			Xf []struct {
				NumFmtID int `xml:"numFmtId,attr"`
			} `xml:"xf"`
		} `xml:"cellXfs"`
	}
	if err := unmarshalPart(p.files, "xl/styles.xml", &doc); err != nil {
		if _, ok := p.files["xl/styles.xml"]; !ok {
			return nil, nil
		}
		return nil, fmt.Errorf("styles.xml: %w", err)
	}
	custom := make(map[int]string, len(doc.NumFmts.NumFmt))
	for _, f := range doc.NumFmts.NumFmt {
		custom[f.ID] = f.Code
	}
	out := make([]bool, len(doc.CellXfs.Xf))
	for i, xf := range doc.CellXfs.Xf {
		if code, ok := custom[xf.NumFmtID]; ok {
			out[i] = excel.NumberFormatIsDate(code)
		} else {
			out[i] = excel.BuiltInFormatIsDate(xf.NumFmtID)
		}
	}
	return out, nil
}

func (p *Package) readDate1904() (bool, error) {
	var doc struct {
		Pr struct {
			Date1904 string `xml:"date1904,attr"`
		} `xml:"workbookPr"`
	}
	if err := unmarshalPart(p.files, "xl/workbook.xml", &doc); err != nil {
		return false, err
	}
	return attrTrue(doc.Pr.Date1904), nil
}

// rawCell is one <c> element as it streams past.
type rawCell struct {
	col, row int
	style    int
	typ      string
	value    strings.Builder
	inline   strings.Builder
	formula  strings.Builder
	fType    string
	fRef     string
	fSI      string
	hasF     bool
	hasValue bool
}

func (c *rawCell) reset() {
	c.style, c.typ, c.fType, c.fRef, c.fSI = 0, "", "", "", ""
	c.hasF, c.hasValue = false, false
	c.value.Reset()
	c.inline.Reset()
	c.formula.Reset()
}

func decodeValue(c *rawCell, dec *cellDecoding) (string, excel.Kind) {
	switch c.typ {
	case "inlineStr":
		return unescapeXString(c.inline.String()), excel.Text
	}
	if !c.hasValue {
		return "", excel.Empty
	}
	v := c.value.String()
	switch c.typ {
	case "s":
		i, err := strconv.Atoi(v)
		if err != nil || i < 0 || i >= len(dec.strings) {
			return v, excel.Text
		}
		return dec.strings[i], excel.Text
	case "str":
		return unescapeXString(v), excel.Text
	case "b":
		if v == "1" {
			return "TRUE", excel.Bool
		}
		return "FALSE", excel.Bool
	case "e":
		return v, excel.Error
	case "d":
		return v, excel.Date
	}
	f, err := strconv.ParseFloat(v, 64)
	if err != nil {
		return v, excel.Text
	}
	if c.style >= 0 && c.style < len(dec.isDate) && dec.isDate[c.style] {
		return excel.FormatSerialISO(f, dec.date1904), excel.Date
	}
	return excel.FormatNumber(f), excel.Number
}

// unescapeXString decodes OOXML's ST_Xstring escaping, in which a character
// XML cannot carry is written as _xHHHH_ ("\r" is "_x000D_") and a literal
// "_x" that would otherwise be misread is protected as "_x005F_x".
func unescapeXString(s string) string {
	if !strings.Contains(s, "_x") {
		return s
	}
	var b strings.Builder
	b.Grow(len(s))
	for i := 0; i < len(s); {
		if i+7 <= len(s) && s[i] == '_' && s[i+1] == 'x' && s[i+6] == '_' {
			if n, err := strconv.ParseUint(s[i+2:i+6], 16, 16); err == nil {
				b.WriteRune(rune(n))
				i += 7
				continue
			}
		}
		b.WriteByte(s[i])
		i++
	}
	return b.String()
}

func attr(e xml.StartElement, local string) string {
	for _, a := range e.Attr {
		if a.Name.Local == local {
			return a.Value
		}
	}
	return ""
}

// SharedGroup is one shared-formula group: its master cell holds the formula
// text and Ref covers every cell that shares it.
type SharedGroup struct {
	MasterCol, MasterRow int
	Ref                  excel.Rect
	Formula              string // the master's, without "="
}

// ArrayFormula is one legacy (Ctrl+Shift+Enter) array formula: its anchor
// cell holds the formula and Ref covers every cell it fills.
type ArrayFormula struct {
	Col, Row int
	Ref      excel.Rect
	Formula  string // without "="
}

// SharedGroups lists a sheet's shared-formula groups. Editors need this
// because changing a group's master cell in excelize silently deletes the
// formula of every other cell in the group.
func (p *Package) SharedGroups(sheet string) ([]SharedGroup, error) {
	shared, _, err := p.FormulaBlocks(sheet)
	return shared, err
}

// FormulaBlocks lists a sheet's shared-formula groups and array formulas in
// one pass over the sheet part.
func (p *Package) FormulaBlocks(sheet string) ([]SharedGroup, []ArrayFormula, error) {
	entry, err := p.Sheet(sheet)
	if err != nil || entry.IsChart {
		return nil, nil, err
	}
	rc, err := p.open(entry.Part)
	if err != nil {
		return nil, nil, err
	}
	defer rc.Close()
	var shared []SharedGroup
	var arrays []ArrayFormula
	dec := xml.NewDecoder(rc)
	col, row := 0, 0
	var text *string // the formula text being read, if it opens a block
	for {
		tok, err := dec.RawToken()
		if err == io.EOF {
			return shared, arrays, nil
		}
		if err != nil {
			return nil, nil, fmt.Errorf("%s: %w", entry.Part, err)
		}
		switch t := tok.(type) {
		case xml.CharData:
			if text != nil {
				*text += string(t)
			}
		case xml.EndElement:
			if t.Name.Local == "f" {
				text = nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "row":
				row++
				if v := attr(t, "r"); v != "" {
					row, _ = strconv.Atoi(v)
				}
				col = 0
			case "c":
				col++
				if v := attr(t, "r"); v != "" {
					if cc, rr, err := excel.ParseCell(v); err == nil {
						col, row = cc, rr
					}
				}
			case "f":
				ref, err := excel.ParseRect(attr(t, "ref"))
				if err != nil {
					continue
				}
				switch attr(t, "t") {
				case "shared":
					shared = append(shared, SharedGroup{MasterCol: col, MasterRow: row, Ref: ref})
					text = &shared[len(shared)-1].Formula
				case "array":
					arrays = append(arrays, ArrayFormula{Col: col, Row: row, Ref: ref})
					text = &arrays[len(arrays)-1].Formula
				}
			}
		}
	}
}
