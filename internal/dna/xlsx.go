package dna

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"math"
	"path/filepath"
	"strconv"
	"strings"
)

// xlThemeOrder is how SpreadsheetML indexes theme colours: light and dark
// are swapped relative to the scheme's document order.
var xlThemeOrder = []string{"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}

func xlColor(th Theme, n *Node) string {
	if n == nil {
		return ""
	}
	var c RGB
	var ok bool
	switch {
	case n.Has("rgb"):
		c, ok = ParseHex(n.A("rgb"))
	case n.Has("theme"):
		i, _ := strconv.Atoi(n.A("theme"))
		if i >= 0 && i < len(xlThemeOrder) {
			c, ok = ParseHex(th.Colors[xlThemeOrder[i]])
		}
	}
	if !ok {
		return ""
	}
	if t, _ := strconv.ParseFloat(n.A("tint"), 64); t != 0 {
		h, s, l := c.HSL()
		if t < 0 {
			l *= 1 + t
		} else {
			l = l*(1-t) + t
		}
		c = fromHSL(h, s, l)
	}
	return c.Hex()
}

var builtinNumFmt = map[int]string{
	0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
	14: "m/d/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 22: "m/d/yyyy h:mm",
	37: "#,##0;(#,##0)", 38: "#,##0;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
	41: `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)`, 43: `_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)`, 49: "@",
}

// numFmtMeaning names what a number format communicates.
func numFmtMeaning(code string) string {
	low := strings.ToLower(code)
	var notes []string
	switch {
	case low == "general":
		return "unformatted"
	case low == "@":
		return "text"
	case strings.Contains(low, "%"):
		notes = append(notes, "percent")
	case strings.ContainsAny(low, "yd") && (strings.Contains(low, "yy") || strings.Contains(low, "mmm") || strings.Contains(low, "d-")):
		notes = append(notes, "date")
	case strings.Contains(code, "₵") || strings.Contains(code, "$") || strings.Contains(code, "£") || strings.Contains(code, "€") || strings.Contains(low, "gh"):
		notes = append(notes, "currency")
	case strings.Contains(low, `"x"`) || strings.HasSuffix(low, "x"):
		notes = append(notes, "multiple")
	case strings.Contains(low, "#,##0") || strings.Contains(low, "0"):
		notes = append(notes, "number")
	}
	if strings.HasPrefix(low, "_(") || strings.Contains(low, "_)") {
		notes = append(notes, "accounting alignment")
	}
	if strings.Contains(low, "(") && strings.Contains(low, ";") {
		notes = append(notes, "negatives in parentheses")
	}
	if strings.Contains(low, "[red]") {
		notes = append(notes, "negatives red")
	}
	if strings.Contains(low, `"-"`) || strings.Contains(low, `"–"`) {
		notes = append(notes, "zero as dash")
	}
	return strings.Join(notes, ", ")
}

type xf struct {
	font, fill, numFmt int
	bold               bool
	ink, bg, face      string
	size               float64
}

var sheetRoleWords = []struct{ key, role string }{
	{"cover", "cover"}, {"readme", "cover"}, {"about", "cover"}, {"contents", "cover"}, {"index", "cover"},
	{"dash", "dashboard"}, {"summary", "dashboard"}, {"overview", "dashboard"}, {"board", "dashboard"},
	{"input", "inputs"}, {"assum", "inputs"}, {"driver", "inputs"}, {"param", "inputs"},
	{"check", "checks"}, {"audit", "checks"}, {"recon", "checks"},
	{"scen", "scenarios"}, {"sens", "scenarios"}, {"data", "data"}, {"raw", "data"}, {"import", "data"},
	{"chart", "charts"}, {"note", "notes"}, {"gloss", "notes"},
}

// AuditBook reads a .xlsx/.xltx: theme, the styles actually applied (weighted
// by how many cells use them), modelling conventions, sheet presentation and
// print setup.
func AuditBook(file, exportDir string) (*BookAudit, []Diagnostic, error) {
	pk, err := OpenPkg(file)
	if err != nil {
		return nil, nil, err
	}
	base := filepath.Base(file)
	const wbPart = "xl/workbook.xml"
	wb := pk.XML(wbPart)
	if wb == nil {
		return nil, nil, fmt.Errorf("%s has no xl/workbook.xml", base)
	}
	b := &BookAudit{Path: file, Kind: "xlsx"}
	var diags []Diagnostic
	diag := func(level, code, format string, args ...any) {
		diags = append(diags, Diagnostic{Level: level, Code: code, Message: fmt.Sprintf(format, args...), Source: base})
	}
	thPart := pk.RelOfType(wbPart, "theme")
	th := parseTheme(pk.XML(thPart), thPart)
	b.Theme = th
	b.Names = len(wb.Child("definedNames").All("definedName"))

	// Style tables.
	st := pk.XML("xl/styles.xml")
	numFmts := map[int]string{}
	for k, v := range builtinNumFmt {
		numFmts[k] = v
	}
	for _, nf := range st.Child("numFmts").All("numFmt") {
		id, _ := strconv.Atoi(nf.A("numFmtId"))
		numFmts[id] = nf.A("formatCode")
	}
	fontEls, fillEls := st.Child("fonts").All("font"), st.Child("fills").All("fill")
	var xfs []xf
	for _, x := range st.Child("cellXfs").All("xf") {
		v := xf{}
		v.font, _ = strconv.Atoi(x.A("fontId"))
		v.fill, _ = strconv.Atoi(x.A("fillId"))
		v.numFmt, _ = strconv.Atoi(x.A("numFmtId"))
		if v.font < len(fontEls) {
			f := fontEls[v.font]
			v.face = f.Child("name").A("val")
			v.size, _ = strconv.ParseFloat(f.Child("sz").A("val"), 64)
			v.bold = f.Child("b") != nil && f.Child("b").A("val") != "0"
			v.ink = xlColor(th, f.Child("color"))
		}
		if v.fill < len(fillEls) {
			pf := fillEls[v.fill].Child("patternFill")
			if pt := pf.A("patternType"); pt != "" && pt != "none" && pt != "gray125" {
				v.bg = xlColor(th, pf.Child("fgColor"))
			}
		}
		xfs = append(xfs, v)
	}
	for _, cs := range st.Child("cellStyles").All("cellStyle") {
		if n := cs.A("name"); n != "" && n != "Normal" {
			b.NamedStyles = append(b.NamedStyles, n)
		}
	}
	for _, ts := range st.Child("tableStyles").All("tableStyle") {
		b.TableStyles = append(b.TableStyles, ts.A("name"))
	}

	faces, fills, inks, fmts := counter{}, counter{}, counter{}, counter{}
	headFill, headInk := counter{}, counter{}
	sizes := counter{}
	// Convention evidence: ink colour by what kind of cell it sits on.
	constInk, formulaInk, linkInk := counter{}, counter{}, counter{}
	constN, formulaN, linkN, generalNumeric, numericN := 0, 0, 0, 0, 0
	gridOff := 0

	wbRels := pk.Rels(wbPart)
	for _, sh := range wb.Child("sheets").All("sheet") {
		part := wbRels[sh.A("r:id")].Target
		data, ok := pk.Parts[part]
		if !ok {
			continue // chartsheets and dialog sheets have no cell grid
		}
		sp := SheetProfile{Name: sh.A("name"), State: sh.A("state"), Gridlines: true}
		dec := xml.NewDecoder(bytes.NewReader(data))
		var cur struct {
			s       int
			t       string
			formula bool
			ftext   string
			has     bool
			row     int
		}
		firstRow := 0
		inF := false
		flush := func() {
			if !cur.has {
				return
			}
			sp.Cells++
			v := xf{}
			if cur.s < len(xfs) {
				v = xfs[cur.s]
			}
			faces.add(v.face, 1)
			if v.size > 0 {
				sizes.add(strconv.FormatFloat(v.size, 'f', -1, 64), 1)
			}
			fills.add(v.bg, 1)
			inks.add(v.ink, 1)
			if firstRow == 0 {
				firstRow = cur.row
			}
			if cur.row == firstRow || cur.row == firstRow+1 {
				if v.bg != "" && v.bold {
					headFill.add(v.bg, 1)
					headInk.add(v.ink, 1)
				}
			}
			numeric := cur.t == "" || cur.t == "n"
			ink := v.ink
			if ink == "" {
				ink = "default"
			}
			switch {
			case cur.formula && strings.Contains(cur.ftext, "!"):
				sp.Formulas++
				linkN++
				linkInk.add(ink, 1)
			case cur.formula:
				sp.Formulas++
				formulaN++
				formulaInk.add(ink, 1)
			case numeric:
				constN++
				constInk.add(ink, 1)
			}
			if numeric || cur.formula {
				numericN++
				code := numFmts[v.numFmt]
				if code == "" {
					code = "General"
				}
				if code == "General" {
					generalNumeric++
				}
				fmts.add(code, 1)
			}
		}
		for {
			tok, err := dec.Token()
			if err == io.EOF {
				break
			}
			if err != nil {
				diag("error", "book.sheet-xml", "sheet %q is not well-formed XML: %v", sp.Name, err)
				break
			}
			switch t := tok.(type) {
			case xml.StartElement:
				at := func(name string) string {
					for _, a := range t.Attr {
						if a.Name.Local == name {
							return a.Value
						}
					}
					return ""
				}
				switch t.Name.Local {
				case "dimension":
					sp.Dimension = at("ref")
				case "tabColor":
					n := &Node{Attr: map[string]string{}}
					for _, a := range t.Attr {
						n.Attr[a.Name.Local] = a.Value
					}
					sp.TabColor = xlColor(th, n)
				case "pageSetUpPr":
					sp.FitToPage = at("fitToPage") == "1"
				case "sheetView":
					sp.Gridlines = at("showGridLines") != "0"
					sp.Zoom, _ = strconv.Atoi(at("zoomScale"))
				case "pane":
					if at("state") == "frozen" || at("state") == "frozenSplit" {
						sp.Freeze = at("topLeftCell")
					}
				case "row":
					cur.row, _ = strconv.Atoi(at("r"))
				case "c":
					cur.has, cur.formula, cur.ftext = false, false, ""
					cur.s, _ = strconv.Atoi(at("s"))
					cur.t = at("t")
				case "f":
					cur.formula, cur.has, inF = true, true, true
				case "v", "is":
					cur.has = true
				case "conditionalFormatting":
					sp.CondFormats++
				case "dataValidation":
					sp.Validations++
				case "pageSetup":
					sp.Landscape = at("orientation") == "landscape"
				case "tablePart":
					sp.Tables++
				case "sparklineGroup":
					sp.Sparklines++
				case "oddHeader", "oddFooter":
					var s string
					if dec.DecodeElement(&s, &t) == nil && s != "" {
						sp.HeaderFooter = strings.TrimSpace(sp.HeaderFooter + " " + clip(s, 80))
					}
				}
			case xml.CharData:
				if inF {
					cur.ftext += string(t)
				}
			case xml.EndElement:
				switch t.Name.Local {
				case "f":
					inF = false
				case "c":
					flush()
				}
			}
		}
		if sp.Cells > 0 {
			sp.FormulaShare = round(float64(sp.Formulas)/float64(sp.Cells), 3)
		}
		// Drawings: charts and pictures.
		if dp := pk.RelOfType(part, "drawing"); dp != "" {
			dx := pk.XML(dp)
			dRels := pk.Rels(dp)
			for _, gf := range dx.Find("graphicFrame") {
				if strings.HasSuffix(gf.First("graphicData").A("uri"), "/chart") {
					sp.Charts++
				}
			}
			for _, anchor := range dx.Kids {
				pic := anchor.Child("pic")
				if pic == nil {
					continue
				}
				sp.Images++
				row, _ := strconv.Atoi(anchor.Child("from", "row").Text)
				if m := dRels[pic.First("blip").A("r:embed")].Target; m != "" && row <= 6 {
					b.Logos = append(b.Logos, exportLogo(pk, base, m, "sheet "+strconv.Quote(sp.Name)+" top rows", 0.7, "picture anchored in the top rows of a sheet", exportDir))
				}
			}
		}
		for _, dn := range wb.Child("definedNames").All("definedName") {
			if dn.A("name") == "_xlnm.Print_Titles" && strings.Contains(dn.Text, sp.Name) {
				sp.PrintTitles = true
			}
		}
		if !sp.Gridlines {
			gridOff++
		}
		low := strings.ToLower(sp.Name)
		for _, kw := range sheetRoleWords {
			if strings.Contains(low, kw.key) {
				sp.Role, sp.RoleWhy = kw.role, "sheet name contains \""+kw.key+"\""
				break
			}
		}
		if sp.Role == "" {
			switch {
			case sp.Charts > 0 && sp.Cells < 60:
				sp.Role, sp.RoleWhy = "charts", "mostly charts"
			case sp.FormulaShare >= 0.4:
				sp.Role, sp.RoleWhy = "calculation", fmt.Sprintf("%.0f%% of cells are formulas", sp.FormulaShare*100)
			default:
				sp.Role, sp.RoleWhy = "data", "mostly constants"
			}
		}
		b.Sheets = append(b.Sheets, sp)
	}
	b.Logos = mergeLogos(b.Logos)

	b.FontUse, b.FillUse, b.InkUse = faces.ranked(6), fills.ranked(8), inks.ranked(8)
	b.NumFmtUse = fmts.ranked(10)
	for i := range b.NumFmtUse {
		b.NumFmtUse[i].Note = numFmtMeaning(b.NumFmtUse[i].Value)
	}
	if len(b.FontUse) > 0 {
		b.BodyFont = b.FontUse[0].Value
	}
	if r := sizes.ranked(1); len(r) > 0 {
		b.BodySize, _ = strconv.ParseFloat(r[0].Value, 64)
	}
	if r := headFill.ranked(1); len(r) > 0 {
		b.HeaderFill = r[0].Value
	}
	if r := headInk.ranked(1); len(r) > 0 {
		b.HeaderInk = r[0].Value
	}
	for _, s := range pk.XML("xl/sharedStrings.xml").Find("t") {
		for _, tk := range reToken.FindAllString(s.Text, -1) {
			if !contains(b.Tokens, tk) {
				b.Tokens = append(b.Tokens, tk)
			}
		}
	}

	// Conventions: a rule counts only when the evidence is lopsided.
	convention := func(name string, own counter, ownN int, others ...counter) {
		r := own.ranked(1)
		if len(r) == 0 || ownN < 5 || r[0].Value == "default" {
			return
		}
		if c, ok := ParseHex(r[0].Value); !ok || c.Chroma() < 0.2 {
			return // black or grey text is not a signal
		}
		leak, leakN := 0, 0
		for _, o := range others {
			leak += o[r[0].Value]
			for _, n := range o {
				leakN += n
			}
		}
		leakShare := 0.0
		if leakN > 0 {
			leakShare = float64(leak) / float64(leakN)
		}
		conf := r[0].Share * (1 - leakShare)
		if conf < 0.55 {
			return
		}
		c, _ := ParseHex(r[0].Value)
		b.Conventions = append(b.Conventions, CellConvention{Name: name,
			Rule:       fmt.Sprintf("%s are set in %s (%s)", name, r[0].Value, c.HueName()),
			Confidence: round(conf, 2),
			Evidence:   fmt.Sprintf("%d of %d such cells; the colour appears on %.0f%% of other cells", r[0].Count, ownN, leakShare*100)})
	}
	convention("hard-coded inputs", constInk, constN, formulaInk, linkInk)
	convention("cross-sheet links", linkInk, linkN, constInk, formulaInk)
	if len(b.Sheets) > 0 && gridOff*10 >= len(b.Sheets)*8 {
		b.Conventions = append(b.Conventions, CellConvention{Name: "gridlines", Rule: "gridlines are switched off; structure comes from fills and rules",
			Confidence: round(float64(gridOff)/float64(len(b.Sheets)), 2), Evidence: fmt.Sprintf("%d of %d sheets", gridOff, len(b.Sheets))})
	}
	neg := 0
	for _, u := range b.NumFmtUse {
		if strings.Contains(u.Note, "parentheses") {
			neg += u.Count
		}
	}
	if numericN > 0 && neg*10 >= numericN*3 {
		b.Conventions = append(b.Conventions, CellConvention{Name: "negatives", Rule: "negative numbers are shown in parentheses",
			Confidence: round(math.Min(1, float64(neg)/float64(numericN)*1.5), 2), Evidence: fmt.Sprintf("%d of %d numeric cells", neg, numericN)})
	}

	// Diagnostics.
	if numericN >= 20 && generalNumeric*2 > numericN {
		diag("warn", "book.unformatted-numbers", "%d of %d numeric cells use the General format; units and precision are left to chance", generalNumeric, numericN)
	}
	if len(b.NamedStyles) == 0 {
		diag("info", "book.no-named-styles", "no named cell styles; formatting is applied cell by cell and cannot be restyled centrally")
	}
	if len(b.Sheets) > 0 && gridOff == 0 {
		diag("info", "book.gridlines-on", "every sheet shows default gridlines")
	}
	if formulaN+linkN >= 10 && len(b.Conventions) == 0 {
		diag("info", "book.no-input-convention", "inputs and formulas are not distinguished by colour; a reader cannot tell what is safe to change")
	}
	if b.BodyFont != "" && !FontInstalled(b.BodyFont) {
		diag("warn", "font.not-installed", "workbook font %q is not installed; Excel will substitute it", b.BodyFont)
	}
	return b, diags, nil
}
