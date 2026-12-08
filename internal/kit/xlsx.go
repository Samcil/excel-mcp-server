package kit

import (
	"fmt"
	"sort"
	"strings"
)

// BookStyle is one named cell style. Named styles are what make a workbook
// a template: they appear in Excel's Cell Styles gallery, survive copy and
// paste, and can be re-skinned in one place.
type BookStyle struct {
	Name, Purpose  string
	Font           string // role: display, body, serif, mono
	Size           float64
	Bold, Italic   bool
	Color, Fill    string
	Top, Bottom    string // "hair:RRGGBB", "thin:RRGGBB", "medium:RRGGBB"
	NumFmt         string
	HAlign, VAlign string
	Indent         int
	Wrap           bool
	Sample         any
}

// BookStyles is the cell style sheet of the brand.
func BookStyles(t Tokens) []BookStyle {
	cur := t.Spec.Voice.Currency
	money := `#,##0_);(#,##0);"–"_)`
	if cur != "" {
		money = `"` + cur + `"#,##0_);("` + cur + `"#,##0);"–"_)`
	}
	num := `#,##0_);(#,##0);"–"_)`
	pct := `0.0%_);(0.0%);"–"_)`
	hair, firm := "hair:"+t.Rule, "thin:"+t.Ink
	return []BookStyle{
		{Name: "Normal", Purpose: "Body text and labels", Font: "body", Size: 10, Color: t.Ink, VAlign: "center", Sample: "Label"},
		{Name: "Brand Title", Purpose: "Sheet title, one per sheet", Font: "display", Size: 22, Bold: true, Color: t.Ink, VAlign: "center", Sample: "Sheet title"},
		{Name: "Brand Subtitle", Purpose: "The human line under a title", Font: "serif", Size: 13, Italic: true, Color: t.Accent, VAlign: "center", Sample: "What this sheet answers"},
		{Name: "Brand Kicker", Purpose: "Monospace label above a title", Font: "mono", Size: 8, Color: t.Accent, VAlign: "center", Sample: "01 / SECTION"},
		{Name: "Brand Section", Purpose: "Section band heading", Font: "display", Size: 10.5, Bold: true, Color: t.Ink, Bottom: "medium:" + t.Ink, VAlign: "center", Sample: "Section"},
		{Name: "Brand Column Head", Purpose: "Column heading of a table", Font: "mono", Size: 8, Color: t.Muted, Bottom: firm, HAlign: "right", VAlign: "center", Wrap: true, Sample: "FY26"},
		{Name: "Brand Row Head", Purpose: "Left heading of a table", Font: "mono", Size: 8, Color: t.Muted, Bottom: firm, HAlign: "left", VAlign: "center", Sample: "LINE"},
		{Name: "Brand Text", Purpose: "Table row label", Font: "body", Size: 10, Color: t.Ink, Bottom: hair, VAlign: "center", Sample: "Row label"},
		{Name: "Brand Number", Purpose: "Calculated number; negatives in brackets", Font: "body", Size: 10, Color: t.Ink, Bottom: hair, NumFmt: num, HAlign: "right", VAlign: "center", Sample: 12480},
		{Name: "Brand Currency", Purpose: "Calculated money", Font: "body", Size: 10, Color: t.Ink, Bottom: hair, NumFmt: money, HAlign: "right", VAlign: "center", Sample: 349},
		{Name: "Brand Percent", Purpose: "Calculated ratio", Font: "body", Size: 10, Color: t.Ink, Bottom: hair, NumFmt: pct, HAlign: "right", VAlign: "center", Sample: 0.184},
		{Name: "Brand Input", Purpose: "Typed assumption: the only cells to edit", Font: "body", Size: 10, Color: t.Input, Fill: t.Surface, Bottom: hair, NumFmt: num, HAlign: "right", VAlign: "center", Sample: 199},
		{Name: "Brand Input Percent", Purpose: "Typed assumption, ratio", Font: "body", Size: 10, Color: t.Input, Fill: t.Surface, Bottom: hair, NumFmt: pct, HAlign: "right", VAlign: "center", Sample: 0.025},
		{Name: "Brand Total", Purpose: "Total row", Font: "body", Size: 10, Bold: true, Color: t.Ink, Top: firm, NumFmt: num, HAlign: "right", VAlign: "center", Sample: 98200},
		{Name: "Brand Total Label", Purpose: "Label of a total row", Font: "body", Size: 10, Bold: true, Color: t.Ink, Top: firm, VAlign: "center", Sample: "Total"},
		{Name: "Brand KPI Value", Purpose: "Headline figure", Font: "display", Size: 22, Bold: true, Color: t.Accent, Top: "medium:" + t.Accent, NumFmt: num, HAlign: "left", VAlign: "center", Sample: 1284},
		{Name: "Brand KPI Label", Purpose: "What a headline figure measures", Font: "mono", Size: 8, Color: t.Ink, VAlign: "center", Sample: "ACTIVE SHOPS"},
		{Name: "Brand Note", Purpose: "Source lines, caveats, footers", Font: "body", Size: 8.5, Color: t.Muted, VAlign: "top", Wrap: true, Sample: "Source: management accounts"},
		{Name: "Brand Check OK", Purpose: "Integrity check that passes", Font: "mono", Size: 8.5, Bold: true, Color: t.Positive, Bottom: hair, HAlign: "right", VAlign: "center", Sample: "OK"},
		{Name: "Brand Check Fail", Purpose: "Integrity check that fails", Font: "mono", Size: 8.5, Bold: true, Color: t.Negative, Bottom: hair, HAlign: "right", VAlign: "center", Sample: "CHECK"},
	}
}

type idTable struct {
	ids  map[string]int
	list []string
}

func (d *idTable) id(xml string) int {
	if d.ids == nil {
		d.ids = map[string]int{}
	}
	if i, ok := d.ids[xml]; ok {
		return i
	}
	d.ids[xml] = len(d.list)
	d.list = append(d.list, xml)
	return len(d.list) - 1
}

func (d *idTable) xml(tag string) string {
	return fmt.Sprintf(`<%s count="%d">%s</%s>`, tag, len(d.list), strings.Join(d.list, ""), tag)
}

func sideXML(side, spec string) string {
	if spec == "" {
		return "<" + side + "/>"
	}
	style, color, _ := strings.Cut(spec, ":")
	return fmt.Sprintf(`<%s style="%s"><color rgb="FF%s"/></%s>`, side, style, color, side)
}

// bookStylesXML writes styles.xml. Cell style i is cellXfs index i.
func bookStylesXML(t Tokens, styles []BookStyle) string {
	var fonts, fills, borders idTable
	fills.id(`<fill><patternFill patternType="none"/></fill>`)
	fills.id(`<fill><patternFill patternType="gray125"/></fill>`)
	numFmts, fmtID := map[string]int{}, 164
	var fmtOrder []string
	face := map[string]string{"display": t.Display, "body": t.Body, "serif": t.Serif, "mono": t.Mono}
	var styleXfs, cellXfs, names strings.Builder
	for i, s := range styles {
		f := "<font>"
		if s.Bold {
			f += "<b/>"
		}
		if s.Italic {
			f += "<i/>"
		}
		f += fmt.Sprintf(`<sz val="%g"/><color rgb="FF%s"/><name val="%s"/><family val="2"/>`, s.Size, s.Color, esc(face[s.Font]))
		switch s.Font {
		case "body":
			f += `<scheme val="minor"/>`
		case "display":
			f += `<scheme val="major"/>`
		}
		f += "</font>"
		fontID := fonts.id(f)
		fillID := 0
		if s.Fill != "" {
			fillID = fills.id(`<fill><patternFill patternType="solid"><fgColor rgb="FF` + s.Fill + `"/><bgColor indexed="64"/></patternFill></fill>`)
		}
		borderID := borders.id("<border><left/><right/>" + sideXML("top", s.Top) + sideXML("bottom", s.Bottom) + "<diagonal/></border>")
		nf := 0
		if s.NumFmt != "" {
			if _, ok := numFmts[s.NumFmt]; !ok {
				numFmts[s.NumFmt] = fmtID
				fmtOrder = append(fmtOrder, s.NumFmt)
				fmtID++
			}
			nf = numFmts[s.NumFmt]
		}
		align := `<alignment`
		if s.HAlign != "" {
			align += ` horizontal="` + s.HAlign + `"`
		}
		if s.VAlign != "" {
			align += ` vertical="` + s.VAlign + `"`
		}
		if s.Indent > 0 {
			align += fmt.Sprintf(` indent="%d"`, s.Indent)
		}
		if s.Wrap {
			align += ` wrapText="1"`
		}
		align += "/>"
		attrs := fmt.Sprintf(`numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"`, nf, fontID, fillID, borderID)
		styleXfs.WriteString(`<xf ` + attrs + `>` + align + `</xf>`)
		fmt.Fprintf(&cellXfs, `<xf %s xfId="%d">%s</xf>`, attrs, i, align)
		builtin := ""
		if s.Name == "Normal" {
			builtin = ` builtinId="0"`
		}
		fmt.Fprintf(&names, `<cellStyle name="%s" xfId="%d"%s/>`, esc(s.Name), i, builtin)
	}
	var nf strings.Builder
	for _, code := range fmtOrder {
		fmt.Fprintf(&nf, `<numFmt numFmtId="%d" formatCode="%s"/>`, numFmts[code], esc(code))
	}
	n := len(styles)
	return xmlHead + `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
		fmt.Sprintf(`<numFmts count="%d">%s</numFmts>`, len(fmtOrder), nf.String()) + fonts.xml("fonts") + fills.xml("fills") + borders.xml("borders") +
		fmt.Sprintf(`<cellStyleXfs count="%d">%s</cellStyleXfs><cellXfs count="%d">%s</cellXfs><cellStyles count="%d">%s</cellStyles>`, n, styleXfs.String(), n, cellXfs.String(), n, names.String()) +
		`<dxfs count="2"><dxf><font><color rgb="FF` + t.Positive + `"/></font></dxf><dxf><font><color rgb="FF` + t.Negative + `"/></font></dxf></dxfs>` +
		`<tableStyles count="0" defaultTableStyle="TableStyleLight1" defaultPivotStyle="PivotStyleLight16"/>` +
		`<colors><mruColors><color rgb="FF` + t.Accent + `"/><color rgb="FF` + t.AccentDeep + `"/><color rgb="FF` + t.AccentSoft + `"/><color rgb="FF` + t.Ink + `"/><color rgb="FF` + t.Surface + `"/></mruColors></colors></styleSheet>`
}

// sheetB builds one worksheet.
type sheetB struct {
	name      string
	cells     map[[2]int]string // [row, col] -> <c> element
	heights   map[int]float64
	widths    []float64
	merges    []string
	freeze    string // top-left cell of the scrolling pane
	tab       string
	landscape bool
	styles    map[string]int
	strs      *idTable
	foot      string
}

func colName(c int) string {
	s := ""
	for c > 0 {
		c--
		s = string(rune('A'+c%26)) + s
		c /= 26
	}
	return s
}

func ref(col, row int) string { return fmt.Sprintf("%s%d", colName(col), row) }

// set writes a value: string, number, or "=formula".
func (s *sheetB) set(col, row int, v any, style string) {
	st := s.styles[style]
	r := ref(col, row)
	var c string
	switch x := v.(type) {
	case nil:
		c = fmt.Sprintf(`<c r="%s" s="%d"/>`, r, st)
	case string:
		if strings.HasPrefix(x, "=") {
			c = fmt.Sprintf(`<c r="%s" s="%d"><f>%s</f></c>`, r, st, esc(x[1:]))
		} else {
			c = fmt.Sprintf(`<c r="%s" s="%d" t="s"><v>%d</v></c>`, r, st, s.strs.id(`<si><t xml:space="preserve">`+esc(x)+`</t></si>`))
		}
	default:
		c = fmt.Sprintf(`<c r="%s" s="%d"><v>%v</v></c>`, r, st, x)
	}
	s.cells[[2]int{row, col}] = c
}

// band styles a run of empty cells so borders run the full width of a table.
func (s *sheetB) band(col0, col1, row int, style string) {
	for c := col0; c <= col1; c++ {
		if _, ok := s.cells[[2]int{row, c}]; !ok {
			s.set(c, row, nil, style)
		}
	}
}

func (s *sheetB) xml() string {
	var b strings.Builder
	b.WriteString(xmlHead + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr>`)
	if s.tab != "" {
		b.WriteString(`<tabColor rgb="FF` + s.tab + `"/>`)
	}
	b.WriteString(`<pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" zoomScale="100" workbookViewId="0">`)
	if s.freeze != "" {
		var col, row int
		letters := strings.TrimRight(s.freeze, "0123456789")
		fmt.Sscanf(strings.TrimPrefix(s.freeze, letters), "%d", &row)
		for _, ch := range letters {
			col = col*26 + int(ch-'A'+1)
		}
		attrs := ""
		pane := "bottomLeft"
		if col > 1 {
			attrs += fmt.Sprintf(` xSplit="%d"`, col-1)
			pane = "bottomRight"
		}
		if row > 1 {
			attrs += fmt.Sprintf(` ySplit="%d"`, row-1)
		} else {
			pane = "topRight"
		}
		fmt.Fprintf(&b, `<pane%s topLeftCell="%s" activePane="%s" state="frozen"/>`, attrs, s.freeze, pane)
	}
	b.WriteString(`</sheetView></sheetViews><sheetFormatPr defaultRowHeight="18" customHeight="1"/><cols>`)
	for i, w := range s.widths {
		fmt.Fprintf(&b, `<col min="%d" max="%d" width="%g" customWidth="1"/>`, i+1, i+1, w)
	}
	b.WriteString(`</cols><sheetData>`)
	rows := map[int][]int{}
	for k := range s.cells {
		rows[k[0]] = append(rows[k[0]], k[1])
	}
	for r := range s.heights {
		if _, ok := rows[r]; !ok {
			rows[r] = nil
		}
	}
	order := make([]int, 0, len(rows))
	for r := range rows {
		order = append(order, r)
	}
	sort.Ints(order)
	for _, r := range order {
		ht := ""
		if h, ok := s.heights[r]; ok {
			ht = fmt.Sprintf(` ht="%g" customHeight="1"`, h)
		}
		fmt.Fprintf(&b, `<row r="%d"%s>`, r, ht)
		sort.Ints(rows[r])
		for _, c := range rows[r] {
			b.WriteString(s.cells[[2]int{r, c}])
		}
		b.WriteString(`</row>`)
	}
	b.WriteString(`</sheetData>`)
	if len(s.merges) > 0 {
		fmt.Fprintf(&b, `<mergeCells count="%d">`, len(s.merges))
		for _, m := range s.merges {
			b.WriteString(`<mergeCell ref="` + m + `"/>`)
		}
		b.WriteString(`</mergeCells>`)
	}
	orient := "portrait"
	if s.landscape {
		orient = "landscape"
	}
	b.WriteString(`<printOptions horizontalCentered="1"/><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.7" header="0.3" footer="0.35"/>` +
		`<pageSetup paperSize="9" orientation="` + orient + `" fitToWidth="1" fitToHeight="0"/>` +
		`<headerFooter><oddFooter>&amp;L&amp;8` + esc(esc(s.foot)) + `&amp;R&amp;8&amp;A · &amp;P / &amp;N</oddFooter></headerFooter></worksheet>`)
	return b.String()
}

// buildBookParts assembles the workbook template: a cover, a summary with a
// KPI band and a ledger, a data sheet, and a living style guide.
func buildBookParts(t Tokens, template bool) map[string][]byte {
	styles := BookStyles(t)
	idx := map[string]int{}
	for i, s := range styles {
		idx[s.Name] = i
	}
	strs := &idTable{}
	mk := func(name string, widths ...float64) *sheetB {
		return &sheetB{name: name, cells: map[[2]int]string{}, heights: map[int]float64{}, widths: widths, styles: idx, strs: strs, tab: t.Accent, foot: t.Footer}
	}

	cover := mk("Cover", 3, 26, 16, 16, 16, 16, 16, 3)
	cover.tab = t.AccentDeep
	cover.set(2, 2, "{{kicker}}", "Brand Kicker")
	cover.set(2, 4, "{{title}}", "Brand Title")
	cover.heights[4] = 36
	cover.set(2, 5, "{{subtitle}}", "Brand Subtitle")
	cover.heights[5] = 24
	cover.set(2, 7, "{{date}}  ·  {{author}}  ·  {{status}}", "Brand Kicker")
	cover.set(2, 9, "Contents", "Brand Section")
	cover.band(2, 7, 9, "Brand Section")
	for i, row := range [][2]string{{"Summary", "Headline figures and the ledger behind them"}, {"Data", "The rows everything else is calculated from"}, {"Styles", "The named cell styles of this template and when to use each"}} {
		cover.set(2, 10+i, row[0], "Brand Text")
		cover.set(3, 10+i, row[1], "Brand Text")
		cover.band(2, 7, 10+i, "Brand Text")
	}
	cover.set(2, 15, "Conventions", "Brand Section")
	cover.band(2, 7, 15, "Brand Section")
	for i, row := range []struct {
		sample any
		style  string
		note   string
	}{{199, "Brand Input", "Typed assumption. The only cells meant to be edited."}, {12480, "Brand Number", "Calculated. Never overwrite a formula with a number."},
		{98200, "Brand Total", "Total of the rows above it."}, {"OK", "Brand Check OK", "Integrity check. Every check reads OK before the file is sent."}} {
		cover.set(2, 16+i, row.sample, row.style)
		cover.set(3, 16+i, row.note, "Brand Text")
		cover.band(3, 7, 16+i, "Brand Text")
	}
	cover.set(2, 22, t.Footer, "Brand Note")
	cover.merges = append(cover.merges, "B22:G22")

	sum := mk("Summary", 3, 26, 14, 14, 14, 14, 14, 14, 14, 14, 3)
	sum.landscape = true
	sum.freeze = "C12"
	sum.set(2, 2, "01 / SUMMARY", "Brand Kicker")
	sum.set(2, 3, "{{title}}", "Brand Title")
	sum.heights[3] = 34
	sum.set(2, 4, "{{subtitle}}", "Brand Subtitle")
	sum.heights[4] = 22
	for i := 0; i < 4; i++ {
		// Four figures under one rule that runs the width of the ledger below
		// (B to J): each takes two columns and the last takes the remainder.
		c, last := 2+i*2, 3+i*2
		if i == 3 {
			last = 10
		}
		sum.set(c, 6, fmt.Sprintf("{{kpi%d_value}}", i+1), "Brand KPI Value")
		sum.band(c, last, 6, "Brand KPI Value")
		sum.set(c, 7, fmt.Sprintf("{{kpi%d_label}}", i+1), "Brand KPI Label")
		sum.set(c, 8, fmt.Sprintf("{{kpi%d_note}}", i+1), "Brand Note")
		sum.merges = append(sum.merges, fmt.Sprintf("%s:%s", ref(c, 8), ref(c+1, 8)))
	}
	sum.heights[6], sum.heights[8] = 38, 30
	sum.set(2, 10, "{{table_title}}", "Brand Section")
	sum.band(2, 10, 10, "Brand Section")
	sum.set(2, 11, "LINE", "Brand Row Head")
	for c := 3; c <= 10; c++ {
		sum.set(c, 11, fmt.Sprintf("P%d", c-2), "Brand Column Head")
	}
	for r := 12; r <= 19; r++ {
		sum.set(2, r, nil, "Brand Text")
		sum.band(3, 10, r, "Brand Number")
	}
	sum.set(2, 20, "Total", "Brand Total Label")
	for c := 3; c <= 10; c++ {
		sum.set(c, 20, fmt.Sprintf("=SUM(%s:%s)", ref(c, 12), ref(c, 19)), "Brand Total")
	}
	sum.set(2, 22, "{{source}}", "Brand Note")
	sum.merges = append(sum.merges, "B22:J22")

	data := mk("Data", 3, 14, 26, 16, 14, 14, 14, 3)
	data.landscape = true
	data.freeze = "B5"
	data.set(2, 2, "02 / DATA", "Brand Kicker")
	data.set(2, 4, "DATE", "Brand Row Head")
	data.set(3, 4, "ITEM", "Brand Row Head")
	data.set(4, 4, "CATEGORY", "Brand Row Head")
	for i, h := range []string{"QUANTITY", "UNIT PRICE", "AMOUNT"} {
		data.set(5+i, 4, h, "Brand Column Head")
	}
	for r := 5; r <= 24; r++ {
		data.band(2, 4, r, "Brand Text")
		data.set(5, r, nil, "Brand Input")
		data.set(6, r, nil, "Brand Input")
		data.set(7, r, fmt.Sprintf("=%s*%s", ref(5, r), ref(6, r)), "Brand Currency")
	}
	data.set(2, 25, "Total", "Brand Total Label")
	data.band(2, 6, 25, "Brand Total Label")
	data.set(7, 25, "=SUM(G5:G24)", "Brand Total")

	guide := mk("Styles", 3, 24, 18, 60, 3)
	guide.set(2, 2, "03 / STYLES", "Brand Kicker")
	guide.set(2, 3, t.Name+" cell styles", "Brand Title")
	guide.heights[3] = 34
	guide.set(2, 5, "STYLE", "Brand Row Head")
	guide.set(3, 5, "SAMPLE", "Brand Column Head")
	guide.set(4, 5, "USE IT FOR", "Brand Row Head")
	for i, s := range styles {
		r := 6 + i
		guide.set(2, r, s.Name, "Brand Text")
		guide.set(3, r, s.Sample, s.Name)
		guide.set(4, r, s.Purpose, "Brand Text")
		if s.Size > 14 {
			guide.heights[r] = 34
		}
	}

	sheets := []*sheetB{cover, sum, data, guide}
	parts := map[string][]byte{}
	var wbSheets, ct strings.Builder
	relItems := [][3]string{}
	for i, s := range sheets {
		n := i + 1
		fmt.Fprintf(&wbSheets, `<sheet name="%s" sheetId="%d" r:id="rId%d"/>`, esc(s.name), n, n)
		relItems = append(relItems, [3]string{fmt.Sprintf("rId%d", n), relOD + "worksheet", fmt.Sprintf("worksheets/sheet%d.xml", n)})
		fmt.Fprintf(&ct, `<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`, n)
	}
	// Sheets render after the string table is complete, so ids are stable.
	for i, s := range sheets {
		parts[fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1)] = []byte(s.xml())
	}
	relItems = append(relItems, [3]string{"rId10", relOD + "styles", "styles.xml"}, [3]string{"rId11", relOD + "theme", "theme/theme1.xml"}, [3]string{"rId12", relOD + "sharedStrings", "sharedStrings.xml"})
	parts["xl/_rels/workbook.xml.rels"] = rels(relItems...)
	parts["xl/workbook.xml"] = []byte(xmlHead + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
		`<workbookPr defaultThemeVersion="166925"/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="16200" activeTab="0"/></bookViews><sheets>` + wbSheets.String() + `</sheets>` +
		`<definedNames><definedName name="Data_Rows">Data!$B$5:$G$24</definedName><definedName name="Summary_Ledger">Summary!$B$12:$J$19</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`)
	parts["xl/styles.xml"] = []byte(bookStylesXML(t, styles))
	parts["xl/theme/theme1.xml"] = []byte(themeXML(t))
	parts["xl/sharedStrings.xml"] = []byte(xmlHead + fmt.Sprintf(`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="%d" uniqueCount="%d">`, len(strs.list), len(strs.list)) + strings.Join(strs.list, "") + `</sst>`)
	parts["_rels/.rels"] = rels([3]string{"rId1", relOD + "officeDocument", "xl/workbook.xml"},
		[3]string{"rId2", "package/2006/relationships/metadata/core-properties", "docProps/core.xml"}, [3]string{"rId3", relOD + "extended-properties", "docProps/app.xml"})
	parts["docProps/core.xml"] = []byte(coreProps(t.Name+" workbook template", t.Name))
	parts["docProps/app.xml"] = []byte(xmlHead + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>office-mcp brand kit</Application><Company>` + esc(t.Name) + `</Company></Properties>`)
	main := "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
	if template {
		main = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
	}
	parts["[Content_Types].xml"] = []byte(xmlHead + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
		`<Override PartName="/xl/workbook.xml" ContentType="` + main + `"/>` + ct.String() +
		`<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` +
		`<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>` +
		`<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`)
	return parts
}
