package exceledit

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/brand"
	"office-mcp/internal/excel"
	"office-mcp/internal/render"
	"office-mcp/internal/tool"
)

type polishArgs struct {
	tool.Workbook
	Sheet          string `json:"sheet,omitempty" jsonschema:"Polish only this sheet (default: every visible non-chart worksheet in the workbook)"`
	Theme          string `json:"theme,omitempty" jsonschema:"Visual theme when brandPath is omitted: editorial (default: warm paper, near-black ink, forest accent), cobalt/tillflow (deep navy header, ice tint, royal cobalt accent), wallstreet (classic IB navy/blue/green), minimal (Tufte print-first), or obsidian (warm paper with vermilion accent),enum=editorial,enum=cobalt,enum=tillflow,enum=wallstreet,enum=minimal,enum=obsidian"`
	BrandPath      string `json:"brandPath,omitempty" jsonschema:"Optional path to a brand.json kit (from office_template) or an existing company .css/.pptx/.docx/.xlsx/.zip file to apply its exact palette and typography to the workbook"`
	SemanticColors *bool  `json:"semanticColors,omitempty" jsonschema:"Color hardcoded numeric inputs blue, same-sheet formulas ink/black, cross-sheet formulas forest green, external links orange, errors crimson (default: true)"`
	HideGridlines  *bool  `json:"hideGridlines,omitempty" jsonschema:"Hide worksheet gridlines for clean presentation (default: true)"`
	FreezeHeader   *bool  `json:"freezeHeader,omitempty" jsonschema:"Freeze rows above the data table below the detected header row (default: true)"`
	AutoFit        *bool  `json:"autoFit,omitempty" jsonschema:"Auto-fit column widths from formatted display text so no headings or numbers clip (default: true)"`
	PrintFit       *bool  `json:"printFit,omitempty" jsonschema:"Configure landscape fit-to-1-page-wide print layout (default: true)"`
}

func (a *polishArgs) Normalize() error {
	if a.Theme == "" {
		a.Theme = "editorial"
	}
	return tool.First(
		a.ResolvePath(),
		tool.OneOf("theme", a.Theme, "editorial", "cobalt", "tillflow", "wallstreet", "minimal", "obsidian"),
	)
}

var polishSpec = tool.Spec[polishArgs]{
	Name:   "excel_polish",
	Title:  "Polish workbook formatting",
	Effect: tool.Destroys,
	Description: `Transform raw worksheets into publication-grade financial or executive tables in a single call.

Automatically detects title banners, subtitle/unit legends, section subheaders, column header rows, data rows, metric summary rows, and monetary total rows, then applies consistent typography, semantic financial modeling font colors (blue inputs, near-black formulas, green cross-sheet links), horizontal hairline borders, thin-top / double-bottom accounting underlines strictly on monetary/count totals, subtle row banding, generous row heights, auto-fitted column widths, hidden gridlines, frozen header panes, and landscape fit-to-page print setup.`,
	Run: runPolish,
}

type polishTheme struct {
	fontFamily  string
	ink         string
	mutedText   string
	headerFill  string
	headerText  string
	headerRule  string
	sectionFill string
	sectionText string
	zebraFill   string
	totalFill   string
	hairline    string
	inputBlue   string
	crossGreen  string
	extOrange   string
	errRed      string
	titleSize   int
	headerSize  int
	bodySize    int
	titleHeight float64
	subHeight   float64
	headHeight  float64
	secHeight   float64
	bodyHeight  float64
	totalHeight float64
}

func getPolishTheme(name string) polishTheme {
	return polishThemeFromBrand(brand.Preset(name), name)
}

func polishThemeFromBrand(bk brand.BrandKit, presetName string) polishTheme {
	bk.Normalize()
	bodyFont := bk.EffectiveFont("body", true)
	if strings.EqualFold(presetName, "minimal") {
		return polishTheme{
			fontFamily: bodyFont, ink: bk.Palette.Ink, mutedText: bk.Palette.InkMuted,
			headerFill: "", headerText: bk.Palette.Ink, headerRule: bk.Palette.Ink,
			sectionFill: bk.Palette.Surface, sectionText: bk.Palette.Ink,
			zebraFill: "", totalFill: bk.Palette.Surface, hairline: bk.Palette.Rule,
			inputBlue: bk.Palette.InputBlue, crossGreen: bk.Palette.CrossGreen, extOrange: bk.Palette.WarnAmber, errRed: bk.Palette.ErrRed,
			titleSize: 14, headerSize: 10, bodySize: 10,
			titleHeight: 28, subHeight: 20, headHeight: 25, secHeight: 22, bodyHeight: 20, totalHeight: 23,
		}
	}
	return polishTheme{
		fontFamily: bodyFont, ink: bk.Palette.Ink, mutedText: bk.Palette.InkMuted,
		headerFill: bk.Palette.AccentDeep, headerText: bk.Palette.InkOnDark, headerRule: bk.Palette.Accent,
		sectionFill: bk.Palette.SurfaceAlt, sectionText: bk.Palette.AccentDeep,
		zebraFill: bk.Palette.Surface, totalFill: bk.Palette.SurfaceAlt, hairline: bk.Palette.Rule,
		inputBlue: bk.Palette.InputBlue, crossGreen: bk.Palette.CrossGreen, extOrange: bk.Palette.WarnAmber, errRed: bk.Palette.ErrRed,
		titleSize: 14, headerSize: 10, bodySize: 10,
		titleHeight: 29, subHeight: 20, headHeight: 26, secHeight: 23, bodyHeight: 21, totalHeight: 24,
	}
}

func boolOr(p *bool, def bool) bool {
	if p == nil {
		return def
	}
	return *p
}

func runPolish(ctx context.Context, env *tool.Env, a *polishArgs) (*tool.Result, error) {
	res := tool.New()
	bk, err := brand.Resolve(a.BrandPath, a.Theme)
	if err != nil {
		return nil, err
	}
	presetHint := a.Theme
	if a.BrandPath != "" {
		presetHint = ""
	}
	th := polishThemeFromBrand(bk, presetHint)
	label := bk.Name
	if a.BrandPath == "" {
		label = a.Theme
	}
	semantic := boolOr(a.SemanticColors, true)
	hideGrid := boolOr(a.HideGridlines, true)
	freezeHdr := boolOr(a.FreezeHeader, true)
	autoFit := boolOr(a.AutoFit, true)
	printFit := boolOr(a.PrintFit, true)

	var polished []string
	err = edit(ctx, env, a.Path, res, func(wb excel.Workbook) error {
		infos, err := wb.Sheets(ctx)
		if err != nil {
			return err
		}
		names, _ := wb.Names(ctx)
		for _, info := range infos {
			if info.IsChart || info.UsedRange.IsZero() {
				continue
			}
			if a.Sheet != "" {
				if !strings.EqualFold(info.Name, a.Sheet) {
					continue
				}
			} else if info.Visibility != excel.Visible {
				continue
			}
			sh, err := wb.Sheet(ctx, info.Name)
			if err != nil {
				return err
			}
			ed, ok := sh.(excel.SheetEditor)
			if !ok {
				return fmt.Errorf("the %s backend cannot style sheets: %w", wb.Backend(), excel.ErrUnsupported)
			}
			cl := render.NewClassifier(info.Name, names, infos)
			if err := polishOneSheet(ctx, sh, ed, info.UsedRange, cl, th, semantic, hideGrid, freezeHdr, autoFit, printFit); err != nil {
				return fmt.Errorf("polish %s: %w", info.Name, err)
			}
			polished = append(polished, info.Name)
		}
		if len(polished) == 0 {
			if a.Sheet != "" {
				return fmt.Errorf("sheet %q not found or empty", a.Sheet)
			}
			return fmt.Errorf("workbook has no non-empty visible worksheets to polish")
		}
		if rc, ok := wb.(interface{ RecalculateCache() error }); ok {
			_ = rc.RecalculateCache()
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	res.Linef("Polished **%d** sheet(s) with `%s` theme: %s.", len(polished), label, strings.Join(polished, ", "))
	return res, nil
}

func polishOneSheet(
	ctx context.Context,
	sh excel.Sheet,
	ed excel.SheetEditor,
	used excel.Rect,
	cl *render.Classifier,
	th polishTheme,
	semantic, hideGrid, freezeHdr, autoFit, printFit bool,
) error {
	if used.Cells() > 250_000 {
		return fmt.Errorf("sheet range %s is too large (%d cells) for full-sheet polish", used, used.Cells())
	}
	grid, err := sh.Read(ctx, used, excel.Values|excel.Formulas)
	if err != nil {
		return err
	}

	// Detect optional title banner row (row 1) and optional subtitle/legend row (row 2).
	headerRow := used.Row1
	titleRow := 0
	subtitleRow := 0
	if used.Rows() >= 3 && used.Cols() >= 2 {
		r0NonEmpty := countRowNonEmpty(grid, 0)
		r1NonEmpty := countRowNonEmpty(grid, 1)
		if r0NonEmpty == 1 && grid.Row(0)[0].Kind == excel.Text {
			titleRow = used.Row1
			if r1NonEmpty == 1 && grid.Row(1)[0].Kind == excel.Text && used.Rows() >= 4 {
				subtitleRow = used.Row1 + 1
				headerRow = used.Row1 + 2
				if countRowNonEmpty(grid, 2) == 0 && used.Rows() >= 5 {
					headerRow = used.Row1 + 3
				}
			} else if r1NonEmpty == 0 && used.Rows() >= 4 {
				headerRow = used.Row1 + 2
			} else {
				headerRow = used.Row1 + 1
			}
		}
	}

	bTrue := true
	bFalse := false
	vCenter := "center"
	hLeft := "left"
	hRight := "right"

	// 1. Base typography + vertical centering across the used range.
	if err := ed.SetStyle(ctx, used, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Size: &th.bodySize, Color: &th.ink},
		Alignment: &excel.Alignment{Vertical: &vCenter},
	}); err != nil {
		return err
	}

	// 2. Title banner row & optional subtitle/unit legend row: merge across table width so long titles never clip.
	if titleRow > 0 {
		tr := excel.Rect{Col1: used.Col1, Row1: titleRow, Col2: used.Col2, Row2: titleRow}
		if used.Cols() > 1 {
			if fe, ok := sh.(excel.FeatureEditor); ok {
				_ = fe.MergeCells(ctx, tr)
			}
		}
		border := []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule}}
		if subtitleRow > 0 {
			border = nil
		}
		if err := ed.SetStyle(ctx, tr, &excel.CellStyle{
			Font:      &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Size: &th.titleSize, Color: &th.ink},
			Border:    border,
			Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
		}); err != nil {
			return err
		}
		_ = ed.SetRowHeight(ctx, titleRow, titleRow, th.titleHeight)
	}
	if subtitleRow > 0 {
		sr := excel.Rect{Col1: used.Col1, Row1: subtitleRow, Col2: used.Col2, Row2: subtitleRow}
		if used.Cols() > 1 {
			if fe, ok := sh.(excel.FeatureEditor); ok {
				_ = fe.MergeCells(ctx, sr)
			}
		}
		subSz := max(9, th.bodySize-1)
		_ = ed.SetStyle(ctx, sr, &excel.CellStyle{
			Font:      &excel.FontStyle{Family: &th.fontFamily, Italic: &bTrue, Size: &subSz, Color: &th.mutedText},
			Border:    []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule}},
			Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
		})
		_ = ed.SetRowHeight(ctx, subtitleRow, subtitleRow, th.subHeight)
	}

	// 3. Header row styling.
	styleHeaderRow := func(hRow int) {
		hr := excel.Rect{Col1: used.Col1, Row1: hRow, Col2: used.Col2, Row2: hRow}
		hStyle := &excel.CellStyle{
			Font: &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Size: &th.headerSize, Color: &th.headerText},
			Border: []excel.Border{
				{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule},
			},
			Alignment: &excel.Alignment{Vertical: &vCenter, WrapText: &bTrue},
		}
		if th.headerFill != "" {
			hStyle.Fill = &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.headerFill}}
		}
		_ = ed.SetStyle(ctx, hr, hStyle)
		_ = ed.SetRowHeight(ctx, hRow, hRow, th.headHeight)

		// Align header columns to match the first populated data row below.
		for probe := hRow + 1; probe <= min(used.Row2, hRow+4); probe++ {
			pCells := grid.Row(probe - used.Row1)
			if countRowNonEmpty(grid, probe-used.Row1) < 2 {
				continue
			}
			for cIdx := 0; cIdx < used.Cols(); cIdx++ {
				align := hLeft
				if pCells[cIdx].Kind == excel.Number || pCells[cIdx].Formula != "" {
					align = hRight
				}
				cellRect := excel.Rect{Col1: used.Col1 + cIdx, Row1: hRow, Col2: used.Col1 + cIdx, Row2: hRow}
				_ = ed.SetStyle(ctx, cellRect, &excel.CellStyle{Alignment: &excel.Alignment{Horizontal: &align, Vertical: &vCenter, WrapText: &bTrue}})
			}
			break
		}
	}

	if headerRow <= used.Row2 && isHeaderLikeRow(grid, headerRow-used.Row1) {
		styleHeaderRow(headerRow)
	}

	// 4. Data rows, section subheaders, metric summary rows, & monetary total rows.
	dataIdx := 0
	prevWasBlank := false
	for rOff := headerRow - used.Row1 + 1; rOff < used.Rows(); rOff++ {
		absRow := used.Row1 + rOff
		rowCells := grid.Row(rOff)
		nonEmpty := countRowNonEmpty(grid, rOff)
		if nonEmpty == 0 {
			prevWasBlank = true
			_ = ed.SetRowHeight(ctx, absRow, absRow, 10)
			continue
		}

		// Secondary table header block after a blank separator row (common on Executive Dashboards!).
		if prevWasBlank && nonEmpty >= 3 && isHeaderLikeRow(grid, rOff) {
			styleHeaderRow(absRow)
			prevWasBlank = false
			dataIdx = 0
			continue
		}
		prevWasBlank = false

		rowRect := excel.Rect{Col1: used.Col1, Row1: absRow, Col2: used.Col2, Row2: absRow}

		// Section subheader row: single text label in Column A, empty across Columns B..End.
		if nonEmpty == 1 && rowCells[0].Kind == excel.Text && rowCells[0].Formula == "" && used.Cols() >= 2 {
			st := &excel.CellStyle{
				Font: &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Size: &th.bodySize, Color: &th.sectionText},
				Border: []excel.Border{
					{Type: excel.BorderTypeTop, Style: excel.BorderStyleContinuous, Color: th.hairline},
					{Type: excel.BorderTypeBottom, Style: excel.BorderStyleContinuous, Color: th.headerRule},
				},
				Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
			}
			if th.sectionFill != "" {
				st.Fill = &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.sectionFill}}
			}
			_ = ed.SetStyle(ctx, rowRect, st)
			_ = ed.SetRowHeight(ctx, absRow, absRow, th.secHeight)
			dataIdx = 0
			continue
		}

		total := isMonetaryTotalRow(rowCells)
		metricSummary := !total && isMetricSummaryRow(rowCells)

		switch {
		case total:
			st := &excel.CellStyle{
				Font: &excel.FontStyle{Bold: &bTrue},
				Border: []excel.Border{
					{Type: excel.BorderTypeTop, Style: excel.BorderStyleContinuous, Color: th.ink},
					{Type: excel.BorderTypeBottom, Style: excel.BorderStyleDouble, Color: th.ink},
				},
			}
			if th.totalFill != "" {
				st.Fill = &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.totalFill}}
			}
			_ = ed.SetStyle(ctx, rowRect, st)
			_ = ed.SetRowHeight(ctx, absRow, absRow, th.totalHeight)
			dataIdx = 0
		case metricSummary:
			st := &excel.CellStyle{
				Font: &excel.FontStyle{Bold: &bTrue, Italic: &bTrue, Color: &th.mutedText},
				Border: []excel.Border{
					{Type: excel.BorderTypeBottom, Style: excel.BorderStyleContinuous, Color: th.hairline},
				},
			}
			_ = ed.SetStyle(ctx, rowRect, st)
			_ = ed.SetRowHeight(ctx, absRow, absRow, th.bodyHeight)
		default:
			st := &excel.CellStyle{
				Font: &excel.FontStyle{Bold: &bFalse},
				Border: []excel.Border{
					{Type: excel.BorderTypeBottom, Style: excel.BorderStyleHair, Color: th.hairline},
				},
			}
			if th.zebraFill != "" && dataIdx%2 == 1 {
				st.Fill = &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.zebraFill}}
			}
			_ = ed.SetStyle(ctx, rowRect, st)
			_ = ed.SetRowHeight(ctx, absRow, absRow, th.bodyHeight)
			dataIdx++
		}

		// Per-cell alignment + semantic financial modeling color coding.
		for cOff := 0; cOff < used.Cols(); cOff++ {
			cell := &rowCells[cOff]
			if cell.Kind == excel.Empty && cell.Formula == "" {
				continue
			}
			cellRect := excel.Rect{Col1: used.Col1 + cOff, Row1: absRow, Col2: used.Col1 + cOff, Row2: absRow}
			align := hLeft
			if cell.Kind == excel.Number || cell.Kind == excel.Date || cell.Formula != "" {
				align = hRight
			}
			cs := &excel.CellStyle{Alignment: &excel.Alignment{Horizontal: &align, Vertical: &vCenter}}
			if semantic {
				switch cls := cl.Classify(cell); cls {
				case render.Input, render.DateInput:
					if cOff > 0 || !looksLikeYear(cell.Value) {
						c := th.inputBlue
						cs.Font = &excel.FontStyle{Color: &c}
					}
				case render.CrossSheet:
					c := th.crossGreen
					cs.Font = &excel.FontStyle{Color: &c}
				case render.External:
					c := th.extOrange
					cs.Font = &excel.FontStyle{Color: &c}
				case render.Error:
					c := th.errRed
					cs.Font = &excel.FontStyle{Color: &c, Bold: &bTrue}
				case render.Label:
					if cOff == used.Cols()-1 && used.Cols() >= 3 && !total {
						c := th.mutedText
						cs.Font = &excel.FontStyle{Color: &c}
					}
				}
			}
			_ = ed.SetStyle(ctx, cellRect, cs)
		}
	}

	// 5. Sheet-level chrome: gridlines, frozen header, auto-fit columns, print layout.
	if fe, ok := sh.(excel.FeatureEditor); ok {
		if hideGrid {
			_ = fe.SetGridLines(ctx, false)
		}
		if freezeHdr && headerRow < used.Row2 && isHeaderLikeRow(grid, headerRow-used.Row1) {
			_ = fe.SetFreezePanes(ctx, 0, headerRow)
		}
		if autoFit {
			fitRect := excel.Rect{Col1: used.Col1, Row1: headerRow, Col2: used.Col2, Row2: used.Row2}
			if fitRect.Row1 > fitRect.Row2 {
				fitRect = used
			}
			_ = fe.AutoFitColumns(ctx, fitRect, 13, 50)
		}
		if printFit {
			_ = fe.SetPrintFit(ctx, true, 1, 0)
		}
	}
	return nil
}

func isCellPopulated(c excel.Cell) bool {
	if c.Formula != "" {
		return true
	}
	if c.Kind == excel.Empty {
		return false
	}
	if c.Kind == excel.Text && strings.TrimSpace(c.Value) == "" {
		return false
	}
	return true
}

func countRowNonEmpty(g *excel.Grid, rOff int) int {
	n := 0
	for _, c := range g.Row(rOff) {
		if isCellPopulated(c) {
			n++
		}
	}
	return n
}

func isHeaderLikeRow(g *excel.Grid, rOff int) bool {
	if rOff < 0 || rOff >= g.Rect.Rows() {
		return false
	}
	textCells, nonEmpty := 0, 0
	for _, c := range g.Row(rOff) {
		if !isCellPopulated(c) {
			continue
		}
		nonEmpty++
		if c.Kind == excel.Text && c.Formula == "" {
			textCells++
		}
	}
	return nonEmpty >= 2 && textCells*2 >= nonEmpty
}

func isRatioOrRateLabel(lbl string) bool {
	for _, kw := range []string{"%", "margin", "ratio", "multiple", "yoy", "cagr", "growth", "retention", "nrr", "grr", "churn", "payback", "ltv", "rule of 40", "share", "mix"} {
		if strings.Contains(lbl, kw) {
			return true
		}
	}
	return false
}

// isMonetaryTotalRow returns true strictly for monetary or count total rows
// (never percentage margins or valuation multiples).
func isMonetaryTotalRow(row []excel.Cell) bool {
	if len(row) == 0 {
		return false
	}
	lbl := strings.ToLower(strings.TrimSpace(row[0].Value))
	if isRatioOrRateLabel(lbl) {
		return false
	}
	for _, kw := range []string{
		"total", "subtotal", "gross profit", "ebitda", "operating income", "ebit",
		"net income", "free cash flow", "ending cash", "net cash flow",
		"implied enterprise value", "implied equity value", "grand total", "expected cash",
	} {
		if strings.Contains(lbl, kw) {
			return true
		}
	}
	sumFormulas := 0
	for _, c := range row[1:] {
		if strings.HasPrefix(strings.ToUpper(c.Formula), "=SUM(") {
			sumFormulas++
		}
	}
	return sumFormulas >= 2
}

func isMetricSummaryRow(row []excel.Cell) bool {
	if len(row) == 0 {
		return false
	}
	lbl := strings.ToLower(strings.TrimSpace(row[0].Value))
	for _, kw := range []string{"margin", "yoy growth", "cagr", "ltv / cac", "ltv:cac", "rule of 40", "variance"} {
		if strings.Contains(lbl, kw) {
			return true
		}
	}
	return false
}

func looksLikeYear(v string) bool {
	return len(v) == 4 && (strings.HasPrefix(v, "19") || strings.HasPrefix(v, "20"))
}
