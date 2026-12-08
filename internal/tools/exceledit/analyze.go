package exceledit

import (
	"bytes"
	"context"
	"fmt"
	"math"
	"os"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/analysis"
	"office-mcp/internal/brand"
	"office-mcp/internal/excel"
	"office-mcp/internal/render"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

type analyzeArgs struct {
	tool.Workbook
	Op          string    `json:"op" jsonschema:"audit: institutional model health linter (score 0-100, hardcoded magic numbers in formulas, broken formula rows, errors, volatile functions, unused names); sensitivity: 2-way sensitivity matrix over rowInput × colInput for output (optionally writes a heatmap sheet); goal_seek: numerical solver finding the exact byChanging input that hits targetValue in output; tornado: 1-way ±shockPct driver ranking for output (auto-discovers inputs if omitted; optionally writes a Tornado chart sheet),enum=audit,enum=sensitivity,enum=goal_seek,enum=tornado"`
	Output      string    `json:"output,omitempty" jsonschema:"For sensitivity, goal_seek, tornado: target output cell or defined name (e.g. Executive_Summary!B6)"`
	RowInput    string    `json:"rowInput,omitempty" jsonschema:"For sensitivity: input cell or defined name for table rows (e.g. WACC or Assumptions!B6)"`
	RowValues   []float64 `json:"rowValues,omitempty" jsonschema:"For sensitivity: numeric values to test along rows"`
	ColInput    string    `json:"colInput,omitempty" jsonschema:"For sensitivity: input cell or defined name for table columns (e.g. GrowthRate or Assumptions!B3)"`
	ColValues   []float64 `json:"colValues,omitempty" jsonschema:"For sensitivity: numeric values to test along columns"`
	ByChanging  string    `json:"byChanging,omitempty" jsonschema:"For goal_seek: input cell or defined name to solve for"`
	TargetValue *float64  `json:"targetValue,omitempty" jsonschema:"For goal_seek: desired numeric value for output"`
	Apply       bool      `json:"apply,omitempty" jsonschema:"For goal_seek: write the solved input value into the workbook and refresh cached values (default: false)"`
	Inputs      []string  `json:"inputs,omitempty" jsonschema:"For tornado: list of input cells or defined names to shock (if omitted, auto-discovers numeric inputs)"`
	ShockPct    float64   `json:"shockPct,omitempty" jsonschema:"For tornado: relative shock size, e.g. 0.10 for ±10% (default: 0.10)"`
	WriteSheet  string    `json:"writeSheet,omitempty" jsonschema:"For sensitivity or tornado: optional sheet name to create/replace with a styled analysis table, heatmap/data-bars and chart"`
	Theme       string    `json:"theme,omitempty" jsonschema:"Visual theme for writeSheet when brandPath is omitted (editorial, cobalt, tillflow, wallstreet, minimal, obsidian)"`
	BrandPath   string    `json:"brandPath,omitempty" jsonschema:"Optional path to a brand.json kit or company .css/.pptx/.docx/.xlsx/.zip file to style writeSheet"`
	tool.Format
}

var analyzeOps = []string{"audit", "sensitivity", "goal_seek", "tornado"}

func (a *analyzeArgs) Normalize() error {
	if err := tool.First(a.ResolvePath(), tool.OneOf("op", a.Op, analyzeOps...), a.Format.Check()); err != nil {
		return err
	}
	if a.Op == "" {
		return fmt.Errorf("op is required (%s)", strings.Join(analyzeOps, ", "))
	}
	if a.ShockPct <= 0 {
		a.ShockPct = 0.10
	}
	switch a.Op {
	case "sensitivity":
		if a.Output == "" || a.RowInput == "" || a.ColInput == "" || len(a.RowValues) == 0 || len(a.ColValues) == 0 {
			return fmt.Errorf("op=sensitivity needs output, rowInput, rowValues, colInput and colValues")
		}
		if len(a.RowValues)*len(a.ColValues) > 400 {
			return fmt.Errorf("sensitivity grid too large (%d scenarios; max 400)", len(a.RowValues)*len(a.ColValues))
		}
	case "goal_seek":
		if a.Output == "" || a.ByChanging == "" || a.TargetValue == nil {
			return fmt.Errorf("op=goal_seek needs output, byChanging and targetValue")
		}
	case "tornado":
		if a.Output == "" {
			return fmt.Errorf("op=tornado needs output")
		}
	}
	return nil
}

var analyzeSpec = tool.Spec[analyzeArgs]{
	Name:   "excel_analyze",
	Title:  "Audit, sensitivity, goal seek & tornado analysis",
	Effect: tool.Destroys,
	Description: `Institutional financial & quantitative modeling engine running in pure Go over live workbook formulas.

op=audit grades model health (0-100) and flags hardcoded magic numbers buried inside formulas, broken formula consistency in rows/columns, formula errors, volatile functions, unused defined names and hidden sheets.
op=sensitivity evaluates a 2-way sensitivity matrix (rowInput × colInput → output) in milliseconds without mutating the workbook unless writeSheet is given (which writes a styled heatmap sheet with 3-color conditional formatting).
op=goal_seek solves numerically for the exact byChanging input that produces targetValue in output (with local sensitivity derivative; set apply=true to save the solution).
op=tornado shocks each driver ±shockPct (auto-discovering numeric inputs when inputs is omitted), ranks drivers by impact swing, and optionally writes a styled Tornado sheet with data bars and a bar chart.`,
	Run: runAnalyze,
}

func runAnalyze(ctx context.Context, env *tool.Env, a *analyzeArgs) (*tool.Result, error) {
	switch a.Op {
	case "audit":
		return runAudit(ctx, env, a)
	case "sensitivity":
		return runSensitivity(ctx, env, a)
	case "goal_seek":
		return runGoalSeek(ctx, env, a)
	case "tornado":
		return runTornado(ctx, env, a)
	}
	return nil, fmt.Errorf("unsupported op %q", a.Op)
}

// --- 1. MODEL HEALTH AUDIT ------------------------------------------------

type auditFinding struct {
	Severity string `json:"severity"` // high, medium, low
	Category string `json:"category"`
	Location string `json:"location"`
	Detail   string `json:"detail"`
}

type auditReport struct {
	Score    int            `json:"score"`
	Grade    string         `json:"grade"`
	Sheets   int            `json:"sheets"`
	Formulas int            `json:"formulas"`
	Findings []auditFinding `json:"findings"`
}

var (
	reStringLit   = regexp.MustCompile(`"(?:""|[^"])*"`)
	reQuotedSheet = regexp.MustCompile(`'(?:''|[^'])*'!`)
	reCellOrIdent = regexp.MustCompile(`[A-Za-z_][A-Za-z0-9_.]*\$?[0-9]*|\$[A-Za-z]+\$?[0-9]+`)
	reBareNumber  = regexp.MustCompile(`(?:\^)?\b\d+(?:\.\d+)?(?:[eE][+-]?\d+)?\b`)
)

func runAudit(ctx context.Context, env *tool.Env, a *analyzeArgs) (*tool.Result, error) {
	var rep *auditReport
	err := env.Store.ReadWorkbook(ctx, a.Path, store.Saved, func(wb excel.Workbook) error {
		infos, err := wb.Sheets(ctx)
		if err != nil {
			return err
		}
		names, _ := wb.Names(ctx)
		var scanned []*analysis.Sheet
		totalFormulas := 0
		for _, info := range infos {
			if info.IsChart || info.UsedRange.IsZero() {
				continue
			}
			sh, err := wb.Sheet(ctx, info.Name)
			if err != nil {
				continue
			}
			g, err := sh.Read(ctx, info.UsedRange, excel.Values|excel.Formulas)
			if err != nil {
				continue
			}
			s := analysis.Scan(info, g, false)
			scanned = append(scanned, s)
			totalFormulas += len(s.Formulas)
		}
		m := analysis.NewModel(infos, scanned, names)

		var findings []auditFinding
		score := 100

		// 1. Formula errors and #REF!
		errCells := 0
		for _, s := range m.Sheets {
			for i := range s.Formulas {
				fc := &s.Formulas[i]
				if fc.Kind == excel.Error || s.Patterns.Get(fc.Pattern).RefError {
					errCells++
					if errCells <= 15 {
						findings = append(findings, auditFinding{
							Severity: "high",
							Category: "formula_error",
							Location: excel.QuoteSheet(s.Name()) + "!" + excel.CellName(int(fc.Col), int(fc.Row)),
							Detail:   fmt.Sprintf("%s → %s", fc.Formula, fc.Value),
						})
					}
				}
			}
		}
		if errCells > 0 {
			score -= min(30, errCells*10)
		}

		// 2. Broken / missing-sheet defined names & unused defined names.
		brokenNames, unusedNames := 0, 0
		for _, n := range m.Names.List {
			if n.Builtin {
				continue
			}
			switch n.Status {
			case analysis.NameBroken, analysis.NameMissingSheet:
				brokenNames++
				findings = append(findings, auditFinding{
					Severity: "high",
					Category: "broken_name",
					Location: n.Name,
					Detail:   fmt.Sprintf("%s (%s)", n.Status, n.Detail),
				})
			case analysis.NameOK, analysis.NameNoData:
				if n.Uses == 0 {
					unusedNames++
					if unusedNames <= 10 {
						findings = append(findings, auditFinding{
							Severity: "low",
							Category: "unused_name",
							Location: n.Name,
							Detail:   fmt.Sprintf("Defined as %s but not referenced by any formula", n.RefersTo),
						})
					}
				}
			}
		}
		score -= min(20, brokenNames*10)
		score -= min(6, unusedNames*2)

		// 3. Hardcoded magic numbers buried inside formulas.
		magicCount := 0
		for _, s := range m.Sheets {
			for i := range s.Formulas {
				fc := &s.Formulas[i]
				if nums := findMagicNumbers(fc.Formula); len(nums) > 0 {
					magicCount++
					if magicCount <= 12 {
						findings = append(findings, auditFinding{
							Severity: "medium",
							Category: "hardcoded_in_formula",
							Location: excel.QuoteSheet(s.Name()) + "!" + excel.CellName(int(fc.Col), int(fc.Row)),
							Detail:   fmt.Sprintf("Magic literal(s) [%s] inside %s — move to an Assumptions cell", strings.Join(nums, ", "), fc.Formula),
						})
					}
				}
			}
		}
		if magicCount > 0 {
			score -= min(18, magicCount*3)
		}

		// 4. Broken formula consistency along columns (a constant or outlier formula inside a formula span).
		inconsistent := 0
		for _, s := range m.Sheets {
			colPats := map[int32]map[int32]int{}
			colMinRow := map[int32]int32{}
			colMaxRow := map[int32]int32{}
			for i := range s.Formulas {
				fc := &s.Formulas[i]
				if colPats[fc.Col] == nil {
					colPats[fc.Col] = map[int32]int{}
					colMinRow[fc.Col], colMaxRow[fc.Col] = fc.Row, fc.Row
				}
				colPats[fc.Col][fc.Pattern]++
				if fc.Row < colMinRow[fc.Col] {
					colMinRow[fc.Col] = fc.Row
				}
				if fc.Row > colMaxRow[fc.Col] {
					colMaxRow[fc.Col] = fc.Row
				}
			}
			for col, pats := range colPats {
				domPat, domCount := int32(-1), 0
				for p, n := range pats {
					if n > domCount {
						domPat, domCount = p, n
					}
				}
				if domCount < 3 {
					continue
				}
				// Check for numeric constants interrupting the interior of this formula column.
				for i := range s.Constants {
					cc := &s.Constants[i]
					if cc.Col == col && cc.Kind == excel.Number && cc.Row > colMinRow[col] && cc.Row < colMaxRow[col] {
						inconsistent++
						if inconsistent <= 10 {
							findings = append(findings, auditFinding{
								Severity: "high",
								Category: "broken_formula_column",
								Location: excel.QuoteSheet(s.Name()) + "!" + excel.CellName(int(cc.Col), int(cc.Row)),
								Detail:   fmt.Sprintf("Hardcoded constant %s interrupts a column of %d matching formulas (%s)", cc.Value, domCount, s.Patterns.Get(domPat).Key),
							})
						}
					}
				}
			}
		}
		if inconsistent > 0 {
			score -= min(24, inconsistent*8)
		}

		// 5. Volatile functions.
		volatileCount := 0
		for _, s := range m.Sheets {
			for _, f := range s.Families() {
				if f.Pattern.Volatile {
					volatileCount += f.Count
					loc := excel.QuoteSheet(s.Name())
					if len(f.Rects) > 0 {
						loc += "!" + f.Rects[0].String()
					}
					findings = append(findings, auditFinding{
						Severity: "low",
						Category: "volatile_function",
						Location: loc,
						Detail:   fmt.Sprintf("%d cell(s) use volatile functions (%s)", f.Count, strings.Join(f.Pattern.Functions, ", ")),
					})
				}
			}
		}
		if volatileCount > 0 {
			score -= min(8, 4)
		}

		// 6. Hidden sheets note.
		for _, info := range infos {
			if info.Visibility != excel.Visible {
				findings = append(findings, auditFinding{
					Severity: "low",
					Category: "hidden_sheet",
					Location: info.Name,
					Detail:   fmt.Sprintf("Sheet visibility is %s", info.Visibility),
				})
			}
		}

		score = max(0, score)
		rep = &auditReport{
			Score:    score,
			Grade:    gradeOf(score),
			Sheets:   len(infos),
			Formulas: totalFormulas,
			Findings: findings,
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	if a.JSON() {
		return tool.JSON(rep), nil
	}
	r := tool.New()
	r.Heading(2, "Model Health Audit — %d/100 (%s)", rep.Score, rep.Grade)
	r.Linef("%d sheet(s) · %d formula cell(s) · %d finding(s).", rep.Sheets, rep.Formulas, len(rep.Findings))
	if len(rep.Findings) == 0 {
		r.Linef("No modeling hygiene issues found: zero errors, zero buried magic numbers, zero broken formula columns, zero broken names.")
		return r, nil
	}
	rows := make([][]string, len(rep.Findings))
	for i, f := range rep.Findings {
		rows[i] = []string{strings.ToUpper(f.Severity), f.Category, f.Location, f.Detail}
	}
	r.Table([]string{"Severity", "Category", "Location", "Detail"}, rows)
	return r, nil
}

func findMagicNumbers(formula string) []string {
	clean := reStringLit.ReplaceAllString(formula, "")
	clean = reQuotedSheet.ReplaceAllString(clean, " ")
	clean = reCellOrIdent.ReplaceAllString(clean, " ")
	var found []string
	seen := map[string]bool{}
	for _, tok := range reBareNumber.FindAllString(clean, -1) {
		if strings.HasPrefix(tok, "^") {
			continue // discount period exponent like ^1, ^2, ^5
		}
		v, err := strconv.ParseFloat(tok, 64)
		if err != nil {
			continue
		}
		switch v {
		case 0, 1, 2, 3, 4, 5, 10, 12, 100, 360, 365:
			continue
		}
		if !seen[tok] {
			seen[tok] = true
			found = append(found, tok)
		}
	}
	return found
}

func gradeOf(score int) string {
	switch {
	case score >= 95:
		return "A+"
	case score >= 90:
		return "A"
	case score >= 80:
		return "B"
	case score >= 70:
		return "C"
	case score >= 60:
		return "D"
	default:
		return "F"
	}
}

// --- IN-MEMORY PURE-GO EVALUATOR HELPER -----------------------------------

type evalEngine struct {
	raw []byte
}

func loadEvalEngine(path string) (*evalEngine, error) {
	raw, err := os.ReadFile(path)
	if err != nil {
		return nil, err
	}
	return &evalEngine{raw: raw}, nil
}

func (e *evalEngine) open() (*excelize.File, error) {
	return excelize.OpenReader(bytes.NewReader(e.raw))
}

func (e *evalEngine) resolveSingleCell(f *excelize.File, ref string) (sheet, cell string, label string, err error) {
	ref = strings.TrimSpace(ref)
	for _, dn := range f.GetDefinedName() {
		if strings.EqualFold(dn.Name, ref) {
			target := strings.TrimPrefix(strings.TrimSpace(dn.RefersTo), "=")
			if idx := strings.LastIndexByte(target, '!'); idx >= 0 {
				sh := strings.Trim(target[:idx], "'")
				c := strings.ReplaceAll(target[idx+1:], "$", "")
				if colon := strings.IndexByte(c, ':'); colon >= 0 {
					c = c[:colon]
				}
				return sh, c, dn.Name, nil
			}
		}
	}
	if idx := strings.LastIndexByte(ref, '!'); idx >= 0 {
		sh := strings.Trim(ref[:idx], "'")
		c := strings.ReplaceAll(ref[idx+1:], "$", "")
		return sh, c, ref, nil
	}
	return "", "", "", fmt.Errorf("reference %q must be a defined name or sheet-qualified cell (e.g. Assumptions!B6)", ref)
}

func evalNumericCell(f *excelize.File, sheet, cell string) (float64, error) {
	formula, _ := f.GetCellFormula(sheet, cell)
	var raw string
	var err error
	if formula != "" {
		raw, err = f.CalcCellValue(sheet, cell, excelize.Options{RawCellValue: true})
	} else {
		raw, err = f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
	}
	if err != nil {
		return 0, err
	}
	return strconv.ParseFloat(strings.TrimSpace(raw), 64)
}

// --- 2. 2-WAY SENSITIVITY MATRIX ------------------------------------------

type sensitivityReport struct {
	Output     string      `json:"output"`
	OutputName string      `json:"outputName,omitempty"`
	OutputFmt  string      `json:"outputFmt,omitempty"`
	RowInput   string      `json:"rowInput"`
	RowName    string      `json:"rowName,omitempty"`
	RowFmt     string      `json:"rowFmt,omitempty"`
	ColInput   string      `json:"colInput"`
	ColName    string      `json:"colName,omitempty"`
	ColFmt     string      `json:"colFmt,omitempty"`
	BaseRow    float64     `json:"baseRow"`
	BaseCol    float64     `json:"baseCol"`
	BaseOutput float64     `json:"baseOutput"`
	RowValues  []float64   `json:"rowValues"`
	ColValues  []float64   `json:"colValues"`
	Matrix     [][]float64 `json:"matrix"`
	MinVal     float64     `json:"min"`
	MaxVal     float64     `json:"max"`
	WrittenTo  string      `json:"writtenSheet,omitempty"`
}

var builtinExcelNumFmts = map[int]string{
	1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
	9: "0%", 10: "0.00%", 11: "0.00E+00",
	37: "#,##0;(#,##0)", 38: "#,##0;[Red](#,##0)",
	39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
}

func resolveCellHumanMeta(f *excelize.File, sheet, cell, fallback string) (humanLabel string, numFmt string) {
	humanLabel = fallback
	col, row, err := excelize.CellNameToCoordinates(cell)
	if err == nil && col > 1 {
		for probeCol := 1; probeCol < col; probeCol++ {
			lc, _ := excelize.CoordinatesToCellName(probeCol, row)
			txt, _ := f.GetCellValue(sheet, lc)
			txt = strings.TrimSpace(txt)
			if txt != "" {
				if _, pErr := strconv.ParseFloat(strings.ReplaceAll(txt, ",", ""), 64); pErr != nil {
					humanLabel = txt
					break
				}
			}
		}
	}
	if sid, err := f.GetCellStyle(sheet, cell); err == nil && sid > 0 {
		if st, err := f.GetStyle(sid); err == nil && st != nil {
			if st.CustomNumFmt != nil && strings.TrimSpace(*st.CustomNumFmt) != "" {
				numFmt = strings.TrimSpace(*st.CustomNumFmt)
			} else if bm, ok := builtinExcelNumFmts[st.NumFmt]; ok {
				numFmt = bm
			}
		}
	}
	return humanLabel, numFmt
}

func shortenAxisLabel(s string) string {
	s = strings.TrimSpace(s)
	if idx := strings.Index(s, "("); idx > 4 {
		s = strings.TrimSpace(s[:idx])
	}
	if len(s) > 36 {
		return s[:34] + "…"
	}
	return s
}

func runSensitivity(ctx context.Context, env *tool.Env, a *analyzeArgs) (*tool.Result, error) {
	eng, err := loadEvalEngine(a.Path)
	if err != nil {
		return nil, err
	}
	f0, err := eng.open()
	if err != nil {
		return nil, err
	}
	rowSh, rowCell, rowLbl, err := eng.resolveSingleCell(f0, a.RowInput)
	if err != nil {
		f0.Close()
		return nil, err
	}
	colSh, colCell, colLbl, err := eng.resolveSingleCell(f0, a.ColInput)
	if err != nil {
		f0.Close()
		return nil, err
	}
	outSh, outCell, outLbl, err := eng.resolveSingleCell(f0, a.Output)
	if err != nil {
		f0.Close()
		return nil, err
	}
	rowName, rowFmt := resolveCellHumanMeta(f0, rowSh, rowCell, rowLbl)
	colName, colFmt := resolveCellHumanMeta(f0, colSh, colCell, colLbl)
	outName, outFmt := resolveCellHumanMeta(f0, outSh, outCell, outLbl)
	baseRow, _ := evalNumericCell(f0, rowSh, rowCell)
	baseCol, _ := evalNumericCell(f0, colSh, colCell)
	baseOut, err := evalNumericCell(f0, outSh, outCell)
	f0.Close()
	if err != nil {
		return nil, fmt.Errorf("evaluate base output %s: %w", outLbl, err)
	}

	matrix := make([][]float64, len(a.RowValues))
	minV, maxV := math.Inf(1), math.Inf(-1)

	for i, rv := range a.RowValues {
		matrix[i] = make([]float64, len(a.ColValues))
		for j, cv := range a.ColValues {
			// Fresh in-memory workbook per evaluation guarantees zero stale formula cache in excelize.
			f, err := eng.open()
			if err != nil {
				return nil, err
			}
			_ = f.SetCellValue(rowSh, rowCell, rv)
			_ = f.SetCellValue(colSh, colCell, cv)
			val, err := evalNumericCell(f, outSh, outCell)
			f.Close()
			if err != nil {
				return nil, fmt.Errorf("evaluate (%g, %g): %w", rv, cv, err)
			}
			matrix[i][j] = val
			if val < minV {
				minV = val
			}
			if val > maxV {
				maxV = val
			}
		}
	}

	rep := &sensitivityReport{
		Output: outLbl, OutputName: outName, OutputFmt: outFmt,
		RowInput: rowLbl, RowName: rowName, RowFmt: rowFmt,
		ColInput: colLbl, ColName: colName, ColFmt: colFmt,
		BaseRow: baseRow, BaseCol: baseCol, BaseOutput: baseOut,
		RowValues: a.RowValues, ColValues: a.ColValues, Matrix: matrix,
		MinVal: minV, MaxVal: maxV,
	}

	if a.WriteSheet != "" {
		bk, bErr := brand.Resolve(a.BrandPath, a.Theme)
		if bErr != nil {
			return nil, bErr
		}
		res := tool.New()
		err := edit(ctx, env, a.Path, res, func(wb excel.Workbook) error {
			return writeSensitivitySheet(ctx, wb, a.WriteSheet, rep, bk, a.Theme)
		})
		if err != nil {
			return nil, err
		}
		rep.WrittenTo = a.WriteSheet
	}

	if a.JSON() {
		return tool.JSON(rep), nil
	}
	r := tool.New()
	r.Heading(2, "2-Way Sensitivity: %s", rep.Output)
	r.Linef("Rows: **%s** (base %s) · Columns: **%s** (base %s) · Base output: **%s** · Range: **%s – %s**.",
		rep.RowInput, formatSmartNum(rep.BaseRow), rep.ColInput, formatSmartNum(rep.BaseCol),
		formatSmartNum(rep.BaseOutput), formatSmartNum(rep.MinVal), formatSmartNum(rep.MaxVal))
	headers := make([]string, len(rep.ColValues)+1)
	headers[0] = rep.RowInput + " \\ " + rep.ColInput
	for j, cv := range rep.ColValues {
		headers[j+1] = formatSmartNum(cv)
	}
	rows := make([][]string, len(rep.RowValues))
	for i, rv := range rep.RowValues {
		row := make([]string, len(rep.ColValues)+1)
		row[0] = formatSmartNum(rv)
		for j, val := range rep.Matrix[i] {
			s := formatSmartNum(val)
			if math.Abs(rv-rep.BaseRow) < 1e-9 && math.Abs(rep.ColValues[j]-rep.BaseCol) < 1e-9 {
				s = "**" + s + "**"
			}
			row[j+1] = s
		}
		rows[i] = row
	}
	r.Table(headers, rows)
	if rep.WrittenTo != "" {
		r.Linef("Wrote styled heatmap sheet `%s` with 3-color conditional formatting.", rep.WrittenTo)
	}
	return r, nil
}

func writeSensitivitySheet(ctx context.Context, wb excel.Workbook, sheetName string, rep *sensitivityReport, bk brand.BrandKit, presetHint string) error {
	ed, ok := wb.(excel.WorkbookEditor)
	if !ok {
		return fmt.Errorf("cannot create sheet on %s backend: %w", wb.Backend(), excel.ErrUnsupported)
	}
	infos, _ := wb.Sheets(ctx)
	for _, info := range infos {
		if strings.EqualFold(info.Name, sheetName) {
			_ = ed.DeleteSheet(ctx, info.Name)
			break
		}
	}
	if err := ed.AddSheet(ctx, sheetName, ""); err != nil {
		return err
	}
	sh, err := wb.Sheet(ctx, sheetName)
	if err != nil {
		return err
	}
	sed := sh.(excel.SheetEditor)

	outTitle := rep.OutputName
	if outTitle == "" {
		outTitle = rep.Output
	}
	rTitle := rep.RowName
	if rTitle == "" {
		rTitle = rep.RowInput
	}
	cTitle := rep.ColName
	if cTitle == "" {
		cTitle = rep.ColInput
	}

	rowFmt := rep.RowFmt
	if rowFmt == "" {
		rowFmt = guessNumFormat(rep.RowValues, rTitle)
	}
	colFmt := rep.ColFmt
	if colFmt == "" {
		colFmt = guessNumFormat(rep.ColValues, cTitle)
	}
	valFmt := rep.OutputFmt
	if valFmt == "" {
		valFmt = "#,##0.0"
	}

	rows := make([][]any, 0, len(rep.RowValues)+3)
	rows = append(rows, []any{fmt.Sprintf("2-Way Sensitivity Matrix — %s", outTitle)})
	rows = append(rows, []any{fmt.Sprintf("Rows: %s (Base %s)  ·  Columns: %s (Base %s)  ·  Base Output: %s",
		rTitle, formatWithHint(rep.BaseRow, rowFmt), cTitle, formatWithHint(rep.BaseCol, colFmt), formatWithHint(rep.BaseOutput, valFmt))})
	hdr := make([]any, len(rep.ColValues)+1)
	hdr[0] = shortenAxisLabel(rTitle) + " \\ " + shortenAxisLabel(cTitle)
	for j, cv := range rep.ColValues {
		hdr[j+1] = cv
	}
	rows = append(rows, hdr)
	for i, rv := range rep.RowValues {
		r := make([]any, len(rep.ColValues)+1)
		r[0] = rv
		for j, val := range rep.Matrix[i] {
			r[j+1] = val
		}
		rows = append(rows, r)
	}
	if err := sed.Write(ctx, 1, 1, rows); err != nil {
		return err
	}

	th := polishThemeFromBrand(bk, presetHint)
	bTrue := true
	hRight, hLeft, vCenter := "right", "left", "center"
	dataStartRow := 4
	dataEndRow := dataStartRow + len(rep.RowValues) - 1
	dataEndCol := len(rep.ColValues) + 1
	fullRect := excel.Rect{Col1: 1, Row1: 1, Col2: dataEndCol, Row2: dataEndRow}

	if fe, ok := sh.(excel.FeatureEditor); ok && dataEndCol > 1 {
		_ = fe.MergeCells(ctx, excel.Rect{Col1: 1, Row1: 1, Col2: dataEndCol, Row2: 1})
		_ = fe.MergeCells(ctx, excel.Rect{Col1: 1, Row1: 2, Col2: dataEndCol, Row2: 2})
	}

	_ = sed.SetStyle(ctx, fullRect, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Size: &th.bodySize, Color: &th.ink},
		Alignment: &excel.Alignment{Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 1, Col2: dataEndCol, Row2: 1}, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Size: &th.titleSize, Color: &th.ink},
		Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
	})
	subSz := max(9, th.bodySize-1)
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 2, Col2: dataEndCol, Row2: 2}, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Italic: &bTrue, Size: &subSz, Color: &th.mutedText},
		Border:    []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule}},
		Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 3, Col2: dataEndCol, Row2: 3}, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Size: &th.headerSize, Color: &th.headerText},
		Fill:      &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.headerFill}},
		Border:    []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule}},
		Alignment: &excel.Alignment{Horizontal: &hRight, Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 3, Col2: 1, Row2: 3}, &excel.CellStyle{
		Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: dataStartRow, Col2: 1, Row2: dataEndRow}, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Color: &th.sectionText},
		Fill:      &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.totalFill}},
		Alignment: &excel.Alignment{Horizontal: &hRight, Vertical: &vCenter},
		NumFmt:    &rowFmt,
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 2, Row1: 3, Col2: dataEndCol, Row2: 3}, &excel.CellStyle{NumFmt: &colFmt})

	dataRect := excel.Rect{Col1: 2, Row1: dataStartRow, Col2: dataEndCol, Row2: dataEndRow}
	_ = sed.SetStyle(ctx, dataRect, &excel.CellStyle{
		NumFmt:    &valFmt,
		Alignment: &excel.Alignment{Horizontal: &hRight, Vertical: &vCenter},
		Border:    []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleHair, Color: th.hairline}},
	})

	// Highlight base-case crosshair cell with a crisp brand-accent outline + bold font.
	for i, rv := range rep.RowValues {
		for j, cv := range rep.ColValues {
			if math.Abs(rv-rep.BaseRow) < 1e-9 && math.Abs(cv-rep.BaseCol) < 1e-9 {
				baseRect := excel.Rect{Col1: j + 2, Row1: dataStartRow + i, Col2: j + 2, Row2: dataStartRow + i}
				_ = sed.SetStyle(ctx, baseRect, &excel.CellStyle{
					Font: &excel.FontStyle{Bold: &bTrue, Color: &th.sectionText},
					Border: []excel.Border{
						{Type: excel.BorderTypeTop, Style: excel.BorderStyleMedium, Color: th.headerRule},
						{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule},
						{Type: excel.BorderTypeLeft, Style: excel.BorderStyleMedium, Color: th.headerRule},
						{Type: excel.BorderTypeRight, Style: excel.BorderStyleMedium, Color: th.headerRule},
					},
				})
			}
		}
	}

	_ = sed.SetRowHeight(ctx, 1, 1, 29)
	_ = sed.SetRowHeight(ctx, 2, 2, 20)
	_ = sed.SetRowHeight(ctx, 3, 3, 26)
	_ = sed.SetRowHeight(ctx, dataStartRow, dataEndRow, 23)

	if fe, ok := sh.(excel.FeatureEditor); ok {
		_ = fe.AddConditionalFormat(ctx, dataRect, excel.ConditionalFormatSpec{
			Kind:   "color_scale",
			Colors: []string{"#FEE2E2", "#FFFFFF", "#DBEAFE"},
		})
		_ = fe.SetGridLines(ctx, false)
		_ = fe.SetFreezePanes(ctx, 1, 3)
		_ = fe.AutoFitColumns(ctx, excel.Rect{Col1: 1, Row1: 3, Col2: dataEndCol, Row2: dataEndRow}, 15, 72)
		_ = fe.SetPrintFit(ctx, true, 1, 0)
	}
	if rc, ok := wb.(interface{ RecalculateCache() error }); ok {
		_ = rc.RecalculateCache()
	}
	return nil
}

// --- 3. GOAL SEEK NUMERICAL SOLVER ----------------------------------------

type goalSeekReport struct {
	Output      string  `json:"output"`
	ByChanging  string  `json:"byChanging"`
	Target      float64 `json:"targetValue"`
	StartInput  float64 `json:"startInput"`
	StartOutput float64 `json:"startOutput"`
	SolvedInput float64 `json:"solvedInput"`
	Achieved    float64 `json:"achievedOutput"`
	Residual    float64 `json:"residual"`
	Slope       float64 `json:"sensitivitySlope"`
	Iterations  int     `json:"iterations"`
	Converged   bool    `json:"converged"`
	Applied     bool    `json:"applied"`
}

func runGoalSeek(ctx context.Context, env *tool.Env, a *analyzeArgs) (*tool.Result, error) {
	eng, err := loadEvalEngine(a.Path)
	if err != nil {
		return nil, err
	}
	f0, err := eng.open()
	if err != nil {
		return nil, err
	}
	inSh, inCell, inLbl, err := eng.resolveSingleCell(f0, a.ByChanging)
	if err != nil {
		f0.Close()
		return nil, err
	}
	outSh, outCell, outLbl, err := eng.resolveSingleCell(f0, a.Output)
	if err != nil {
		f0.Close()
		return nil, err
	}
	x0, err := evalNumericCell(f0, inSh, inCell)
	if err != nil {
		f0.Close()
		return nil, fmt.Errorf("read starting input %s: %w", inLbl, err)
	}
	y0, err := evalNumericCell(f0, outSh, outCell)
	f0.Close()
	if err != nil {
		return nil, fmt.Errorf("evaluate starting output %s: %w", outLbl, err)
	}

	evalAt := func(x float64) (float64, error) {
		f, err := eng.open()
		if err != nil {
			return 0, err
		}
		_ = f.SetCellValue(inSh, inCell, x)
		y, err := evalNumericCell(f, outSh, outCell)
		f.Close()
		return y, err
	}

	target := *a.TargetValue
	tol := max(1e-7, math.Abs(target)*1e-9)

	// Damped secant method with automatic finite-difference initial step.
	step := math.Abs(x0) * 0.01
	if step < 1e-4 {
		step = 1e-3
	}
	xPrev, fPrev := x0, y0-target
	xCur := x0 + step
	yCur, err := evalAt(xCur)
	if err != nil {
		return nil, fmt.Errorf("evaluate at %g: %w", xCur, err)
	}
	fCur := yCur - target
	slope := (yCur - y0) / (xCur - x0)

	iters := 1
	converged := math.Abs(fPrev) <= tol
	if converged {
		xCur, yCur, fCur = xPrev, y0, fPrev
	}
	for !converged && iters < 40 {
		if math.Abs(fCur) <= tol {
			converged = true
			break
		}
		denom := fCur - fPrev
		if math.Abs(denom) < 1e-15 {
			break
		}
		dx := fCur * (xCur - xPrev) / denom
		// Damp huge jumps so non-linear models like 1/(WACC-g) stay in domain.
		maxJump := max(math.Abs(xCur)*0.5, 0.5)
		if math.Abs(dx) > maxJump {
			dx = math.Copysign(maxJump, dx)
		}
		xNext := xCur - dx
		yNext, err := evalAt(xNext)
		if err != nil {
			// Halve step if we stepped out of domain (e.g. WACC <= g).
			xNext = xCur - dx*0.25
			yNext, err = evalAt(xNext)
			if err != nil {
				break
			}
		}
		iters++
		if math.Abs(xNext-xCur) > 1e-12 {
			slope = (yNext - yCur) / (xNext - xCur)
		}
		xPrev, fPrev = xCur, fCur
		xCur, yCur, fCur = xNext, yNext, yNext-target
		if math.Abs(fCur) <= tol {
			converged = true
			break
		}
	}

	rep := &goalSeekReport{
		Output: outLbl, ByChanging: inLbl, Target: target,
		StartInput: x0, StartOutput: y0,
		SolvedInput: xCur, Achieved: yCur, Residual: fCur,
		Slope: slope, Iterations: iters, Converged: converged,
	}

	if a.Apply && converged {
		res := tool.New()
		err := edit(ctx, env, a.Path, res, func(wb excel.Workbook) error {
			sh, err := wb.Sheet(ctx, inSh)
			if err != nil {
				return err
			}
			col, row, err := excel.ParseCell(inCell)
			if err != nil {
				return err
			}
			if err := sh.(excel.SheetEditor).Write(ctx, col, row, [][]any{{xCur}}); err != nil {
				return err
			}
			if rc, ok := wb.(interface{ RecalculateCache() error }); ok {
				_ = rc.RecalculateCache()
			}
			return nil
		})
		if err != nil {
			return nil, err
		}
		rep.Applied = true
	}

	if a.JSON() {
		return tool.JSON(rep), nil
	}
	r := tool.New()
	status := "Converged"
	if !rep.Converged {
		status = "Did not fully converge"
	}
	r.Heading(2, "Goal Seek (%s in %d iterations)", status, rep.Iterations)
	r.Table(
		[]string{"Metric", "Start", "Solved", "Delta"},
		[][]string{
			{rep.ByChanging + " (input)", formatSmartNum(rep.StartInput), formatSmartNum(rep.SolvedInput), formatSigned(rep.SolvedInput - rep.StartInput)},
			{rep.Output + " (output)", formatSmartNum(rep.StartOutput), formatSmartNum(rep.Achieved), formatSigned(rep.Achieved - rep.StartOutput)},
		},
	)
	r.Linef("Target: `%s` · Residual: `%.2e` · Local sensitivity (`∂Output/∂Input`): `%s`.", formatSmartNum(rep.Target), rep.Residual, formatSmartNum(rep.Slope))
	if rep.Applied {
		r.Linef("Saved solved input `%s = %s` to workbook and updated cached values.", rep.ByChanging, formatSmartNum(rep.SolvedInput))
	}
	return r, nil
}

// --- 4. TORNADO 1-WAY DRIVER RANKING --------------------------------------

type tornadoDriver struct {
	Driver     string  `json:"driver"`
	Cell       string  `json:"cell"`
	BaseInput  float64 `json:"baseInput"`
	LowInput   float64 `json:"lowInput"`
	HighInput  float64 `json:"highInput"`
	LowOutput  float64 `json:"lowOutput"`
	HighOutput float64 `json:"highOutput"`
	Swing      float64 `json:"swing"`
	SwingPct   float64 `json:"swingPct"`
	InputFmt   string  `json:"inputFmt,omitempty"`
}

type tornadoReport struct {
	Output     string          `json:"output"`
	OutputName string          `json:"outputName,omitempty"`
	OutputFmt  string          `json:"outputFmt,omitempty"`
	BaseOutput float64         `json:"baseOutput"`
	ShockPct   float64         `json:"shockPct"`
	Drivers    []tornadoDriver `json:"drivers"`
	WrittenTo  string          `json:"writtenSheet,omitempty"`
}

func runTornado(ctx context.Context, env *tool.Env, a *analyzeArgs) (*tool.Result, error) {
	eng, err := loadEvalEngine(a.Path)
	if err != nil {
		return nil, err
	}
	f0, err := eng.open()
	if err != nil {
		return nil, err
	}
	outSh, outCell, outLbl, err := eng.resolveSingleCell(f0, a.Output)
	if err != nil {
		f0.Close()
		return nil, err
	}
	outName, outFmt := resolveCellHumanMeta(f0, outSh, outCell, outLbl)
	baseOut, err := evalNumericCell(f0, outSh, outCell)
	if err != nil {
		f0.Close()
		return nil, fmt.Errorf("evaluate base output %s: %w", outLbl, err)
	}

	type driverTarget struct {
		sheet, cell, label, numFmt string
		base                       float64
	}
	var targets []driverTarget
	if len(a.Inputs) > 0 {
		for _, in := range a.Inputs {
			sh, cell, lbl, err := eng.resolveSingleCell(f0, in)
			if err != nil {
				f0.Close()
				return nil, err
			}
			val, err := evalNumericCell(f0, sh, cell)
			if err != nil {
				continue
			}
			hName, nFmt := resolveCellHumanMeta(f0, sh, cell, lbl)
			targets = append(targets, driverTarget{sheet: sh, cell: cell, label: hName, numFmt: nFmt, base: val})
		}
	} else {
		seen := map[string]bool{}
		for _, dn := range f0.GetDefinedName() {
			if strings.HasPrefix(dn.Name, "_xlnm.") {
				continue
			}
			sh, cell, lbl, err := eng.resolveSingleCell(f0, dn.Name)
			if err != nil {
				continue
			}
			if formula, _ := f0.GetCellFormula(sh, cell); formula != "" {
				continue
			}
			val, err := evalNumericCell(f0, sh, cell)
			if err != nil || val == 0 {
				continue
			}
			k := strings.ToLower(sh) + "!" + cell
			if !seen[k] {
				seen[k] = true
				hName, nFmt := resolveCellHumanMeta(f0, sh, cell, lbl)
				targets = append(targets, driverTarget{sheet: sh, cell: cell, label: hName, numFmt: nFmt, base: val})
			}
		}
		// Scan Assumptions/Inputs/Drivers sheets (and first sheet as fallback).
		for sIdx, sName := range f0.GetSheetList() {
			lowS := strings.ToLower(sName)
			isInputSheet := strings.Contains(lowS, "assum") || strings.Contains(lowS, "input") || strings.Contains(lowS, "driver") || sIdx == 0
			if !isInputSheet {
				continue
			}
			rows, _ := f0.GetRows(sName, excelize.Options{RawCellValue: true})
			for rIdx, row := range rows {
				if rIdx == 0 || len(row) < 2 {
					continue
				}
				// Check col B or col C for the base input value.
				for cTry := 2; cTry <= min(4, len(row)); cTry++ {
					cell := excel.CellName(cTry, rIdx+1)
					k := strings.ToLower(sName) + "!" + cell
					if seen[k] {
						continue
					}
					if formula, _ := f0.GetCellFormula(sName, cell); formula != "" {
						continue
					}
					val, err := strconv.ParseFloat(strings.TrimSpace(row[cTry-1]), 64)
					if err != nil || val == 0 || looksLikeYear(strings.TrimSpace(row[cTry-1])) {
						continue
					}
					hName, nFmt := resolveCellHumanMeta(f0, sName, cell, sName+"!"+cell)
					seen[k] = true
					targets = append(targets, driverTarget{sheet: sName, cell: cell, label: hName, numFmt: nFmt, base: val})
					break
				}
			}
		}
	}
	f0.Close()

	if len(targets) == 0 {
		return nil, fmt.Errorf("no numeric input drivers found; pass inputs explicitly (e.g. [\"GrowthRate\", \"WACC\"])")
	}

	var drivers []tornadoDriver
	for _, dt := range targets {
		lowIn := dt.base * (1 - a.ShockPct)
		highIn := dt.base * (1 + a.ShockPct)

		fLow, err := eng.open()
		if err != nil {
			return nil, err
		}
		_ = fLow.SetCellValue(dt.sheet, dt.cell, lowIn)
		lowOut, errLow := evalNumericCell(fLow, outSh, outCell)
		fLow.Close()

		fHigh, err := eng.open()
		if err != nil {
			return nil, err
		}
		_ = fHigh.SetCellValue(dt.sheet, dt.cell, highIn)
		highOut, errHigh := evalNumericCell(fHigh, outSh, outCell)
		fHigh.Close()

		if errLow != nil || errHigh != nil {
			continue
		}
		swing := math.Abs(highOut - lowOut)
		swingPct := 0.0
		if math.Abs(baseOut) > 1e-12 {
			swingPct = swing / math.Abs(baseOut)
		}
		drivers = append(drivers, tornadoDriver{
			Driver: dt.label, Cell: dt.sheet + "!" + dt.cell,
			BaseInput: dt.base, LowInput: lowIn, HighInput: highIn,
			LowOutput: lowOut, HighOutput: highOut,
			Swing: swing, SwingPct: swingPct, InputFmt: dt.numFmt,
		})
	}
	slices.SortFunc(drivers, func(x, y tornadoDriver) int {
		if y.Swing > x.Swing {
			return 1
		}
		if y.Swing < x.Swing {
			return -1
		}
		return 0
	})

	// Drop zero-impact drivers if at least 3 meaningful drivers exist.
	var active []tornadoDriver
	for _, d := range drivers {
		if d.Swing > 1e-9 {
			active = append(active, d)
		}
	}
	if len(active) >= 3 {
		drivers = active
	}
	if len(drivers) > 12 {
		drivers = drivers[:12]
	}

	rep := &tornadoReport{Output: outLbl, OutputName: outName, OutputFmt: outFmt, BaseOutput: baseOut, ShockPct: a.ShockPct, Drivers: drivers}

	if a.WriteSheet != "" {
		bk, bErr := brand.Resolve(a.BrandPath, a.Theme)
		if bErr != nil {
			return nil, bErr
		}
		res := tool.New()
		err := edit(ctx, env, a.Path, res, func(wb excel.Workbook) error {
			return writeTornadoSheet(ctx, wb, a.WriteSheet, rep, bk, a.Theme)
		})
		if err != nil {
			return nil, err
		}
		rep.WrittenTo = a.WriteSheet
	}

	if a.JSON() {
		return tool.JSON(rep), nil
	}
	r := tool.New()
	r.Heading(2, "Tornado Sensitivity (±%.0f%%) — %s (Base: %s)", rep.ShockPct*100, rep.Output, formatSmartNum(rep.BaseOutput))
	rows := make([][]string, len(rep.Drivers))
	for i, d := range rep.Drivers {
		rows[i] = []string{
			d.Driver, d.Cell, formatSmartNum(d.BaseInput),
			formatSmartNum(d.LowOutput), formatSmartNum(d.HighOutput),
			formatSmartNum(d.Swing), fmt.Sprintf("%.1f%%", d.SwingPct*100),
		}
	}
	r.Table([]string{"Driver", "Cell", "Base Input", "Low (-Shock)", "High (+Shock)", "Total Swing", "Swing % EV"}, rows)
	if rep.WrittenTo != "" {
		r.Linef("Wrote styled Tornado analysis sheet `%s` with data bars and bar chart.", rep.WrittenTo)
	}
	return r, nil
}

func writeTornadoSheet(ctx context.Context, wb excel.Workbook, sheetName string, rep *tornadoReport, bk brand.BrandKit, presetHint string) error {
	ed, ok := wb.(excel.WorkbookEditor)
	if !ok {
		return fmt.Errorf("cannot create sheet on %s backend: %w", wb.Backend(), excel.ErrUnsupported)
	}
	infos, _ := wb.Sheets(ctx)
	for _, info := range infos {
		if strings.EqualFold(info.Name, sheetName) {
			_ = ed.DeleteSheet(ctx, info.Name)
			break
		}
	}
	if err := ed.AddSheet(ctx, sheetName, ""); err != nil {
		return err
	}
	sh, err := wb.Sheet(ctx, sheetName)
	if err != nil {
		return err
	}
	sed := sh.(excel.SheetEditor)

	outTitle := rep.OutputName
	if outTitle == "" {
		outTitle = rep.Output
	}
	outFmt := rep.OutputFmt
	if outFmt == "" {
		outFmt = "#,##0.0"
	}

	rows := make([][]any, 0, len(rep.Drivers)+3)
	rows = append(rows, []any{fmt.Sprintf("Tornado Driver Sensitivity (±%.0f%%) — %s", rep.ShockPct*100, outTitle)})
	rows = append(rows, []any{fmt.Sprintf("Base Output: %s  ·  Drivers ranked from highest impact swing to lowest", formatWithHint(rep.BaseOutput, outFmt))})
	rows = append(rows, []any{"Driver", "Source Cell", "Base Input", fmt.Sprintf("Output (-%.0f%%)", rep.ShockPct*100), fmt.Sprintf("Output (+%.0f%%)", rep.ShockPct*100), "Total Swing", "Swing % of Base"})
	for _, d := range rep.Drivers {
		rows = append(rows, []any{d.Driver, d.Cell, d.BaseInput, d.LowOutput, d.HighOutput, d.Swing, d.SwingPct})
	}
	if err := sed.Write(ctx, 1, 1, rows); err != nil {
		return err
	}

	endRow := 3 + len(rep.Drivers)
	fullRect := excel.Rect{Col1: 1, Row1: 1, Col2: 7, Row2: endRow}
	th := polishThemeFromBrand(bk, presetHint)
	bTrue := true
	hLeft, hRight, vCenter := "left", "right", "center"

	if fe, ok := sh.(excel.FeatureEditor); ok {
		_ = fe.MergeCells(ctx, excel.Rect{Col1: 1, Row1: 1, Col2: 7, Row2: 1})
		_ = fe.MergeCells(ctx, excel.Rect{Col1: 1, Row1: 2, Col2: 7, Row2: 2})
	}

	_ = sed.SetStyle(ctx, fullRect, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Size: &th.bodySize, Color: &th.ink},
		Alignment: &excel.Alignment{Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 1, Col2: 7, Row2: 1}, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Size: &th.titleSize, Color: &th.ink},
		Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
	})
	subSz := max(9, th.bodySize-1)
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 2, Col2: 7, Row2: 2}, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Italic: &bTrue, Size: &subSz, Color: &th.mutedText},
		Border:    []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule}},
		Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 3, Col2: 7, Row2: 3}, &excel.CellStyle{
		Font:      &excel.FontStyle{Family: &th.fontFamily, Bold: &bTrue, Size: &th.headerSize, Color: &th.headerText},
		Fill:      &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.headerFill}},
		Border:    []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleMedium, Color: th.headerRule}},
		Alignment: &excel.Alignment{Horizontal: &hRight, Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: 3, Col2: 2, Row2: 3}, &excel.CellStyle{
		Alignment: &excel.Alignment{Horizontal: &hLeft, Vertical: &vCenter},
	})
	pctFmt := "0.0%"
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 4, Row1: 4, Col2: 6, Row2: endRow}, &excel.CellStyle{
		NumFmt:    &outFmt,
		Alignment: &excel.Alignment{Horizontal: &hRight, Vertical: &vCenter},
	})
	_ = sed.SetStyle(ctx, excel.Rect{Col1: 7, Row1: 4, Col2: 7, Row2: endRow}, &excel.CellStyle{
		NumFmt:    &pctFmt,
		Alignment: &excel.Alignment{Horizontal: &hRight, Vertical: &vCenter},
	})
	for idx, d := range rep.Drivers {
		r := 4 + idx
		st := &excel.CellStyle{Border: []excel.Border{{Type: excel.BorderTypeBottom, Style: excel.BorderStyleHair, Color: th.hairline}}}
		if idx%2 == 1 {
			st.Fill = &excel.FillStyle{Type: excel.FillTypePattern, Pattern: excel.FillPatternSolid, Color: []string{th.zebraFill}}
		}
		_ = sed.SetStyle(ctx, excel.Rect{Col1: 1, Row1: r, Col2: 7, Row2: r}, st)
		inFmt := d.InputFmt
		if inFmt == "" {
			inFmt = guessNumFormat([]float64{d.BaseInput}, d.Driver)
		}
		_ = sed.SetStyle(ctx, excel.Rect{Col1: 3, Row1: r, Col2: 3, Row2: r}, &excel.CellStyle{
			NumFmt:    &inFmt,
			Font:      &excel.FontStyle{Color: &th.inputBlue},
			Alignment: &excel.Alignment{Horizontal: &hRight, Vertical: &vCenter},
		})
	}
	_ = sed.SetRowHeight(ctx, 1, 1, 29)
	_ = sed.SetRowHeight(ctx, 2, 2, 20)
	_ = sed.SetRowHeight(ctx, 3, 3, 26)
	_ = sed.SetRowHeight(ctx, 4, endRow, 22)

	if fe, ok := sh.(excel.FeatureEditor); ok {
		barColor := bk.Palette.Accent
		if barColor == "" {
			barColor = "#1E40AF"
		}
		_ = fe.AddConditionalFormat(ctx, excel.Rect{Col1: 6, Row1: 4, Col2: 6, Row2: endRow}, excel.ConditionalFormatSpec{
			Kind:   "data_bar",
			Colors: []string{barColor},
		})
		_ = fe.AddChart(ctx, excel.ChartSpec{
			AnchorCell: "A" + strconv.Itoa(endRow+2),
			Type:       "bar",
			Title:      fmt.Sprintf("%s — Impact Swing (±%.0f%% Driver Shock)", outTitle, rep.ShockPct*100),
			Width:      680,
			Height:     330,
			Series: []excel.ChartSeriesSpec{{
				Name:       fmt.Sprintf("%s!$F$3", excel.QuoteSheet(sheetName)),
				Categories: fmt.Sprintf("%s!$A$4:$A$%d", excel.QuoteSheet(sheetName), endRow),
				Values:     fmt.Sprintf("%s!$F$4:$F$%d", excel.QuoteSheet(sheetName), endRow),
			}},
		})
		_ = fe.SetGridLines(ctx, false)
		_ = fe.SetFreezePanes(ctx, 0, 3)
		_ = fe.AutoFitColumns(ctx, fullRect, 15, 42)
		_ = fe.SetPrintFit(ctx, true, 1, 0)
	}
	if rc, ok := wb.(interface{ RecalculateCache() error }); ok {
		_ = rc.RecalculateCache()
	}
	return nil
}

func formatWithHint(v float64, fmtHint string) string {
	if strings.Contains(fmtHint, "%") {
		return fmt.Sprintf("%.1f%%", v*100)
	}
	if strings.Contains(fmtHint, "x") {
		return fmt.Sprintf("%.1fx", v)
	}
	if strings.Contains(fmtHint, "GH₵") {
		return fmt.Sprintf("GH₵%.2f", v)
	}
	if strings.Contains(fmtHint, "£") {
		return fmt.Sprintf("£%.2f", v)
	}
	if strings.Contains(fmtHint, "$") {
		return fmt.Sprintf("$%.2f", v)
	}
	return formatSmartNum(v)
}

func formatSmartNum(v float64) string {
	if math.Abs(v) > 0 && math.Abs(v) < 1.0 && math.Abs(v) >= 0.001 {
		return fmt.Sprintf("%.2f%%", v*100)
	}
	return strconv.FormatFloat(v, 'f', 2, 64)
}

func formatSigned(v float64) string {
	if v >= 0 {
		return "+" + formatSmartNum(v)
	}
	return formatSmartNum(v)
}

func guessNumFormat(vals []float64, labelHint string) string {
	low := strings.ToLower(labelHint)
	if strings.Contains(low, "nrr") || strings.Contains(low, "retention") || strings.Contains(low, "margin") || strings.Contains(low, "rate") || strings.Contains(low, "%") || strings.Contains(low, "mix") || strings.Contains(low, "churn") {
		return "0.0%"
	}
	if strings.Contains(low, "multiple") {
		return `0.0"x"`
	}
	allSmall := len(vals) > 0
	for _, v := range vals {
		if math.Abs(v) > 1.0 {
			allSmall = false
			break
		}
	}
	if allSmall {
		return "0.0%"
	}
	return "#,##0.0"
}

var _ = render.Classify // keep render import documented for future extensions
