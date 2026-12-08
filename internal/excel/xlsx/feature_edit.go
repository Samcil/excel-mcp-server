package xlsx

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

// Create writes a brand-new .xlsx workbook with the given sheet names (default
// "Sheet1") atomically via a temporary file beside path.
func Create(path string, sheets []string) error {
	if len(sheets) == 0 {
		sheets = []string{"Sheet1"}
	}
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		return fmt.Errorf("create directory for %s: %w", filepath.Base(path), err)
	}
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetSheetName("Sheet1", sheets[0]); err != nil {
		return fmt.Errorf("sheet %q: %w", sheets[0], err)
	}
	for _, name := range sheets[1:] {
		if _, err := f.NewSheet(name); err != nil {
			return fmt.Errorf("sheet %q: %w", name, err)
		}
	}
	tmp, err := os.CreateTemp(filepath.Dir(path), "."+strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))+"-*"+filepath.Ext(path))
	if err != nil {
		return fmt.Errorf("create %s: %w", filepath.Base(path), err)
	}
	tmpPath := tmp.Name()
	if err := f.Write(tmp); err != nil {
		tmp.Close()
		os.Remove(tmpPath)
		return fmt.Errorf("write %s: %w", filepath.Base(path), err)
	}
	if err := tmp.Close(); err != nil {
		os.Remove(tmpPath)
		return fmt.Errorf("close %s: %w", filepath.Base(path), err)
	}
	if err := os.Rename(tmpPath, path); err != nil {
		os.Remove(tmpPath)
		return fmt.Errorf("save %s: %w", filepath.Base(path), err)
	}
	return nil
}

func (s *Sheet) MergeCells(ctx context.Context, r excel.Rect) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.MergeCell(s.name, excel.CellName(r.Col1, r.Row1), excel.CellName(r.Col2, r.Row2))
}

func (s *Sheet) UnmergeCells(ctx context.Context, r excel.Rect) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.UnmergeCell(s.name, excel.CellName(r.Col1, r.Row1), excel.CellName(r.Col2, r.Row2))
}

func (s *Sheet) SetComment(ctx context.Context, col, row int, author, text string) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	cell := excel.CellName(col, row)
	_ = f.DeleteComment(s.name, cell)
	if author == "" {
		author = "office-mcp"
	}
	return f.AddComment(s.name, excelize.Comment{
		Cell:      cell,
		Author:    author,
		Paragraph: []excelize.RichTextRun{{Text: text}},
	})
}

func (s *Sheet) DeleteComment(ctx context.Context, col, row int) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.DeleteComment(s.name, excel.CellName(col, row))
}

func (s *Sheet) SetFreezePanes(ctx context.Context, col, row int) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	if col <= 0 && row <= 0 {
		return f.SetPanes(s.name, &excelize.Panes{Freeze: false, Split: false})
	}
	xSplit := max(0, col)
	ySplit := max(0, row)
	topLeft := excel.CellName(xSplit+1, ySplit+1)
	activePane := "bottomRight"
	switch {
	case xSplit == 0:
		activePane = "bottomLeft"
	case ySplit == 0:
		activePane = "topRight"
	}
	return f.SetPanes(s.name, &excelize.Panes{
		Freeze:      true,
		Split:       false,
		XSplit:      xSplit,
		YSplit:      ySplit,
		TopLeftCell: topLeft,
		ActivePane:  activePane,
	})
}

func (s *Sheet) SetValidation(ctx context.Context, r excel.Rect, spec excel.ValidationSpec) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	dv := excelize.NewDataValidation(true)
	dv.Sqref = r.String()
	switch strings.ToLower(spec.Type) {
	case "list":
		if len(spec.Values) > 0 {
			if err := dv.SetDropList(spec.Values); err != nil {
				return err
			}
		} else if spec.Formula1 != "" {
			dv.SetSqrefDropList(spec.Formula1)
		} else {
			return fmt.Errorf("validation type=list needs values or formula1")
		}
	case "whole", "decimal", "date", "textlength":
		tMap := map[string]excelize.DataValidationType{
			"whole":      excelize.DataValidationTypeWhole,
			"decimal":    excelize.DataValidationTypeDecimal,
			"date":       excelize.DataValidationTypeDate,
			"textlength": excelize.DataValidationTypeTextLength,
		}
		op, err := parseValidationOp(spec.Operator)
		if err != nil {
			return err
		}
		if err := dv.SetRange(spec.Formula1, spec.Formula2, tMap[strings.ToLower(spec.Type)], op); err != nil {
			return err
		}
	case "custom":
		dv.Type = "custom"
		dv.Formula1 = strings.TrimPrefix(spec.Formula1, "=")
	default:
		return fmt.Errorf("unsupported validation type %q; use list, whole, decimal, date, textLength or custom", spec.Type)
	}
	if spec.Prompt != "" {
		dv.SetInput("Input", spec.Prompt)
	}
	if spec.ErrorMsg != "" {
		dv.SetError(excelize.DataValidationErrorStyleStop, "Invalid value", spec.ErrorMsg)
	}
	return f.AddDataValidation(s.name, dv)
}

func parseValidationOp(op string) (excelize.DataValidationOperator, error) {
	switch strings.ToLower(op) {
	case "", "between":
		return excelize.DataValidationOperatorBetween, nil
	case "notbetween":
		return excelize.DataValidationOperatorNotBetween, nil
	case "equal":
		return excelize.DataValidationOperatorEqual, nil
	case "notequal":
		return excelize.DataValidationOperatorNotEqual, nil
	case "greaterthan":
		return excelize.DataValidationOperatorGreaterThan, nil
	case "lessthan":
		return excelize.DataValidationOperatorLessThan, nil
	case "greaterthanorequal":
		return excelize.DataValidationOperatorGreaterThanOrEqual, nil
	case "lessthanorequal":
		return excelize.DataValidationOperatorLessThanOrEqual, nil
	}
	return 0, fmt.Errorf("unsupported validation operator %q", op)
}

func (s *Sheet) ClearValidation(ctx context.Context, r excel.Rect) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.DeleteDataValidation(s.name, r.String())
}

func (s *Sheet) AddChart(ctx context.Context, spec excel.ChartSpec) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	ct, err := parseChartType(spec.Type)
	if err != nil {
		return err
	}
	series := make([]excelize.ChartSeries, len(spec.Series))
	for i, sr := range spec.Series {
		series[i] = excelize.ChartSeries{
			Name:       sr.Name,
			Categories: sr.Categories,
			Values:     sr.Values,
		}
	}
	chart := &excelize.Chart{
		Type:   ct,
		Series: series,
		Legend: excelize.ChartLegend{Position: "bottom"},
	}
	if spec.Title != "" {
		chart.Title = excelize.ChartTitle{Paragraph: []excelize.RichTextRun{{Text: spec.Title}}}
	}
	if spec.Width > 0 || spec.Height > 0 {
		chart.Dimension = excelize.ChartDimension{Width: spec.Width, Height: spec.Height}
	}
	return f.AddChart(s.name, spec.AnchorCell, chart)
}

func parseChartType(t string) (excelize.ChartType, error) {
	switch strings.ToLower(t) {
	case "", "col", "column":
		return excelize.Col, nil
	case "bar":
		return excelize.Bar, nil
	case "line":
		return excelize.Line, nil
	case "area":
		return excelize.Area, nil
	case "pie":
		return excelize.Pie, nil
	case "scatter":
		return excelize.Scatter, nil
	}
	return 0, fmt.Errorf("unsupported chart type %q; use col, bar, line, area, pie or scatter", t)
}

func (s *Sheet) DeleteChart(ctx context.Context, anchorCell string) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.DeleteChart(s.name, anchorCell)
}

func (s *Sheet) AddConditionalFormat(ctx context.Context, r excel.Rect, spec excel.ConditionalFormatSpec) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	var opt excelize.ConditionalFormatOptions
	switch strings.ToLower(spec.Kind) {
	case "color_scale":
		if len(spec.Colors) == 2 {
			opt = excelize.ConditionalFormatOptions{
				Type:     "2_color_scale",
				Criteria: "=",
				MinType:  "min",
				MaxType:  "max",
				MinColor: hexColor(spec.Colors[0]),
				MaxColor: hexColor(spec.Colors[1]),
			}
		} else {
			c0, c1, c2 := "#F87171", "#FEF3C7", "#34D399"
			if len(spec.Colors) >= 3 {
				c0, c1, c2 = spec.Colors[0], spec.Colors[1], spec.Colors[2]
			}
			opt = excelize.ConditionalFormatOptions{
				Type:     "3_color_scale",
				Criteria: "=",
				MinType:  "min",
				MidType:  "percentile",
				MidValue: "50",
				MaxType:  "max",
				MinColor: hexColor(c0),
				MidColor: hexColor(c1),
				MaxColor: hexColor(c2),
			}
		}
	case "data_bar":
		barCol := "#1B365D"
		if len(spec.Colors) > 0 && spec.Colors[0] != "" {
			barCol = spec.Colors[0]
		}
		opt = excelize.ConditionalFormatOptions{
			Type:     "data_bar",
			Criteria: "=",
			MinType:  "min",
			MaxType:  "max",
			BarColor: hexColor(barCol),
			BarSolid: true,
		}
	case "highlight":
		fillCol := "#DCFCE7"
		if len(spec.Colors) > 0 && spec.Colors[0] != "" {
			fillCol = spec.Colors[0]
		}
		st := &excelize.Style{
			Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{hexColor(fillCol)}},
		}
		if spec.FontColor != "" || spec.Bold {
			st.Font = &excelize.Font{Bold: spec.Bold}
			if spec.FontColor != "" {
				st.Font.Color = hexColor(spec.FontColor)
			}
		}
		fmtID, err := f.NewConditionalStyle(st)
		if err != nil {
			return err
		}
		switch strings.ToLower(spec.Operator) {
		case "errors":
			opt = excelize.ConditionalFormatOptions{Type: "errors", Format: &fmtID}
		case "duplicates":
			opt = excelize.ConditionalFormatOptions{Type: "duplicate", Format: &fmtID}
		case "top10":
			opt = excelize.ConditionalFormatOptions{Type: "top", Criteria: "=", Value: "10", Format: &fmtID}
		case "between":
			opt = excelize.ConditionalFormatOptions{Type: "cell", Criteria: "between", MinValue: spec.Formula1, MaxValue: spec.Formula2, Format: &fmtID}
		case "greaterthan", ">":
			opt = excelize.ConditionalFormatOptions{Type: "cell", Criteria: ">", Value: spec.Formula1, Format: &fmtID}
		case "lessthan", "<":
			opt = excelize.ConditionalFormatOptions{Type: "cell", Criteria: "<", Value: spec.Formula1, Format: &fmtID}
		case "equal", "=":
			opt = excelize.ConditionalFormatOptions{Type: "cell", Criteria: "==", Value: spec.Formula1, Format: &fmtID}
		default:
			return fmt.Errorf("unsupported highlight operator %q; use greaterThan, lessThan, between, equal, errors, duplicates or top10", spec.Operator)
		}
	default:
		return fmt.Errorf("unsupported conditional format kind %q; use color_scale, data_bar or highlight", spec.Kind)
	}
	return f.SetConditionalFormat(s.name, r.String(), []excelize.ConditionalFormatOptions{opt})
}

func (s *Sheet) SetGridLines(ctx context.Context, show bool) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	return f.SetSheetView(s.name, 0, &excelize.ViewOptions{ShowGridLines: &show})
}

func (s *Sheet) SetPrintFit(ctx context.Context, landscape bool, fitWidth, fitHeight int) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	fit := true
	if err := f.SetSheetProps(s.name, &excelize.SheetPropsOptions{FitToPage: &fit}); err != nil {
		return err
	}
	orient := "portrait"
	if landscape {
		orient = "landscape"
	}
	return f.SetPageLayout(s.name, &excelize.PageLayoutOptions{
		Orientation: &orient,
		FitToWidth:  &fitWidth,
		FitToHeight: &fitHeight,
	})
}

// AutoFitColumns measures every cell's rendered display text in r (including
// evaluated formula values when available) and sizes each column cleanly so
// headings and formatted numbers never clip.
func (s *Sheet) AutoFitColumns(ctx context.Context, r excel.Rect, minWidth, maxWidth float64) error {
	f, err := s.wb.edit(s.name)
	if err != nil {
		return err
	}
	if minWidth <= 0 {
		minWidth = 10
	}
	if maxWidth <= 0 {
		maxWidth = 46
	}
	for col := r.Col1; col <= r.Col2; col++ {
		best := minWidth
		for row := r.Row1; row <= r.Row2; row++ {
			cell := excel.CellName(col, row)
			text, _ := f.GetCellValue(s.name, cell)
			if text == "" {
				if formula, _ := f.GetCellFormula(s.name, cell); formula != "" {
					if calc, cerr := f.CalcCellValue(s.name, cell); cerr == nil && calc != "" {
						text = calc
					}
				}
			}
			if text == "" {
				continue
			}
			// Measure widest line inside wrapped text.
			for _, line := range strings.Split(text, "\n") {
				w := float64(len([]rune(line)))*1.18 + 4.5
				if w > best {
					best = w
				}
			}
		}
		if best > maxWidth {
			best = maxWidth
		}
		colName := excel.ColumnName(col)
		if err := f.SetColWidth(s.name, colName, colName, best); err != nil {
			return err
		}
	}
	return nil
}
