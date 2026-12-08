package exceledit

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

type chartSeriesArg struct {
	Name       string `json:"name,omitempty" jsonschema:"Series display name or cell reference (e.g. Projection!$B$1)"`
	Categories string `json:"categories,omitempty" jsonschema:"Category axis range (e.g. Projection!$A$2:$A$11)"`
	Values     string `json:"values" jsonschema:"Values range (e.g. Projection!$B$2:$B$11)"`
}

type featureArgs struct {
	tool.Workbook
	SheetArg
	RangeArg
	Op        string           `json:"op" jsonschema:"merge / unmerge: merge or unmerge range; comment_set / comment_delete: add or remove cell comment at range's top-left; freeze: freeze panes above and left of range's top-left (omit range to unfreeze); validation_set / validation_clear: set or remove data validation on range; chart_add / chart_delete: add or remove chart anchored at range's top-left; cf_add: add conditional formatting (color_scale, data_bar or highlight); gridlines: show or hide sheet gridlines; autofit: auto-fit column widths to cell content; print_fit: configure landscape/portrait fit-to-page printing,enum=merge,enum=unmerge,enum=comment_set,enum=comment_delete,enum=freeze,enum=validation_set,enum=validation_clear,enum=chart_add,enum=chart_delete,enum=cf_add,enum=gridlines,enum=autofit,enum=print_fit"`
	Author    string           `json:"author,omitempty" jsonschema:"For comment_set: comment author (default: office-mcp)"`
	Text      string           `json:"text,omitempty" jsonschema:"For comment_set: comment text"`
	Type      string           `json:"type,omitempty" jsonschema:"For validation_set: list, whole, decimal, date, textLength or custom. For chart_add: col, bar, line, area, pie or scatter. For cf_add: color_scale, data_bar or highlight"`
	Operator  string           `json:"operator,omitempty" jsonschema:"For validation_set or cf_add highlight: between, notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual, errors, duplicates, top10"`
	Values    []string         `json:"values,omitempty" jsonschema:"For validation_set type=list: dropdown option strings"`
	Colors    []string         `json:"colors,omitempty" jsonschema:"For cf_add: hex #RRGGBB colors (2 or 3 for color_scale, 1 for data_bar, fill color for highlight)"`
	FontColor string           `json:"fontColor,omitempty" jsonschema:"For cf_add highlight: optional #RRGGBB font color"`
	Bold      bool             `json:"bold,omitempty" jsonschema:"For cf_add highlight: bold matching cells"`
	Show      *bool            `json:"show,omitempty" jsonschema:"For gridlines: true to show gridlines, false to hide them"`
	Landscape *bool            `json:"landscape,omitempty" jsonschema:"For print_fit: true for landscape (default), false for portrait"`
	Formula1  string           `json:"formula1,omitempty" jsonschema:"For validation_set or cf_add: range formula, threshold, lower bound, or custom formula"`
	Formula2 string           `json:"formula2,omitempty" jsonschema:"For validation_set: upper bound for between / notBetween"`
	Prompt   string           `json:"prompt,omitempty" jsonschema:"For validation_set: optional input prompt shown when selecting the cell"`
	ErrorMsg string           `json:"errorMsg,omitempty" jsonschema:"For validation_set: optional error message shown on invalid input"`
	Title    string           `json:"title,omitempty" jsonschema:"For chart_add: chart title"`
	Series   []chartSeriesArg `json:"series,omitempty" jsonschema:"For chart_add: one or more data series (each with values, optional categories and name)"`
	Width    int              `json:"width,omitempty" jsonschema:"For chart_add: chart width in pixels (optional)"`
	Height   int              `json:"height,omitempty" jsonschema:"For chart_add: chart height in pixels (optional)"`
}

var featureOps = []string{
	"merge", "unmerge",
	"comment_set", "comment_delete",
	"freeze",
	"validation_set", "validation_clear",
	"chart_add", "chart_delete",
	"cf_add", "gridlines", "autofit", "print_fit",
}

func (a *featureArgs) Normalize() error {
	if err := tool.First(a.ResolvePath(), tool.OneOf("op", a.Op, featureOps...)); err != nil {
		return err
	}
	if a.Op == "" {
		return fmt.Errorf("op is required (%s)", strings.Join(featureOps, ", "))
	}
	rng := need{"range", a.Range != "", "the cell or range to act on"}
	switch a.Op {
	case "merge", "unmerge", "comment_delete", "validation_clear", "chart_delete":
		return requireArgs(a.Op, rng)
	case "comment_set":
		return requireArgs(a.Op, rng, need{"text", strings.TrimSpace(a.Text) != "", "the comment text"})
	case "freeze":
		if a.Sheet == "" && !strings.Contains(a.Range, "!") {
			return fmt.Errorf("op=freeze needs sheet (or a sheet-qualified range like Data!B2; omit range with sheet to unfreeze)")
		}
		return nil
	case "validation_set":
		return requireArgs(a.Op, rng, need{"type", a.Type != "", "validation type (list, whole, decimal, date, textLength, custom)"})
	case "chart_add":
		if err := requireArgs(a.Op, rng, need{"series", len(a.Series) > 0, "at least one chart series"}); err != nil {
			return err
		}
		for i, sr := range a.Series {
			if strings.TrimSpace(sr.Values) == "" {
				return fmt.Errorf("series[%d].values is required", i)
			}
		}
		return nil
	case "cf_add":
		return requireArgs(a.Op, rng, need{"type", a.Type != "", "conditional format kind (color_scale, data_bar, highlight)"})
	case "gridlines", "autofit", "print_fit":
		if a.Sheet == "" && !strings.Contains(a.Range, "!") {
			return fmt.Errorf("op=%s needs sheet", a.Op)
		}
		return nil
	}
	return nil
}

var featureSpec = tool.Spec[featureArgs]{
	Name:   "excel_feature",
	Title:  "Edit sheet features",
	Effect: tool.Destroys,
	Description: `Change worksheet features: merge or unmerge cells, add or delete cell comments, freeze or unfreeze panes, add or clear data validation (dropdowns, numeric/date bounds, custom formulas), and add or delete embedded charts.

op=freeze freezes all rows above and all columns left of range's top-left cell (e.g. range="B2" freezes row 1 and column A; range="A2" freezes row 1); pass sheet without range to unfreeze.`,
	Run: runFeature,
}

func runFeature(ctx context.Context, env *tool.Env, a *featureArgs) (*tool.Result, error) {
	res := tool.New()
	err := editCells(ctx, env, a.Path, a.Sheet, a.Range, res, func(t *target) error {
		fe, ok := t.sheet.(excel.FeatureEditor)
		if !ok {
			return fmt.Errorf("the %s backend cannot edit sheet features: %w", t.wb.Backend(), excel.ErrUnsupported)
		}
		switch a.Op {
		case "merge":
			if err := fe.MergeCells(ctx, t.rect); err != nil {
				return err
			}
			res.Linef("Merged %s.", t.ref(t.rect))
		case "unmerge":
			if err := fe.UnmergeCells(ctx, t.rect); err != nil {
				return err
			}
			res.Linef("Unmerged %s.", t.ref(t.rect))
		case "comment_set":
			if err := fe.SetComment(ctx, t.rect.Col1, t.rect.Row1, a.Author, a.Text); err != nil {
				return err
			}
			res.Linef("Set comment on %s!%s.", excel.QuoteSheet(t.name), excel.CellName(t.rect.Col1, t.rect.Row1))
		case "comment_delete":
			if err := fe.DeleteComment(ctx, t.rect.Col1, t.rect.Row1); err != nil {
				return err
			}
			res.Linef("Deleted comment on %s!%s.", excel.QuoteSheet(t.name), excel.CellName(t.rect.Col1, t.rect.Row1))
		case "freeze":
			if t.rect.IsZero() {
				if err := fe.SetFreezePanes(ctx, 0, 0); err != nil {
					return err
				}
				res.Linef("Unfroze panes on %s.", t.name)
			} else {
				cols, rows := t.rect.Col1-1, t.rect.Row1-1
				if err := fe.SetFreezePanes(ctx, cols, rows); err != nil {
					return err
				}
				res.Linef("Froze %d row(s) and %d column(s) on %s (split at %s).", rows, cols, t.name, excel.CellName(t.rect.Col1, t.rect.Row1))
			}
		case "validation_set":
			spec := excel.ValidationSpec{
				Type:     a.Type,
				Operator: a.Operator,
				Values:   a.Values,
				Formula1: a.Formula1,
				Formula2: a.Formula2,
				Prompt:   a.Prompt,
				ErrorMsg: a.ErrorMsg,
			}
			if err := fe.SetValidation(ctx, t.rect, spec); err != nil {
				return err
			}
			res.Linef("Added %s data validation on %s.", a.Type, t.ref(t.rect))
		case "validation_clear":
			if err := fe.ClearValidation(ctx, t.rect); err != nil {
				return err
			}
			res.Linef("Cleared data validation on %s.", t.ref(t.rect))
		case "chart_add":
			series := make([]excel.ChartSeriesSpec, len(a.Series))
			for i, sr := range a.Series {
				series[i] = excel.ChartSeriesSpec{
					Name:       sr.Name,
					Categories: sr.Categories,
					Values:     sr.Values,
				}
			}
			anchor := excel.CellName(t.rect.Col1, t.rect.Row1)
			chartType := a.Type
			if chartType == "" {
				chartType = "col"
			}
			spec := excel.ChartSpec{
				AnchorCell: anchor,
				Type:       chartType,
				Title:      a.Title,
				Width:      uint(max(0, a.Width)),
				Height:     uint(max(0, a.Height)),
				Series:     series,
			}
			if err := fe.AddChart(ctx, spec); err != nil {
				return err
			}
			res.Linef("Added %s chart at %s!%s (%d series).", chartType, excel.QuoteSheet(t.name), anchor, len(series))
		case "chart_delete":
			anchor := excel.CellName(t.rect.Col1, t.rect.Row1)
			if err := fe.DeleteChart(ctx, anchor); err != nil {
				return err
			}
			res.Linef("Deleted chart at %s!%s.", excel.QuoteSheet(t.name), anchor)
		case "cf_add":
			spec := excel.ConditionalFormatSpec{
				Kind:      a.Type,
				Operator:  a.Operator,
				Formula1:  a.Formula1,
				Formula2:  a.Formula2,
				Colors:    a.Colors,
				FontColor: a.FontColor,
				Bold:      a.Bold,
			}
			if err := fe.AddConditionalFormat(ctx, t.rect, spec); err != nil {
				return err
			}
			res.Linef("Added %s conditional formatting on %s.", a.Type, t.ref(t.rect))
		case "gridlines":
			show := false
			if a.Show != nil {
				show = *a.Show
			}
			if err := fe.SetGridLines(ctx, show); err != nil {
				return err
			}
			state := "Hidden"
			if show {
				state = "Shown"
			}
			res.Linef("%s gridlines on %s.", state, t.name)
		case "autofit":
			targetRect := t.rect
			if targetRect.IsZero() {
				used, err := t.sheet.UsedRange(ctx)
				if err != nil {
					return err
				}
				targetRect = used
			}
			if !targetRect.IsZero() {
				if err := fe.AutoFitColumns(ctx, targetRect, 10, 48); err != nil {
					return err
				}
			}
			res.Linef("Auto-fitted columns on %s (%s).", t.name, targetRect)
		case "print_fit":
			land := true
			if a.Landscape != nil {
				land = *a.Landscape
			}
			if err := fe.SetPrintFit(ctx, land, 1, 0); err != nil {
				return err
			}
			res.Linef("Configured print fit-to-1-page-wide (landscape=%v) on %s.", land, t.name)
		}
		return nil
	})
	return res, err
}
