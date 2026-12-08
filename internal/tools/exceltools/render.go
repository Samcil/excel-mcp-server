package exceltools

import (
	"context"
	"errors"
	"fmt"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/render"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

type renderArgs struct {
	tool.Workbook
	Sheet     string `json:"sheet,omitempty" jsonschema:"Sheet name. Not needed when range is a defined name or sheet-qualified (Data!A1:C9)"`
	Range     string `json:"range,omitempty" jsonschema:"Cells to draw: an A1 range, a sheet-qualified range or a defined name. Default: the sheet's used range (appearance: its first 60 rows × 26 columns)"`
	Style     string `json:"style,omitempty" jsonschema:"layout (default): a map of what every cell holds — inputs, formulas, cross-sheet links, labels, errors — that fits a whole sheet in one picture; appearance: what a person sees in Excel (fills, fonts, borders, number formats, widths),enum=layout,enum=appearance"`
	Engine    string `json:"engine,omitempty" jsonschema:"auto (default): pure Go for layout, a pixel-exact Excel capture for appearance when Excel drives the workbook; go: always pure Go; excel: Excel capture or fail,enum=auto,enum=go,enum=excel"`
	MaxPixels int    `json:"maxPixels,omitempty" jsonschema:"Longest side of the picture in pixels, 400 to 4000. Default 2000"`
}

func (a *renderArgs) Normalize() error {
	if a.Style == "" {
		a.Style = "layout"
	}
	if a.Engine == "" {
		a.Engine = "auto"
	}
	if a.MaxPixels == 0 {
		a.MaxPixels = 2000
	}
	if a.MaxPixels < 400 || a.MaxPixels > 4000 {
		return fmt.Errorf("maxPixels must be between 400 and 4000, not %d", a.MaxPixels)
	}
	if a.Style == "layout" && a.Engine == "excel" {
		return errors.New("the layout picture is drawn only by the go engine; use engine=auto or go, or style=appearance for an Excel capture")
	}
	return tool.First(
		a.ResolvePath(),
		tool.OneOf("style", a.Style, "layout", "appearance"),
		tool.OneOf("engine", a.Engine, "auto", "go", "excel"),
	)
}

// Limits that keep one call's memory and time bounded.
const (
	maxLayoutCells   = 2_000_000
	defaultAppRows   = 60
	defaultAppCols   = 26
	maxAppearanceRow = 500
	maxAppearanceCol = 150
)

var renderSpec = tool.Spec[renderArgs]{
	Name:   "excel_render",
	Title:  "Picture of a sheet",
	Effect: tool.Reads,
	Description: `Draw a sheet or range as a PNG, to understand its layout at a glance.

style=layout (default) colours every cell by what it holds: input numbers (blue), dates, text labels (amber), formulas (grey), formulas reaching other sheets (green) or other workbooks (orange), errors (red), empty (white); merges and tables are outlined and frozen panes marked. A whole 7000-row calculation sheet fits one picture: when cells are smaller than a pixel, blocks are merged and errors always stay visible. The reply also lists the cell counts and which columns and rows hold what, so it is useful even without looking at the image.

style=appearance draws what a person sees: fills, fonts, borders, alignment, number-formatted text, column widths and row heights, at 100% zoom. Without a range it shows the first 60 rows × 26 columns of the used range.

Needs no Excel. Use excel_read for the values themselves.`,
	Run: runRender,
}

func runRender(ctx context.Context, env *tool.Env, a *renderArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadWorkbook(ctx, a.Path, store.Saved, func(wb excel.Workbook) error {
		sheetName, target, err := excel.ResolveTarget(ctx, wb, a.Sheet, a.Range)
		if err != nil {
			return err
		}
		sh, err := wb.Sheet(ctx, sheetName)
		if err != nil {
			return err
		}
		explicit := !target.IsZero()
		used, err := sh.UsedRange(ctx)
		if err != nil {
			return err
		}
		if !explicit {
			if target = used; target.IsZero() {
				res = tool.Text("Sheet %q is empty.", sheetName)
				return nil
			}
		}
		if a.Style == "layout" {
			res, err = renderLayout(ctx, wb, sh, target, a)
		} else {
			res, err = renderAppearance(ctx, wb, sh, target, explicit, a)
		}
		return err
	})
	return res, err
}

func renderLayout(ctx context.Context, wb excel.Workbook, sh excel.Sheet, target excel.Rect, a *renderArgs) (*tool.Result, error) {
	if target.Cells() > maxLayoutCells {
		return nil, fmt.Errorf("%s is %s cells, more than the %s one picture can hold; give a smaller range",
			target, render.Thousands(target.Cells()), render.Thousands(maxLayoutCells))
	}
	grid, err := sh.Read(ctx, target, excel.Values|excel.Formulas)
	if err != nil {
		return nil, err
	}
	app, appNote := appearanceOf(ctx, sh, target)
	infos, _ := wb.Sheets(ctx)
	regions := regionsFrom(infos, sh.Name())
	cl := classifierOf(ctx, wb, sh.Name(), infos)
	place := excel.QuoteSheet(sh.Name()) + "!" + target.String()
	out := render.Layout(grid, app, render.LayoutOptions{Title: place, MaxPixels: a.MaxPixels, Regions: regions, Classifier: cl})
	png, err := render.EncodePNG(out.Image)
	if err != nil {
		return nil, err
	}

	r := tool.New()
	b := out.Image.Bounds()
	r.Linef("**%s** · layout · %d×%d px · %s", place, b.Dx(), b.Dy(), out.Scale())
	r.Table([]string{"fill", "cells hold", "count"}, legendRows(&out.Counts))
	if out.RowsPerPixel > 1 || out.ColsPerPixel > 1 {
		r.Note("Each pixel covers a block of cells: it takes the block's most common non-empty kind, paler the more of the block is empty; any error in a block makes it red.")
	}
	r.Heading(3, "Structure")
	r.Bullet("Columns (most common kind): %s", describeColumns(render.ColumnsWith(grid, cl), 40))
	r.Bullet("Rows (bands with the same pattern across the columns): %s", describeBands(render.RowsWith(grid, cl), 30))
	describeFeatures(r, app, regions, out)
	if appNote != "" {
		r.Note("%s", appNote)
	}
	if !out.TextShown {
		r.Note("Cells are too small to carry their text. For labels, render a smaller range (about 100 rows × 25 columns) or use style=appearance.")
	}
	r.Image(png, fmt.Sprintf("Layout of %s (%s).", place, out.Scale()))
	return r, nil
}

// appearanceOf returns the sheet's merges, panes and hidden rows when the
// backend can report them; the layout is still useful without them.
func appearanceOf(ctx context.Context, sh excel.Sheet, r excel.Rect) (*excel.Appearance, string) {
	ar, ok := sh.(excel.AppearanceReader)
	if !ok {
		return nil, "This backend cannot report merges, frozen panes or hidden rows, so they are not marked."
	}
	app, err := ar.Appearance(ctx, r)
	if err != nil {
		return nil, "Merges, frozen panes and hidden rows are not marked: " + err.Error()
	}
	return app, ""
}

func regionsFrom(infos []excel.SheetInfo, sheet string) []render.Region {
	var out []render.Region
	for _, info := range infos {
		if info.Name != sheet {
			continue
		}
		for _, t := range info.Tables {
			if rr, err := excel.ParseRect(t.Range); err == nil {
				out = append(out, render.Region{Kind: "table", Name: t.Name, Rect: rr})
			}
		}
		for _, p := range info.PivotTables {
			if rr, err := excel.ParseRect(p.Range); err == nil {
				out = append(out, render.Region{Kind: "pivot", Name: p.Name, Rect: rr})
			}
		}
	}
	return out
}

func classifierOf(ctx context.Context, wb excel.Workbook, sheet string, infos []excel.SheetInfo) *render.Classifier {
	names, _ := wb.Names(ctx)
	return render.NewClassifier(sheet, names, infos)
}

var colourNames = [render.NumClasses]string{"white", "amber", "blue", "lavender", "grey", "green", "orange", "red"}

func legendRows(c *render.Counts) [][]string {
	rows := make([][]string, 0, render.NumClasses)
	for k := render.Label; k < render.NumClasses; k++ {
		rows = append(rows, []string{colourNames[k], k.String(), render.Thousands(c[k])})
	}
	return append(rows, []string{colourNames[render.Empty], render.Empty.String(), render.Thousands(c[render.Empty])})
}

// describeColumns renders runs as "A input date · B–G input number · ...".
func describeColumns(runs []render.Run, limit int) string {
	return elide(len(runs), limit, func(i int) string {
		run := runs[i]
		span := excel.ColumnName(run.From)
		if run.To != run.From {
			span += "–" + excel.ColumnName(run.To)
		}
		return span + " " + run.Class.String()
	})
}

// describeBands renders bands as "1 text · 2–40 text, input number, formula".
func describeBands(bands []render.Band, limit int) string {
	return elide(len(bands), limit, func(i int) string {
		b := bands[i]
		span := fmt.Sprint(b.From)
		if b.To != b.From {
			span = fmt.Sprintf("%d–%d", b.From, b.To)
		}
		if len(b.Kinds) == 0 {
			return span + " empty"
		}
		kinds := make([]string, len(b.Kinds))
		for k, c := range b.Kinds {
			kinds[k] = c.String()
		}
		return span + " " + strings.Join(kinds, ", ")
	})
}

// elide joins n items with " · ", keeping the first and last few when there
// are more than limit.
func elide(n, limit int, item func(int) string) string {
	parts := make([]string, 0, min(n, limit+1))
	for i := 0; i < n; i++ {
		if n > limit && i == limit-5 {
			parts = append(parts, fmt.Sprintf("… %d more …", n-limit))
		}
		if n > limit && i >= limit-5 && i < n-5 {
			continue
		}
		parts = append(parts, item(i))
	}
	return strings.Join(parts, " · ")
}

func describeFeatures(r *tool.Result, app *excel.Appearance, regions []render.Region, out *render.LayoutResult) {
	for _, reg := range regions {
		r.Bullet("%s %s at %s (outlined)", reg.Kind, reg.Name, reg.Rect)
	}
	if app == nil {
		return
	}
	if n := len(app.Merges); n > 0 {
		list := make([]string, 0, min(n, 12))
		for i, m := range app.Merges {
			if i == 12 {
				list = append(list, fmt.Sprintf("and %d more", n-12))
				break
			}
			list = append(list, m.String())
		}
		r.Bullet("%d merged areas: %s", n, strings.Join(list, ", "))
	}
	if app.FrozenRows > 0 || app.FrozenCols > 0 {
		var parts []string
		switch {
		case app.FrozenRows == 1:
			parts = append(parts, "row 1")
		case app.FrozenRows > 1:
			parts = append(parts, fmt.Sprintf("rows 1–%d", app.FrozenRows))
		}
		switch {
		case app.FrozenCols == 1:
			parts = append(parts, "column A")
		case app.FrozenCols > 1:
			parts = append(parts, "columns A–"+excel.ColumnName(app.FrozenCols))
		}
		r.Bullet("Frozen panes: %s (dashed magenta line)", strings.Join(parts, " and "))
	}
	if out.HiddenRows > 0 || out.HiddenCols > 0 {
		r.Bullet("Hidden: %d rows, %d columns (dark red marks on the header edges)", out.HiddenRows, out.HiddenCols)
	}
}

func renderAppearance(ctx context.Context, wb excel.Workbook, sh excel.Sheet, target excel.Rect, explicit bool, a *renderArgs) (*tool.Result, error) {
	area := target
	if !explicit {
		area.Row2 = min(area.Row2, area.Row1+defaultAppRows-1)
		area.Col2 = min(area.Col2, area.Col1+defaultAppCols-1)
	} else {
		area.Row2 = min(area.Row2, area.Row1+maxAppearanceRow-1)
		area.Col2 = min(area.Col2, area.Col1+maxAppearanceCol-1)
	}
	place := excel.QuoteSheet(sh.Name()) + "!"
	if pt, ok := sh.(excel.PictureTaker); ok && a.Engine != "go" {
		png, err := pt.Picture(ctx, area)
		if err != nil {
			return nil, err
		}
		r := tool.New()
		r.Linef("**%s%s** · appearance · captured by Excel", place, area)
		noteCrop(r, place, target, area)
		r.Image(png, fmt.Sprintf("%s%s as Excel draws it.", place, area))
		return r, nil
	}
	if a.Engine == "excel" {
		return nil, fmt.Errorf("a pixel-exact Excel picture needs Microsoft Excel driving this workbook, and it was opened by the pure-Go backend; use engine=go: %w", excel.ErrUnsupported)
	}
	ar, ok := sh.(excel.AppearanceReader)
	if !ok {
		return nil, fmt.Errorf("this backend cannot report cell formats, so it cannot draw the appearance; use style=layout: %w", excel.ErrUnsupported)
	}
	app, err := ar.Appearance(ctx, area)
	if err != nil {
		return nil, err
	}
	shown := render.FitAppearance(app, a.MaxPixels)
	grid, err := sh.Read(ctx, shown, excel.Values|excel.Formulas|excel.Display)
	if err != nil {
		return nil, err
	}
	img := render.Appearance(grid, app, render.AppearanceOptions{MaxPixels: a.MaxPixels})
	png, err := render.EncodePNG(img)
	if err != nil {
		return nil, err
	}
	infos, _ := wb.Sheets(ctx)
	cl := classifierOf(ctx, wb, sh.Name(), infos)
	var counts render.Counts
	for i := range grid.Cells {
		counts[cl.Classify(&grid.Cells[i])]++
	}
	r := tool.New()
	r.Linef("**%s%s** · appearance · %d×%d px at 100%% zoom", place, shown, img.Rect.Dx(), img.Rect.Dy())
	noteCrop(r, place, target, shown)
	r.Linef("Cells: %s.", countSummary(&counts))
	r.Note("Drawn without Excel, with the Go fonts standing in for the workbook's: positions, colours and text match, glyph shapes do not. Conditional formats, charts, pictures and shapes are not drawn.")
	r.Image(png, fmt.Sprintf("%s%s as it appears in Excel.", place, shown))
	return r, nil
}

func noteCrop(r *tool.Result, place string, target, shown excel.Rect) {
	if shown == target {
		return
	}
	var next []string
	if shown.Row2 < target.Row2 {
		next = append(next, place+excel.Rect{Col1: shown.Col1, Row1: shown.Row2 + 1, Col2: shown.Col2, Row2: min(target.Row2, shown.Row2+shown.Rows())}.String())
	}
	if shown.Col2 < target.Col2 {
		next = append(next, place+excel.Rect{Col1: shown.Col2 + 1, Row1: shown.Row1, Col2: min(target.Col2, shown.Col2+shown.Cols()), Row2: shown.Row2}.String())
	}
	r.Note("Showing %s of %s, the part that fits one picture. Next: range %s.", shown, target, strings.Join(next, " or "))
}

func countSummary(c *render.Counts) string {
	var parts []string
	for k := render.Label; k < render.NumClasses; k++ {
		if c[k] > 0 {
			parts = append(parts, fmt.Sprintf("%s %s", render.Thousands(c[k]), k))
		}
	}
	parts = append(parts, render.Thousands(c[render.Empty])+" empty")
	return strings.Join(parts, ", ")
}
