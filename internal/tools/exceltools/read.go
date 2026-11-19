package exceltools

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

type readArgs struct {
	tool.Workbook
	Sheet    string `json:"sheet,omitempty" jsonschema:"Sheet name. Not needed when range is a defined name or sheet-qualified (Data!A1:C9)"`
	Range    string `json:"range,omitempty" jsonschema:"Cells to read: an A1 range (B2:F40), a sheet-qualified range, or a defined name. Default: the sheet's used range, one page at a time"`
	Show     string `json:"show,omitempty" jsonschema:"all (default): formula and value; values: stored values; formulas: formula text where there is one; display: text as formatted in Excel (2.20% rather than 0.022),enum=all,enum=values,enum=formulas,enum=display"`
	Source   string `json:"source,omitempty" jsonschema:"saved (default): values last saved, no Excel needed, add-in results kept; live: the workbook open in Excel including unsaved edits; recalc: recalculate in Excel first,enum=saved,enum=live,enum=recalc"`
	MaxCells int    `json:"maxCells,omitempty" jsonschema:"Largest page to return, in cells. Default 4000 (the server setting OFFICE_MCP_PAGE_CELLS)"`
	tool.Format
}

func (a *readArgs) Normalize() error {
	if a.Show == "" {
		a.Show = "all"
	}
	if a.MaxCells < 0 {
		a.MaxCells = 0
	}
	return tool.First(
		a.ResolvePath(),
		tool.OneOf("show", a.Show, "all", "values", "formulas", "display"),
		tool.OneOf("source", a.Source, "saved", "live", "recalc"),
		a.Format.Check(),
	)
}

func (a *readArgs) want() excel.Want {
	switch a.Show {
	case "values":
		return excel.Values
	case "formulas":
		return excel.Values | excel.Formulas
	case "display":
		return excel.Values | excel.Display
	}
	return excel.Values | excel.Formulas
}

var readSpec = tool.Spec[readArgs]{
	Name:   "excel_read",
	Title:  "Read cells",
	Effect: tool.Reads,
	Description: `Read the cells of a range, a defined name or a whole sheet.

Values are the stored values, never number-formatted text: a rate shown as 2.20% reads as 0.022. Dates read as ISO-8601. Use show=display for the text as Excel shows it, show=formulas or show=all for formulas.

Large ranges come a page at a time; the reply names the next range to read. Empty rows are skipped and row numbers are kept, so gaps are visible.

Use source=saved (the default) for workbooks whose formulas call add-ins you do not have: their last saved results are still readable.`,
	Run: runRead,
}

func runRead(ctx context.Context, env *tool.Env, a *readArgs) (*tool.Result, error) {
	var res *tool.Result
	err := env.Store.ReadWorkbook(ctx, a.Path, store.Source(a.Source), func(wb excel.Workbook) error {
		sheetName, target, err := excel.ResolveTarget(ctx, wb, a.Sheet, a.Range)
		if err != nil {
			return err
		}
		sh, err := wb.Sheet(ctx, sheetName)
		if err != nil {
			return err
		}
		if target.IsZero() {
			if target, err = sh.UsedRange(ctx); err != nil {
				return err
			}
			if target.IsZero() {
				res = tool.Text("Sheet %q is empty.", sheetName)
				return nil
			}
		}
		limit := a.MaxCells
		if limit == 0 {
			limit = env.PageCells
		}
		page := target.Pages(max(limit, 1))[0]
		var next excel.Rect
		if page.Row2 < target.Row2 {
			next = excel.Rect{Col1: target.Col1, Row1: page.Row2 + 1, Col2: target.Col2, Row2: target.Row2}
		}
		grid, err := sh.Read(ctx, page, a.want())
		if err != nil {
			return err
		}
		if a.JSON() {
			res = tool.JSON(gridJSON(sheetName, page, next, grid, a.Show))
		} else {
			res = gridMarkdown(sheetName, target, page, next, grid, a.Show, wb.Backend())
		}
		return nil
	})
	return res, err
}

func cellText(c *excel.Cell, show string) string {
	var s string
	switch show {
	case "values":
		s = c.Value
	case "display":
		s = c.Display
		if s == "" {
			s = c.Value
		}
	case "formulas":
		s = c.Formula
		if s == "" {
			s = c.Value
		}
	default:
		if c.Formula != "" {
			s = c.Formula + " → " + c.Value
		} else {
			s = c.Value
		}
	}
	return escapeTSV(s)
}

func escapeTSV(s string) string {
	if !strings.ContainsAny(s, "\t\r\n") {
		return s
	}
	return strings.NewReplacer("\t", `\t`, "\r\n", `\n`, "\n", `\n`, "\r", `\n`).Replace(s)
}

func gridMarkdown(sheet string, target, page, next excel.Rect, g *excel.Grid, show, backend string) *tool.Result {
	r := tool.New()
	header := fmt.Sprintf("**%s!%s**", excel.QuoteSheet(sheet), page)
	if page != target {
		header += fmt.Sprintf(" (part of %s)", target)
	}
	r.Linef("%s · show=%s · backend=%s", header, show, backend)

	var b strings.Builder
	b.WriteString("row")
	for col := page.Col1; col <= page.Col2; col++ {
		b.WriteString("\t" + excel.ColumnName(col))
	}
	b.WriteByte('\n')
	cells, skipped := 0, 0
	for i := 0; i < page.Rows(); i++ {
		row := g.Row(i)
		empty := true
		for j := range row {
			if row[j].Kind != excel.Empty || row[j].Formula != "" {
				empty = false
				break
			}
		}
		if empty {
			skipped++
			continue
		}
		fmt.Fprintf(&b, "%d", page.Row1+i)
		for j := range row {
			b.WriteByte('\t')
			if row[j].Kind != excel.Empty || row[j].Formula != "" {
				b.WriteString(cellText(&row[j], show))
				cells++
			}
		}
		b.WriteByte('\n')
	}
	r.Block("tsv", b.String())
	summary := fmt.Sprintf("%d non-empty cells", cells)
	if skipped > 0 {
		summary += fmt.Sprintf(", %d empty rows omitted", skipped)
	}
	r.Linef("%s.", summary)
	if !next.IsZero() {
		r.Note("More rows: read range %s!%s next.", excel.QuoteSheet(sheet), next)
	}
	return r
}

type cellJSON struct {
	Cell    string `json:"cell"`
	Value   string `json:"value,omitempty"`
	Kind    string `json:"kind"`
	Formula string `json:"formula,omitempty"`
	Display string `json:"display,omitempty"`
}

type readJSON struct {
	Sheet string     `json:"sheet"`
	Range string     `json:"range"`
	Next  string     `json:"next,omitempty"`
	Cells []cellJSON `json:"cells"`
}

func gridJSON(sheet string, page, next excel.Rect, g *excel.Grid, show string) readJSON {
	out := readJSON{Sheet: sheet, Range: page.String(), Next: next.String(), Cells: []cellJSON{}}
	g.Each(func(col, row int, c *excel.Cell) {
		cj := cellJSON{Cell: excel.CellName(col, row), Kind: c.Kind.String()}
		if show != "formulas" || c.Formula == "" {
			cj.Value = c.Value
		}
		if show != "values" && show != "display" {
			cj.Formula = c.Formula
		}
		if show == "display" {
			cj.Display = c.Display
		}
		out.Cells = append(out.Cells, cj)
	})
	return out
}
