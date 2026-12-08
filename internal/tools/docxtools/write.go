package docxtools

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/brand"
	"office-mcp/internal/docx"
	"office-mcp/internal/paths"
	"office-mcp/internal/tool"
)

type kpiCardArg struct {
	Label string `json:"label" jsonschema:"Short metric label (e.g. FY29E ARR)"`
	Value string `json:"value" jsonschema:"Hero figure (e.g. GH₵ 48.6M)"`
	Delta string `json:"delta,omitempty" jsonschema:"Optional variance or note"`
}

type chartSeriesArg struct {
	Name   string    `json:"name" jsonschema:"Series legend label"`
	Values []float64 `json:"values" jsonschema:"Numeric values aligned with categories"`
	Color  string    `json:"color,omitempty" jsonschema:"Optional #RRGGBB series color override"`
}

type chartArg struct {
	Type        string           `json:"type" jsonschema:"Native Word chart type: column, stacked_column, bar, or line,enum=column,enum=stacked_column,enum=bar,enum=line"`
	Title       string           `json:"title,omitempty" jsonschema:"Optional chart title displayed above the plot area"`
	Categories  []string         `json:"categories" jsonschema:"Category axis labels (e.g. FY26E..FY29E)"`
	Series      []chartSeriesArg `json:"series" jsonschema:"One or more numeric data series"`
	ValueFormat string           `json:"valueFormat,omitempty" jsonschema:"Optional OOXML number format code (e.g. #,##0.0 or 0.0%)"`
	ShowLegend  *bool            `json:"showLegend,omitempty" jsonschema:"Show legend above chart (default: true when multiple series)"`
	ShowLabels  *bool            `json:"showLabels,omitempty" jsonschema:"Show numeric data labels (default: true for single series)"`
}

type blockArg struct {
	Kind        string       `json:"kind,omitempty" jsonschema:"Block kind: paragraph (default), kicker, heading, bullet, quote, callout, kpi_strip, two_col, ledger, table, image, chart (native editable OOXML chart), or page_break,enum=paragraph,enum=kicker,enum=heading,enum=bullet,enum=quote,enum=callout,enum=kpi_strip,enum=two_col,enum=ledger,enum=table,enum=image,enum=chart,enum=page_break"`
	Level       int          `json:"level,omitempty" jsonschema:"For heading: level 1, 2 or 3 (default 1)"`
	Kicker      string       `json:"kicker,omitempty" jsonschema:"For callout, two_col left column, or ledger owner metadata"`
	Title       string       `json:"title,omitempty" jsonschema:"For ledger: merchant or customer name"`
	Quote       string       `json:"quote,omitempty" jsonschema:"For ledger: expressive serif italic pull quote"`
	Text        string       `json:"text,omitempty" jsonschema:"Text for paragraph, kicker, heading (supports *italic serif* spans), bullet, callout, two_col left column, or caption for image/chart"`
	RightKicker string       `json:"rightKicker,omitempty" jsonschema:"For two_col: right column uppercase eyebrow label"`
	RightText   string       `json:"rightText,omitempty" jsonschema:"For two_col: right column body text"`
	Cards       []kpiCardArg `json:"cards,omitempty" jsonschema:"For kpi_strip: up to 4 typographic KPI metric cards"`
	Rows        [][]string   `json:"rows,omitempty" jsonschema:"For table: rows of cell strings (single non-empty Col 0 creates a section subheader; bold accounting total rows; right-aligned numbers); for ledger: single row [Before, Turning Point, Life Now]"`
	ImagePath   string       `json:"imagePath,omitempty" jsonschema:"For image: absolute path to a PNG/JPEG file to embed cleanly"`
	Chart       *chartArg    `json:"chart,omitempty" jsonschema:"For chart: native editable OOXML chart embedded in Word (column, stacked_column, bar, line)"`
}

type writeArgs struct {
	Path        string     `json:"path" jsonschema:"Absolute path of the Word document (.docx), or the https:// URL of one in a synced SharePoint or OneDrive library"`
	Op          string     `json:"op" jsonschema:"create: write a new publication-grade editorial .docx document; append: append blocks to an existing .docx; replace_text: find-and-replace text across body, headers and footers preserving run formatting; set_table: update cells of an existing table in place,enum=create,enum=append,enum=replace_text,enum=set_table"`
	Overwrite   bool       `json:"overwrite,omitempty" jsonschema:"For create: replace an existing file at path (default: false)"`
	Theme       string     `json:"theme,omitempty" jsonschema:"For create: curated brand preset when brandPath is omitted (editorial, cobalt, tillflow, wallstreet, minimal, obsidian),enum=editorial,enum=cobalt,enum=tillflow,enum=wallstreet,enum=minimal,enum=obsidian"`
	BrandPath   string     `json:"brandPath,omitempty" jsonschema:"For create: optional path to a brand.json kit (from office_template) or any existing company .css/.pptx/.docx/.xlsx/.zip file to match its colors, monogram, and 3-font grammar"`
	Title       string     `json:"title,omitempty" jsonschema:"For create: executive masthead title (supports *italic serif* spans) and core document title metadata"`
	Subtitle    string     `json:"subtitle,omitempty" jsonschema:"For create: optional italic serif masthead subtitle"`
	Meta        string     `json:"meta,omitempty" jsonschema:"For create: optional monospace metadata strip below masthead"`
	Blocks      []blockArg `json:"blocks,omitempty" jsonschema:"For create or append: ordered editorial blocks to write"`
	Query       string     `json:"query,omitempty" jsonschema:"For replace_text: text or regular expression (regex=true) to find"`
	Replacement string     `json:"replacement,omitempty" jsonschema:"For replace_text: replacement text"`
	Regex       bool       `json:"regex,omitempty" jsonschema:"For replace_text: treat query as an RE2 regular expression"`
	Preview     bool       `json:"preview,omitempty" jsonschema:"For replace_text: preview matches without modifying the file"`
	TableIndex  int        `json:"tableIndex,omitempty" jsonschema:"For set_table: 1-based table index in the document (default 1)"`
	StartRow    int        `json:"startRow,omitempty" jsonschema:"For set_table: 0-based starting row index (default 0)"`
	StartCol    int        `json:"startCol,omitempty" jsonschema:"For set_table: 0-based starting column index (default 0)"`
	Values      [][]string `json:"values,omitempty" jsonschema:"For set_table: rows of cell text to write into the table"`
}

var writeOps = []string{"create", "append", "replace_text", "set_table"}

func (a *writeArgs) Normalize() error {
	if err := tool.OneOf("op", a.Op, writeOps...); err != nil {
		return err
	}
	if a.Op == "" {
		return fmt.Errorf("op is required (%s)", strings.Join(writeOps, ", "))
	}
	if a.Op == "create" {
		if a.Theme != "" {
			if err := tool.OneOf("theme", a.Theme, "editorial", "cobalt", "tillflow", "wallstreet", "minimal", "obsidian"); err != nil {
				return err
			}
		}
		p, err := paths.ResolveOutput(a.Path, ".docx")
		if err != nil {
			return err
		}
		a.Path = p
		return nil
	}
	p, err := paths.Resolve(a.Path, ".docx")
	if err != nil {
		return err
	}
	a.Path = p
	switch a.Op {
	case "append":
		if len(a.Blocks) == 0 {
			return fmt.Errorf("op=append needs blocks")
		}
	case "replace_text":
		if a.Query == "" {
			return fmt.Errorf("op=replace_text needs query")
		}
	case "set_table":
		if len(a.Values) == 0 {
			return fmt.Errorf("op=set_table needs values")
		}
		if a.StartRow < 0 || a.StartCol < 0 {
			return fmt.Errorf("startRow and startCol must be >= 0")
		}
	}
	return nil
}

var writeSpec = tool.Spec[writeArgs]{
	Name:   "docx_write",
	Title:  "Edit or create publication-grade Word document",
	Effect: tool.Destroys,
	Description: `Create or edit a publication-grade Word (.docx) document in pure Go, with dark-brand executive mastheads, brand monograms, embedded OOXML themes, 10 named typography styles, KPI strips, 2-column briefs, Open Ledger case blocks, callouts, pull quotes, aligned financial tables, and embedded visuals.

op=create creates a new styled .docx from blocks; refuses to overwrite unless overwrite=true.
op=append appends blocks to the end of an existing .docx body.
op=replace_text finds and replaces text across the document body, headers and footers while preserving run formatting; set preview=true to inspect without saving.
op=set_table updates cells in an existing table in place while keeping cell and text styling.`,
	Run: runWrite,
}

func toWriteBlocks(in []blockArg) []docx.WriteBlock {
	out := make([]docx.WriteBlock, len(in))
	for i, b := range in {
		cards := make([]docx.KPICard, len(b.Cards))
		for j, c := range b.Cards {
			cards[j] = docx.KPICard{Label: c.Label, Value: c.Value, Delta: c.Delta}
		}
		var ch *docx.ChartSpec
		if b.Chart != nil {
			series := make([]docx.ChartSeries, len(b.Chart.Series))
			for j, s := range b.Chart.Series {
				series[j] = docx.ChartSeries{Name: s.Name, Values: s.Values, Color: s.Color}
			}
			ch = &docx.ChartSpec{
				Type: b.Chart.Type, Title: b.Chart.Title, Categories: b.Chart.Categories,
				Series: series, ValueFormat: b.Chart.ValueFormat,
				ShowLegend: b.Chart.ShowLegend, ShowLabels: b.Chart.ShowLabels,
			}
		}
		out[i] = docx.WriteBlock{
			Kind: b.Kind, Level: b.Level, Kicker: b.Kicker, Title: b.Title, Quote: b.Quote,
			Text: b.Text, RightKicker: b.RightKicker, RightText: b.RightText,
			Cards: cards, Rows: b.Rows, ImagePath: b.ImagePath, Chart: ch,
		}
	}
	return out
}

func runWrite(ctx context.Context, env *tool.Env, a *writeArgs) (*tool.Result, error) {
	r := tool.New()
	switch a.Op {
	case "create":
		bk, err := brand.Resolve(a.BrandPath, a.Theme)
		if err != nil {
			return nil, err
		}
		blocks := toWriteBlocks(a.Blocks)
		if err := env.Store.CreateDocumentWithBrand(ctx, a.Path, a.Title, a.Subtitle, a.Meta, blocks, bk, a.Overwrite); err != nil {
			return nil, err
		}
		r.Linef("Created `%s` with %d block(s) (%s brand).", a.Path, len(blocks), bk.Name)
		return r, nil

	case "append":
		blocks := toWriteBlocks(a.Blocks)
		var added int
		err := env.Store.EditDocument(ctx, a.Path, func() error {
			var e error
			added, e = docx.Append(a.Path, blocks)
			return e
		})
		if err != nil {
			return nil, err
		}
		r.Linef("Appended %d block(s) to `%s`.", added, a.Path)
		return r, nil

	case "replace_text":
		var matches []docx.ReplaceMatch
		var err error
		if a.Preview {
			matches, err = docx.ReplaceText(a.Path, a.Query, a.Replacement, a.Regex, true)
		} else {
			err = env.Store.EditDocument(ctx, a.Path, func() error {
				var e error
				matches, e = docx.ReplaceText(a.Path, a.Query, a.Replacement, a.Regex, false)
				return e
			})
		}
		if err != nil {
			return nil, err
		}
		verb := "Replaced"
		if a.Preview {
			verb = "Preview (not saved):"
		}
		r.Linef("%s **%d** match(es) for %q.", verb, len(matches), a.Query)
		if len(matches) > 0 {
			rows := make([][]string, 0, min(len(matches), 50))
			for i, m := range matches {
				if i >= 50 {
					break
				}
				rows = append(rows, []string{m.Where, m.Before, m.After})
			}
			r.Table([]string{"Where", "Before", "After"}, rows)
		}
		return r, nil

	case "set_table":
		var changed int
		err := env.Store.EditDocument(ctx, a.Path, func() error {
			var e error
			changed, e = docx.SetTable(a.Path, a.TableIndex, a.StartRow, a.StartCol, a.Values)
			return e
		})
		if err != nil {
			return nil, err
		}
		r.Linef("Updated %d table cell(s) in `%s`.", changed, a.Path)
		return r, nil
	}
	return nil, fmt.Errorf("unsupported op %q", a.Op)
}
