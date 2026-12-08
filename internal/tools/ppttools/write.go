package ppttools

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/brand"
	"office-mcp/internal/paths"
	"office-mcp/internal/pptx"
	"office-mcp/internal/tool"
)

type kpiCardArg struct {
	Label string `json:"label" jsonschema:"Short metric label (e.g. EXPECTED CASH)"`
	Value string `json:"value" jsonschema:"Hero figure (e.g. GH₵ 3,185)"`
	Delta string `json:"delta,omitempty" jsonschema:"Optional variance or proof tag (e.g. +42% YoY)"`
}

type chartSeriesArg struct {
	Name   string    `json:"name" jsonschema:"Series display name"`
	Values []float64 `json:"values" jsonschema:"Numeric values corresponding to categories"`
	Color  string    `json:"color,omitempty" jsonschema:"Optional #RRGGBB series color override"`
}

type chartArg struct {
	Type        string           `json:"type,omitempty" jsonschema:"Native OOXML chart type: column, stacked_column, bar, line, or doughnut"`
	Title       string           `json:"title,omitempty" jsonschema:"Chart title"`
	Categories  []string         `json:"categories" jsonschema:"Category labels along X/Y axis"`
	Series      []chartSeriesArg `json:"series" jsonschema:"One or more numeric data series"`
	ValueFormat string           `json:"valueFormat,omitempty" jsonschema:"Excel/OOXML number format code (e.g. \"GH₵\"#,##0.0 or 0.0%)"`
	ShowLegend  *bool            `json:"showLegend,omitempty" jsonschema:"Show series legend"`
	ShowLabels  *bool            `json:"showLabels,omitempty" jsonschema:"Show direct data labels"`
}

type pillarArg struct {
	Num     string `json:"num" jsonschema:"Monospace index or timestamp (e.g. 01 / POS or 11:15 AM)"`
	Title   string `json:"title" jsonschema:"Pillar or beat headline"`
	Body    string `json:"body" jsonschema:"Editorial description"`
	Caption string `json:"caption,omitempty" jsonschema:"Optional monospace proof tag"`
}

type ledgerArg struct {
	Shop       string   `json:"shop" jsonschema:"Merchant or customer name"`
	Owner      string   `json:"owner" jsonschema:"Owner & operational metadata"`
	Quote      string   `json:"quote" jsonschema:"Expressive serif italic pull quote"`
	Before     string   `json:"before" jsonschema:"Before state narrative"`
	Turning    string   `json:"turning" jsonschema:"Turning point narrative"`
	Now        string   `json:"now" jsonschema:"Life now / quantified outcome"`
	Benchmarks []string `json:"benchmarks,omitempty" jsonschema:"Optional secondary proof cards below the ledger"`
}

type receiptItemArg struct {
	Label  string `json:"label" jsonschema:"Receipt line item label"`
	Amount string `json:"amount" jsonschema:"Formatted price or amount"`
	Accent string `json:"accent,omitempty" jsonschema:"Optional semantic color: green or crimson"`
}

type receiptArg struct {
	Header   string           `json:"header" jsonschema:"Receipt header title"`
	Subhead  string           `json:"subhead,omitempty" jsonschema:"Branch and opening float metadata"`
	Status   string           `json:"status,omitempty" jsonschema:"Live sync / offline-safe badge text"`
	Items    []receiptItemArg `json:"items" jsonschema:"Receipt transaction lines"`
	Expected string           `json:"expected,omitempty" jsonschema:"Expected cash figure"`
	Counted  string           `json:"counted,omitempty" jsonschema:"Actual counted cash figure"`
	Variance string           `json:"variance,omitempty" jsonschema:"Variance status line"`
}

type tierArg struct {
	Tag      string   `json:"tag" jsonschema:"Uppercase monospace stage tag"`
	Name     string   `json:"name" jsonschema:"Tier name (e.g. Starter, Growth, Pro)"`
	Price    string   `json:"price" jsonschema:"Formatted hero price"`
	Unit     string   `json:"unit,omitempty" jsonschema:"Billing unit (e.g. /month)"`
	SaveNote string   `json:"saveNote,omitempty" jsonschema:"Annual billing savings note"`
	Bullets  []string `json:"bullets" jsonschema:"Included capabilities"`
	Addon    string   `json:"addon,omitempty" jsonschema:"Optional add-on callout"`
	Featured bool     `json:"featured,omitempty" jsonschema:"Invert card to deep brand cobalt as featured tier"`
}

type calloutArg struct {
	Kicker string `json:"kicker,omitempty" jsonschema:"Short uppercase callout label"`
	Text   string `json:"text" jsonschema:"Callout insight text"`
}

type slideContentArg struct {
	Layout      string      `json:"layout,omitempty" jsonschema:"Slide room & layout grammar: cover, light, tinted, dark, split, pillars, timeline, ledger, tiers, pricing, closing, or content"`
	Kicker      string      `json:"kicker,omitempty" jsonschema:"Uppercase monospace eyebrow label above the title"`
	Title       string      `json:"title,omitempty" jsonschema:"Slide title text (wrap words in *asterisks* for expressive italic serif emphasis)"`
	Subtitle    string      `json:"subtitle,omitempty" jsonschema:"Italic serif takeaway subtitle below the title"`
	Watermark   string      `json:"watermark,omitempty" jsonschema:"Optional subtle oversized background typographic glyph (e.g. GH₵)"`
	TrustBar    string      `json:"trustBar,omitempty" jsonschema:"Optional cover bottom-left proof statement"`
	Body        string      `json:"body,omitempty" jsonschema:"Body paragraph text"`
	Bullets     []string    `json:"bullets,omitempty" jsonschema:"Editorial em-dash bullet lines"`
	Callout     *calloutArg `json:"callout,omitempty" jsonschema:"Optional highlighted callout box"`
	Cards       []kpiCardArg `json:"cards,omitempty" jsonschema:"Up to 4 hairline KPI metric cards"`
	Table       [][]string  `json:"table,omitempty" jsonschema:"Publication-grade horizontal-hairline table rows"`
	Chart       *chartArg   `json:"chart,omitempty" jsonschema:"Native editable OOXML vector chart"`
	Pillars     []pillarArg `json:"pillars,omitempty" jsonschema:"Architectural 4-row Swiss ledger or 4-column timeline beats"`
	PillarStyle string      `json:"pillarStyle,omitempty" jsonschema:"rows (default) or columns for pillars"`
	Ledger      *ledgerArg  `json:"ledger,omitempty" jsonschema:"Open Ledger customer case study spread"`
	Receipt     *receiptArg `json:"receipt,omitempty" jsonschema:"Sculptural vector thermal receipt card"`
	Tiers       []tierArg   `json:"tiers,omitempty" jsonschema:"Architectural 3-tier pricing / product stages grid"`
	ImagePath   string      `json:"imagePath,omitempty" jsonschema:"Optional absolute path to a PNG/JPEG visual to embed"`
	Notes       string      `json:"notes,omitempty" jsonschema:"Optional speaker notes"`
	Footer      string      `json:"footer,omitempty" jsonschema:"Optional slide footer text"`
}

type pptWriteArgs struct {
	Path        string            `json:"path" jsonschema:"Absolute path of the presentation (.pptx or .pptm), or the https:// URL of one in a synced SharePoint or OneDrive library"`
	Op          string            `json:"op" jsonschema:"create: create a new art-directed .pptx deck; replace_text: find-and-replace text across slides and notes (preserves formatting); set_table: update cells of a table on slide; set_notes: set speaker notes on slide; add_slide: append a new slide; delete_slide: remove slide(s),enum=create,enum=replace_text,enum=set_table,enum=set_notes,enum=add_slide,enum=delete_slide"`
	Overwrite   bool              `json:"overwrite,omitempty" jsonschema:"For create: replace an existing file at path (default: false)"`
	Theme       string            `json:"theme,omitempty" jsonschema:"For create: curated brand preset when brandPath is omitted (editorial, cobalt, tillflow, wallstreet, minimal, obsidian),enum=editorial,enum=cobalt,enum=tillflow,enum=wallstreet,enum=minimal,enum=obsidian"`
	BrandPath   string            `json:"brandPath,omitempty" jsonschema:"For create: optional path to a brand.json kit (from office_template) or any existing company .css/.pptx/.docx/.xlsx/.zip file to match its colors, monogram, and 3-font grammar"`
	Slides      []int             `json:"slides,omitempty" jsonschema:"1-based slide numbers for replace_text (omitted = all) or delete_slide"`
	Slide       int               `json:"slide,omitempty" jsonschema:"1-based slide number for set_table or set_notes"`
	Query       string            `json:"query,omitempty" jsonschema:"For replace_text: text or regular expression (regex=true) to find"`
	Replacement string            `json:"replacement,omitempty" jsonschema:"For replace_text: replacement text"`
	Regex       bool              `json:"regex,omitempty" jsonschema:"For replace_text: treat query as an RE2 regular expression"`
	Preview     bool              `json:"preview,omitempty" jsonschema:"For replace_text: show planned replacements without modifying the file"`
	TableIndex  int               `json:"tableIndex,omitempty" jsonschema:"For set_table: 1-based table index on the slide (default 1)"`
	TableName   string            `json:"tableName,omitempty" jsonschema:"For set_table: shape name of the table (overrides tableIndex)"`
	StartRow    int               `json:"startRow,omitempty" jsonschema:"For set_table: 0-based starting row index (default 0)"`
	StartCol    int               `json:"startCol,omitempty" jsonschema:"For set_table: 0-based starting column index (default 0)"`
	Values      [][]string        `json:"values,omitempty" jsonschema:"For set_table: rows of cell text to write into the table"`
	Title       string            `json:"title,omitempty" jsonschema:"For add_slide: title of the new slide"`
	Body        string            `json:"body,omitempty" jsonschema:"For add_slide: body text of the new slide"`
	Bullets     []string          `json:"bullets,omitempty" jsonschema:"For add_slide: bullet lines for the new slide"`
	Table       [][]string        `json:"table,omitempty" jsonschema:"For add_slide: optional table rows to place on the new slide"`
	Notes       string            `json:"notes,omitempty" jsonschema:"For set_notes or add_slide: speaker notes text"`
	DeckSlides  []slideContentArg `json:"deckSlides,omitempty" jsonschema:"For create: list of art-directed slides to include in the new deck"`
}

var pptWriteOps = []string{"create", "replace_text", "set_table", "set_notes", "add_slide", "delete_slide"}

func (a *pptWriteArgs) Normalize() error {
	if err := tool.OneOf("op", a.Op, pptWriteOps...); err != nil {
		return err
	}
	if a.Op == "" {
		return fmt.Errorf("op is required (%s)", strings.Join(pptWriteOps, ", "))
	}
	if a.Op == "create" {
		if a.Theme != "" {
			if err := tool.OneOf("theme", a.Theme, "editorial", "cobalt", "tillflow", "wallstreet", "minimal", "obsidian"); err != nil {
				return err
			}
		}
		p, err := paths.ResolveOutput(a.Path, ".pptx")
		if err != nil {
			return err
		}
		a.Path = p
		return nil
	}
	p, err := paths.Resolve(a.Path, ".pptx", ".pptm", ".potx", ".ppsx")
	if err != nil {
		return err
	}
	a.Path = p
	switch a.Op {
	case "replace_text":
		if a.Query == "" {
			return fmt.Errorf("op=replace_text needs query")
		}
	case "set_table":
		if a.Slide < 1 {
			return fmt.Errorf("op=set_table needs slide (1-based)")
		}
		if len(a.Values) == 0 {
			return fmt.Errorf("op=set_table needs values (rows of cell text)")
		}
		if a.StartRow < 0 || a.StartCol < 0 {
			return fmt.Errorf("startRow and startCol must be >= 0")
		}
	case "set_notes":
		if a.Slide < 1 {
			return fmt.Errorf("op=set_notes needs slide (1-based)")
		}
	case "delete_slide":
		if len(a.Slides) == 0 {
			return fmt.Errorf("op=delete_slide needs slides (1-based slide numbers)")
		}
	}
	return nil
}

var writeSpec = tool.Spec[pptWriteArgs]{
	Name:   "pptx_write",
	Title:  "Edit or create art-directed PowerPoint deck",
	Effect: tool.Destroys,
	Description: `Create or edit an art-directed PowerPoint (.pptx) presentation in pure Go, with multi-layout Slide Masters, native editable OOXML charts, asymmetric 2-column splits, Swiss pillar ledgers, Open Ledger case study spreads, and zero PowerPoint installation required.

op=create writes a new 16:9 .pptx deck from deckSlides (or title/bullets/table/notes for a single slide); refuses to overwrite unless overwrite=true.
op=replace_text finds and replaces text across shapes, tables and speaker notes while preserving run formatting; set preview=true to inspect matches without saving.
op=set_table updates table cells on a slide in place (preserving cell styles).
op=set_notes sets or replaces a slide's speaker notes.
op=add_slide appends a new slide reusing the deck's existing layout.
op=delete_slide removes the listed 1-based slide numbers.`,
	Run: runPPTWrite,
}

func toSlideContent(s slideContentArg) pptx.SlideContent {
	cards := make([]pptx.KPICard, len(s.Cards))
	for i, c := range s.Cards {
		cards[i] = pptx.KPICard{Label: c.Label, Value: c.Value, Delta: c.Delta}
	}
	var callout *pptx.CalloutSpec
	if s.Callout != nil {
		callout = &pptx.CalloutSpec{Kicker: s.Callout.Kicker, Text: s.Callout.Text}
	}
	var chart *pptx.ChartSpec
	if s.Chart != nil {
		ser := make([]pptx.ChartSeriesSpec, len(s.Chart.Series))
		for i, sr := range s.Chart.Series {
			ser[i] = pptx.ChartSeriesSpec{Name: sr.Name, Values: sr.Values, Color: sr.Color}
		}
		chart = &pptx.ChartSpec{
			Type: s.Chart.Type, Title: s.Chart.Title, Categories: s.Chart.Categories,
			Series: ser, ValueFormat: s.Chart.ValueFormat,
			ShowLegend: s.Chart.ShowLegend, ShowLabels: s.Chart.ShowLabels,
		}
	}
	var pillars []pptx.PillarSpec
	for _, p := range s.Pillars {
		pillars = append(pillars, pptx.PillarSpec{Num: p.Num, Title: p.Title, Body: p.Body, Caption: p.Caption})
	}
	var ledger *pptx.LedgerSpec
	if s.Ledger != nil {
		ledger = &pptx.LedgerSpec{
			Shop: s.Ledger.Shop, Owner: s.Ledger.Owner, Quote: s.Ledger.Quote,
			Before: s.Ledger.Before, Turning: s.Ledger.Turning, Now: s.Ledger.Now,
			Benchmarks: s.Ledger.Benchmarks,
		}
	}
	var receipt *pptx.ReceiptSpec
	if s.Receipt != nil {
		items := make([]pptx.ReceiptItem, len(s.Receipt.Items))
		for i, it := range s.Receipt.Items {
			items[i] = pptx.ReceiptItem{Label: it.Label, Amount: it.Amount, Accent: it.Accent}
		}
		receipt = &pptx.ReceiptSpec{
			Header: s.Receipt.Header, Subhead: s.Receipt.Subhead, Status: s.Receipt.Status,
			Items: items, Expected: s.Receipt.Expected, Counted: s.Receipt.Counted, Variance: s.Receipt.Variance,
		}
	}
	var tiers []pptx.TierSpec
	for _, tr := range s.Tiers {
		tiers = append(tiers, pptx.TierSpec{
			Tag: tr.Tag, Name: tr.Name, Price: tr.Price, Unit: tr.Unit,
			SaveNote: tr.SaveNote, Bullets: tr.Bullets, Addon: tr.Addon, Featured: tr.Featured,
		})
	}
	return pptx.SlideContent{
		Layout: s.Layout, Kicker: s.Kicker, Title: s.Title, Subtitle: s.Subtitle,
		Watermark: s.Watermark, TrustBar: s.TrustBar,
		Body: s.Body, Bullets: s.Bullets, Callout: callout,
		Cards: cards, Table: s.Table, Chart: chart,
		Pillars: pillars, PillarStyle: s.PillarStyle,
		Ledger: ledger, Receipt: receipt, Tiers: tiers,
		ImagePath: s.ImagePath, Notes: s.Notes, Footer: s.Footer,
	}
}

func runPPTWrite(ctx context.Context, env *tool.Env, a *pptWriteArgs) (*tool.Result, error) {
	r := tool.New()
	switch a.Op {
	case "create":
		var slides []pptx.SlideContent
		for _, s := range a.DeckSlides {
			slides = append(slides, toSlideContent(s))
		}
		if len(slides) == 0 && (a.Title != "" || a.Body != "" || len(a.Bullets) > 0 || len(a.Table) > 0 || a.Notes != "") {
			slides = append(slides, pptx.SlideContent{
				Title: a.Title, Body: a.Body, Bullets: a.Bullets, Table: a.Table, Notes: a.Notes,
			})
		}
		bk, err := brand.Resolve(a.BrandPath, a.Theme)
		if err != nil {
			return nil, err
		}
		if err := env.Store.CreatePresentationWithBrand(ctx, a.Path, slides, bk, a.Overwrite); err != nil {
			return nil, err
		}
		n := len(slides)
		if n == 0 {
			n = 1
		}
		r.Linef("Created `%s` with %d slide(s) (%s brand, 6-layout Slide Master).", a.Path, n, bk.Name)
		return r, nil

	case "replace_text":
		var matches []pptx.ReplaceMatch
		var err error
		if a.Preview {
			matches, err = pptx.ReplaceText(a.Path, a.Slides, a.Query, a.Replacement, a.Regex, true)
		} else {
			err = env.Store.EditPresentation(ctx, a.Path, func() error {
				var e error
				matches, e = pptx.ReplaceText(a.Path, a.Slides, a.Query, a.Replacement, a.Regex, false)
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
				rows = append(rows, []string{fmt.Sprint(m.Slide), m.Where, m.Before, m.After})
			}
			r.Table([]string{"Slide", "Where", "Before", "After"}, rows)
		}
		return r, nil

	case "set_table":
		var changed int
		err := env.Store.EditPresentation(ctx, a.Path, func() error {
			var e error
			changed, e = pptx.SetTable(a.Path, a.Slide, a.TableIndex, a.TableName, a.StartRow, a.StartCol, a.Values)
			return e
		})
		if err != nil {
			return nil, err
		}
		r.Linef("Updated %d table cell(s) on slide %d of `%s`.", changed, a.Slide, a.Path)
		return r, nil

	case "set_notes":
		err := env.Store.EditPresentation(ctx, a.Path, func() error {
			return pptx.SetNotes(a.Path, a.Slide, a.Notes)
		})
		if err != nil {
			return nil, err
		}
		r.Linef("Updated speaker notes on slide %d of `%s`.", a.Slide, a.Path)
		return r, nil

	case "add_slide":
		var num int
		err := env.Store.EditPresentation(ctx, a.Path, func() error {
			var e error
			num, e = pptx.AddSlide(a.Path, pptx.SlideContent{
				Title: a.Title, Body: a.Body, Bullets: a.Bullets, Table: a.Table, Notes: a.Notes,
			})
			return e
		})
		if err != nil {
			return nil, err
		}
		r.Linef("Added slide %d to `%s`.", num, a.Path)
		return r, nil

	case "delete_slide":
		var removed int
		err := env.Store.EditPresentation(ctx, a.Path, func() error {
			var e error
			removed, e = pptx.DeleteSlides(a.Path, a.Slides)
			return e
		})
		if err != nil {
			return nil, err
		}
		r.Linef("Deleted %d slide(s) from `%s`.", removed, a.Path)
		return r, nil
	}
	return nil, fmt.Errorf("unsupported op %q", a.Op)
}
