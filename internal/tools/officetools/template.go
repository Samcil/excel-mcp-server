package officetools

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"strings"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/brand"
	"office-mcp/internal/docx"
	"office-mcp/internal/paths"
	"office-mcp/internal/pptx"
	"office-mcp/internal/tool"
)

type templateArgs struct {
	Path        string            `json:"path" jsonschema:"Primary file (.pptx, .potx, .docx, .dotx, .xlsx, .xltx, .css, .html, .zip) or directory for discover/validate, template file for fill, output brand.json path for create_brand, or output directory for scaffold"`
	Paths       []string          `json:"paths,omitempty" jsonschema:"For discover: optional additional company files, directories, or .zip bundles to fuse into one multi-source BrandKit"`
	Op          string            `json:"op" jsonschema:"discover: deep multi-file company brand & template DNA audit; create_brand: author a reusable brand.json; fill: clone a .pptx/.potx/.docx/.dotx/.xlsx/.xltx template and fill {{placeholders}} (with numeric formula recalculation in Excel); scaffold: generate an art-directed 3-format company template kit (.xlsx, .pptx, .docx + brand.json & monogram assets); validate: strict OOXML structural, relationship, formula & 2D overlap/clipping check,enum=discover,enum=create_brand,enum=fill,enum=scaffold,enum=validate"`
	Out         string            `json:"out,omitempty" jsonschema:"For discover: optional path to save the extracted brand.json; for fill: required output file path (.pptx, .docx, or .xlsx)"`
	AssetsDir   string            `json:"assetsDir,omitempty" jsonschema:"For discover: optional directory to export extracted or synthesized PNG brand marks/logos"`
	Overwrite   bool              `json:"overwrite,omitempty" jsonschema:"Overwrite existing output file(s) (default: false)"`
	Theme       string            `json:"theme,omitempty" jsonschema:"For create_brand or scaffold: curated brand preset (editorial, cobalt, tillflow, wallstreet, minimal, obsidian),enum=editorial,enum=cobalt,enum=tillflow,enum=wallstreet,enum=minimal,enum=obsidian"`
	BrandPath   string            `json:"brandPath,omitempty" jsonschema:"For scaffold: path to a brand.json kit or existing company .css/.html/.zip/directory/.pptx/.docx/.xlsx source"`
	Name        string            `json:"name,omitempty" jsonschema:"For discover, create_brand, or scaffold: company or kit name override"`
	Monogram    string            `json:"monogram,omitempty" jsonschema:"For create_brand or scaffold: 1-3 character brand monogram badge (e.g. TF)"`
	LogoPath    string            `json:"logoPath,omitempty" jsonschema:"For create_brand or scaffold: optional PNG logo path to embed on masters and mastheads"`
	Accent      string            `json:"accent,omitempty" jsonschema:"For create_brand: primary signal accent hex color (e.g. #1E40AF)"`
	AccentDeep  string            `json:"accentDeep,omitempty" jsonschema:"For create_brand: deep header/rule hex color (e.g. #0D1F59)"`
	Ground      string            `json:"ground,omitempty" jsonschema:"For create_brand: main light surface hex color (e.g. #FFFFFF or #FAF8F4)"`
	Surface     string            `json:"surface,omitempty" jsonschema:"For create_brand: subtle tint surface hex color (e.g. #F3F7FD)"`
	DarkGround  string            `json:"darkGround,omitempty" jsonschema:"For create_brand: dark cover/closing room hex color (e.g. #09153D)"`
	DisplayFont string            `json:"displayFont,omitempty" jsonschema:"For create_brand: grotesque display font family (e.g. Plus Jakarta Sans)"`
	BodyFont    string            `json:"bodyFont,omitempty" jsonschema:"For create_brand: body/table font family"`
	SerifFont   string            `json:"serifFont,omitempty" jsonschema:"For create_brand: expressive italic serif font family (e.g. Instrument Serif or Georgia Pro)"`
	MonoFont    string            `json:"monoFont,omitempty" jsonschema:"For create_brand: monospace font family (e.g. JetBrains Mono or Consolas)"`
	Footer      string            `json:"footer,omitempty" jsonschema:"For discover, create_brand, or scaffold: default document/slide footer text"`
	Vars        map[string]string `json:"vars,omitempty" jsonschema:"For fill: map of placeholder keys to values (e.g. {\"company\": \"TillFlow\", \"quarter\": \"Q1 2027\"})"`
}

var templateOps = []string{"discover", "create_brand", "fill", "scaffold", "validate"}

func (a *templateArgs) Normalize() error {
	if err := tool.OneOf("op", a.Op, templateOps...); err != nil {
		return err
	}
	if a.Op == "" {
		return fmt.Errorf("op is required (%s)", strings.Join(templateOps, ", "))
	}
	if a.Theme != "" {
		if err := tool.OneOf("theme", a.Theme, "editorial", "cobalt", "tillflow", "wallstreet", "minimal", "obsidian"); err != nil {
			return err
		}
	}
	switch a.Op {
	case "discover":
		if strings.TrimSpace(a.Path) == "" {
			return fmt.Errorf("op=discover needs path")
		}
		a.Path = filepath.Clean(a.Path)
		if _, err := os.Stat(a.Path); err != nil {
			return fmt.Errorf("no file or directory at %s", a.Path)
		}
		for i, p := range a.Paths {
			a.Paths[i] = filepath.Clean(p)
		}
		if a.Out != "" {
			out, err := paths.ResolveOutput(a.Out, ".json")
			if err != nil {
				return err
			}
			a.Out = out
		}
	case "create_brand":
		p, err := paths.ResolveOutput(a.Path, ".json")
		if err != nil {
			return err
		}
		a.Path = p
	case "fill":
		p, err := paths.Resolve(a.Path, ".pptx", ".pptm", ".potx", ".ppsx", ".docx", ".dotx", ".xlsx", ".xlsm", ".xltx")
		if err != nil {
			return err
		}
		a.Path = p
		if strings.TrimSpace(a.Out) == "" {
			return fmt.Errorf("op=fill needs out (output file path)")
		}
		ext := strings.ToLower(filepath.Ext(a.Path))
		outExt := ext
		switch ext {
		case ".potx":
			outExt = ".pptx"
		case ".dotx":
			outExt = ".docx"
		case ".xltx":
			outExt = ".xlsx"
		}
		out, err := paths.ResolveOutput(a.Out, outExt)
		if err != nil {
			return err
		}
		a.Out = out
		if len(a.Vars) == 0 {
			return fmt.Errorf("op=fill needs vars (map of placeholder keys to values)")
		}
	case "scaffold":
		if strings.TrimSpace(a.Path) == "" {
			return fmt.Errorf("op=scaffold needs path (output directory)")
		}
		a.Path = filepath.Clean(a.Path)
	case "validate":
		p, err := paths.Resolve(a.Path, ".pptx", ".pptm", ".potx", ".ppsx", ".docx", ".dotx", ".xlsx", ".xlsm", ".xltx")
		if err != nil {
			return err
		}
		a.Path = p
	}
	return nil
}

var templateSpec = tool.Spec[templateArgs]{
	Name:   "office_template",
	Title:  "Discover, create, scaffold, fill, or validate company templates and BrandKits",
	Effect: tool.Destroys,
	Description: `Deep multi-file company brand & template DNA discovery, reusable template kit scaffolding, split-run & formula-aware template filling, and strict OOXML structural/geometric validation across Excel, PowerPoint, Word, CSS, HTML, directories, and .zip brand packages.

op=discover audits one or more company assets (.pptx/.potx/.docx/.dotx/.xlsx/.xltx/.css/.html, a folder, or a .zip bundle), fusing palette tokens, WCAG contrast grades, 3-font editorial grammar + host font fallbacks, Slide Master geometry & placeholder slot coordinates, Word paragraph/table style scales, Excel custom formats, brand monograms/logos, semantic {{placeholder}} slots, and brand voice/currency cues.
op=create_brand authors a portable brand.json from a preset plus custom hex/font/logo overrides.
op=fill clones any .pptx/.potx/.docx/.dotx/.xlsx/.xltx template to out, fills {{placeholders}} across split XML runs, coerces numeric Excel slots into real numbers + recalculates formula caches, and reports any remaining unfilled placeholders.
op=scaffold generates an art-directed 3-format company template kit (<slug>_brand.json, <slug>_model_template.xlsx, <slug>_deck_template.pptx, <slug>_memo_template.docx + monogram PNG badges).
op=validate verifies strict XML well-formedness, OPC relationships, Excel formula health, and PPTX 2D bounding-box zero-overlap & zero-clipping.`,
	Run: runTemplate,
}

func runTemplate(ctx context.Context, env *tool.Env, a *templateArgs) (*tool.Result, error) {
	r := tool.New()
	switch a.Op {
	case "discover":
		allPaths := append([]string{a.Path}, a.Paths...)
		assetsDir := a.AssetsDir
		if assetsDir == "" && a.Out != "" {
			assetsDir = filepath.Join(filepath.Dir(a.Out), "assets")
		}
		bk, err := brand.DiscoverWithOptions(allPaths, brand.DiscoverOptions{AssetOutDir: assetsDir})
		if err != nil {
			return nil, err
		}
		if a.Name != "" {
			bk.Name = a.Name
		}
		if a.Monogram != "" {
			bk.Monogram = a.Monogram
		}
		if a.Footer != "" {
			bk.Footer = a.Footer
		}
		bk.Normalize()
		if a.Out != "" {
			if !a.Overwrite {
				if _, err := os.Stat(a.Out); err == nil {
					return nil, fmt.Errorf("%s already exists; pass overwrite=true to replace it", a.Out)
				}
			}
			if err := brand.Save(a.Out, bk); err != nil {
				return nil, err
			}
		}

		r.Heading(2, "Discovered Brand & Template DNA: %s (Confidence: %.0f%%)", bk.Name, bk.Confidence*100)
		r.Linef("Sources (%d): `%s`", len(allPaths), strings.Join(allPaths, "`, `"))
		if a.Out != "" {
			r.Linef("Saved BrandKit: `%s`", a.Out)
		}
		r.Table([]string{"Dimension", "Discovered Specification"}, [][]string{
			{"Monogram / Primary Logo", fmt.Sprintf("%s  (%s)", bk.Monogram, bk.LogoPath)},
			{"Light Surfaces (Ground / Surface / Alt)", fmt.Sprintf("%s / %s / %s", bk.Palette.Ground, bk.Palette.Surface, bk.Palette.SurfaceAlt)},
			{"Dark Room Ground & Inks", fmt.Sprintf("Bg %s · Ink %s · Muted %s", bk.Palette.DarkGround, bk.Palette.InkOnDark, bk.Palette.MutedOnDark)},
			{"Light Room Inks & Hairline Rule", fmt.Sprintf("Ink %s · Muted %s · Rule %s", bk.Palette.Ink, bk.Palette.InkMuted, bk.Palette.Rule)},
			{"Signal Accent (Primary / Deep / Soft)", fmt.Sprintf("%s / %s / %s", bk.Palette.Accent, bk.Palette.AccentDeep, bk.Palette.AccentSoft)},
			{"Semantic Modeling Colors", fmt.Sprintf("Input %s · Cross %s · Warn %s · Err %s", bk.Palette.InputBlue, bk.Palette.CrossGreen, bk.Palette.WarnAmber, bk.Palette.ErrRed)},
			{"3-Font Editorial Grammar", fmt.Sprintf("Display: %s · Body: %s · Serif: %s · Mono: %s", bk.Fonts.Display, bk.Fonts.Body, bk.Fonts.Serif, bk.Fonts.Mono)},
			{"OS-Resolved Host Fallback Fonts", fmt.Sprintf("Display: %s · Body: %s · Serif: %s · Mono: %s", bk.ResolvedFonts["display"], bk.ResolvedFonts["body"], bk.ResolvedFonts["serif"], bk.ResolvedFonts["mono"])},
		})

		if len(bk.Contrast) > 0 {
			var cSummary []string
			for _, c := range bk.Contrast {
				cSummary = append(cSummary, fmt.Sprintf("%s: %.1f:1 (%s)", c.Pair, c.Ratio, c.Grade))
			}
			r.Linef("**WCAG 2.1 Contrast Audit:** %s", strings.Join(cSummary, " · "))
		}
		if bk.Voice != nil && (bk.Voice.Tagline != "" || bk.Voice.CurrencySymbol != "" || len(bk.Voice.KeyEntities) > 0) {
			r.Linef("**Brand Voice & Domain:** Tagline=%q · Currency=`%s` · Domain=%q · Entities=%s",
				bk.Voice.Tagline, bk.Voice.CurrencySymbol, bk.Voice.PrimaryDomain, strings.Join(bk.Voice.KeyEntities, ", "))
		}
		if bk.MasterGeometry != nil {
			mg := bk.MasterGeometry
			r.Linef("**PPTX Master Geometry:** %.0f×%.0f pt (%s), %d master(s), %d layout(s), %d slide(s)",
				mg.WidthPt, mg.HeightPt, mg.AspectRatio, mg.MasterCount, len(mg.Layouts), mg.SlideCount)
			for _, lp := range mg.Layouts {
				r.Linef("  - Layout `%s` (type=%s, bg=%s): %d slot(s)", lp.Name, lp.Type, lp.BackgroundHex, len(lp.Slots))
			}
		}
		if bk.WordProfile != nil {
			wp := bk.WordProfile
			r.Linef("**DOCX Profile:** %.0f×%.0f pt (%s), %d named style(s), tableBorder=%s, headers=%d, footers=%d",
				wp.PageWidthPt, wp.PageHeightPt, wp.Orientation, len(wp.Styles), wp.TableBorderGrammar, wp.HeaderCount, wp.FooterCount)
		}
		if bk.ExcelProfile != nil {
			xp := bk.ExcelProfile
			r.Linef("**XLSX Profile:** sheets=[%s], currencyFmt=`%s`, pctFmt=`%s`, gridlinesHidden=%v",
				strings.Join(xp.Sheets, ", "), xp.CurrencyFormat, xp.PercentFormat, xp.GridlinesHidden)
		}
		if len(bk.Placeholders) > 0 {
			r.Linef("**Fillable Semantic Slots (%d unique):** %s", len(bk.Placeholders), strings.Join(bk.Placeholders, ", "))
		}
		if len(bk.ExtractedLogos) > 0 {
			r.Linef("**Discovered / Synthesized Logos (%d):** %d asset(s) cataloged", len(bk.ExtractedLogos), len(bk.ExtractedLogos))
		}
		for _, n := range bk.Notes {
			r.Linef("- %s", n)
		}
		return r, nil

	case "create_brand":
		if !a.Overwrite {
			if _, err := os.Stat(a.Path); err == nil {
				return nil, fmt.Errorf("%s already exists; pass overwrite=true to replace it", a.Path)
			}
		}
		bk := brand.Preset(a.Theme)
		if a.Name != "" {
			bk.Name = a.Name
		}
		if a.Monogram != "" {
			bk.Monogram = a.Monogram
		}
		if a.LogoPath != "" {
			bk.LogoPath = a.LogoPath
		}
		if a.Footer != "" {
			bk.Footer = a.Footer
		}
		if a.Accent != "" {
			bk.Palette.Accent = a.Accent
			bk.Palette.InputBlue = a.Accent
		}
		if a.AccentDeep != "" {
			bk.Palette.AccentDeep = a.AccentDeep
		}
		if a.Ground != "" {
			bk.Palette.Ground = a.Ground
		}
		if a.Surface != "" {
			bk.Palette.Surface = a.Surface
		}
		if a.DarkGround != "" {
			bk.Palette.DarkGround = a.DarkGround
		}
		if a.DisplayFont != "" {
			bk.Fonts.Display = a.DisplayFont
		}
		if a.BodyFont != "" {
			bk.Fonts.Body = a.BodyFont
		}
		if a.SerifFont != "" {
			bk.Fonts.Serif = a.SerifFont
		}
		if a.MonoFont != "" {
			bk.Fonts.Mono = a.MonoFont
		}
		if err := brand.Save(a.Path, bk); err != nil {
			return nil, err
		}
		r.Linef("Created BrandKit **%s** (`%s`) at `%s` (Accent `%s`, Display `%s`, Serif `%s`, Mono `%s`).",
			bk.Name, bk.Monogram, a.Path, bk.Palette.Accent, bk.Fonts.Display, bk.Fonts.Serif, bk.Fonts.Mono)
		return r, nil

	case "fill":
		rep, err := brand.FillTemplateDetailed(a.Path, a.Out, a.Vars, a.Overwrite)
		if err != nil {
			return nil, err
		}
		env.Store.Evict(a.Out)
		r.Linef("Filled **%d** placeholder occurrence(s) across **%d** matched key(s) from `%s` into `%s`.",
			rep.ReplacedCount, len(rep.MatchedKeys), a.Path, a.Out)
		if rep.CoercedNumericCells > 0 {
			r.Linef("- Coerced **%d** numeric Excel cell(s) to native numbers and recalculated workbook formula caches.", rep.CoercedNumericCells)
		}
		if len(rep.UnfilledPlaceholders) > 0 {
			r.Linef("- Remaining unfilled placeholders (%d): %s", len(rep.UnfilledPlaceholders), strings.Join(rep.UnfilledPlaceholders, ", "))
		} else {
			r.Linef("- **100%% of template placeholders filled** (0 unfilled tokens remaining).")
		}
		return r, nil

	case "scaffold":
		bk, err := brand.Resolve(a.BrandPath, a.Theme)
		if err != nil {
			return nil, err
		}
		if a.Name != "" {
			bk.Name = a.Name
		}
		if a.Monogram != "" {
			bk.Monogram = a.Monogram
		}
		if a.LogoPath != "" {
			bk.LogoPath = a.LogoPath
		}
		if a.Footer != "" {
			bk.Footer = a.Footer
		}
		bk.Normalize()
		if err := os.MkdirAll(a.Path, 0o755); err != nil {
			return nil, err
		}
		slug := slugify(bk.Name)
		assetsDir := filepath.Join(a.Path, "assets")
		_ = os.MkdirAll(assetsDir, 0o755)
		if bk.LogoPath == "" {
			if pngBytes, err := brand.RenderMonogramPNG(bk, 256, false); err == nil {
				lp := filepath.Join(assetsDir, slug+"_monogram_cobalt.png")
				if os.WriteFile(lp, pngBytes, 0o644) == nil {
					bk.LogoPath = lp
				}
			}
		}
		if pngDark, err := brand.RenderMonogramPNG(bk, 256, true); err == nil {
			_ = os.WriteFile(filepath.Join(assetsDir, slug+"_monogram_ondark.png"), pngDark, 0o644)
		}

		brandFile := filepath.Join(a.Path, slug+"_brand.json")
		xlsxFile := filepath.Join(a.Path, slug+"_model_template.xlsx")
		pptxFile := filepath.Join(a.Path, slug+"_deck_template.pptx")
		docxFile := filepath.Join(a.Path, slug+"_memo_template.docx")

		if !a.Overwrite {
			for _, f := range []string{xlsxFile, pptxFile, docxFile} {
				if _, err := os.Stat(f); err == nil {
					return nil, fmt.Errorf("%s already exists; pass overwrite=true to replace template kit", f)
				}
			}
		}

		if err := brand.Save(brandFile, bk); err != nil {
			return nil, err
		}
		if err := scaffoldExcelTemplate(xlsxFile, bk); err != nil {
			return nil, err
		}
		env.Store.Evict(xlsxFile)

		deckSlides := buildScaffoldDeckSlides(bk)
		if err := env.Store.CreatePresentationWithBrand(ctx, pptxFile, deckSlides, bk, true); err != nil {
			return nil, err
		}

		memoBlocks := buildScaffoldMemoBlocks()
		if err := env.Store.CreateDocumentWithBrand(ctx, docxFile, "{{title}}", "{{subtitle}}", "{{company}}  ·  {{quarter}}  ·  Prepared by {{author}}  ·  {{date}}", memoBlocks, bk, true); err != nil {
			return nil, err
		}

		r.Heading(2, "Scaffolded %s Art-Directed Company Template Kit", bk.Name)
		r.Table([]string{"Asset", "Path", "Architecture & Capabilities"}, [][]string{
			{"BrandKit JSON", brandFile, "Palette, WCAG contrast, 3-font grammar + fallbacks, monogram PNGs"},
			{"Excel Model Template", xlsxFile, "3-tab workbook (Executive_Summary, Assumptions, Financial_Schedule) + native chart & numeric {{slots}}"},
			{"PowerPoint Deck Template", pptxFile, "6-layout Slide Master + 6 art-directed slides (Cover, KPI+Split, Pillars, Open Ledger, Variance Table, Closing)"},
			{"Word Memo Template", docxFile, "Dark-brand executive masthead + monogram, KPI strip, 2-col brief, Open Ledger, table & 10 named styles"},
		})
		r.Linef("Fill any template immediately with `office_template op=fill` and verify with `office_template op=validate`.")
		return r, nil

	case "validate":
		rep, err := brand.ValidateOOXML(a.Path)
		if err != nil {
			return nil, err
		}
		status := "PASS (Zero Structural or Geometric Defects)"
		if !rep.Valid {
			status = "FAIL"
		}
		r.Heading(2, "OOXML & Geometry Validation: %s — Score %d/100", status, rep.Score)
		r.Linef("File: `%s` (`%s`) · XML parts checked: **%d** · Relationships verified: **%d** · Slides/Sheets: **%d**",
			rep.Path, rep.Format, rep.XMLPartsChecked, rep.RelationshipsChecked, rep.SlidesOrSheets)
		if len(rep.UnfilledPlaceholders) > 0 {
			r.Linef("Template `{{placeholders}}` present (%d): %s", len(rep.UnfilledPlaceholders), strings.Join(rep.UnfilledPlaceholders, ", "))
		}
		if len(rep.Issues) == 0 {
			r.Linef("All XML schemas, OPC relationship targets, formulas, slide boundaries, and foreground bounding boxes verified clean.")
		} else {
			rows := make([][]string, 0, len(rep.Issues))
			for _, iss := range rep.Issues {
				rows = append(rows, []string{strings.ToUpper(iss.Severity), iss.Category, iss.Location, iss.Detail})
			}
			r.Table([]string{"Severity", "Category", "Location", "Detail"}, rows)
		}
		return r, nil
	}
	return nil, fmt.Errorf("unsupported op %q", a.Op)
}

func buildScaffoldDeckSlides(bk brand.BrandKit) []pptx.SlideContent {
	_ = bk
	return []pptx.SlideContent{
		{
			Layout:   "cover",
			Kicker:   "{{company}}  ·  {{quarter}}  ·  EXECUTIVE BRIEFING",
			Title:    "{{headline}}",
			Subtitle: "{{subtitle}}",
			TrustBar: "PREPARED BY {{author}}  ·  {{date}}  ·  CONFIDENTIAL",
			Notes:    "Template cover slide. Fill placeholders via office_template op=fill.",
		},
		{
			Layout:   "split",
			Kicker:   "01  //  EXECUTIVE SCORECARD",
			Title:    "{{section1_title}}",
			Subtitle: "{{section1_takeaway}}",
			Cards: []pptx.KPICard{
				{Label: "{{kpi1_label}}", Value: "{{kpi1_value}}", Delta: "{{kpi1_delta}}"},
				{Label: "{{kpi2_label}}", Value: "{{kpi2_value}}", Delta: "{{kpi2_delta}}"},
				{Label: "{{kpi3_label}}", Value: "{{kpi3_value}}", Delta: "{{kpi3_delta}}"},
			},
			Callout: &pptx.CalloutSpec{
				Kicker: "QUARTERLY VERDICT",
				Text:   "{{recommendation}}",
			},
			Bullets: []string{
				"{{bullet_1}}",
				"{{bullet_2}}",
			},
			Table: [][]string{
				{"Metric", "Prior", "{{quarter}}", "Delta"},
				{"{{row1_metric}}", "{{row1_prior}}", "{{row1_curr}}", "{{row1_var}}"},
				{"{{row2_metric}}", "{{row2_prior}}", "{{row2_curr}}", "{{row2_var}}"},
				{"Total Revenue", "{{total_prior}}", "{{total_curr}}", "{{total_var}}"},
			},
			Footer: "{{company}}  ·  {{quarter}}",
		},
		{
			Layout:   "pillars",
			Kicker:   "02  //  OPERATING PILLARS",
			Title:    "{{pillars_title}}",
			Subtitle: "{{pillars_subtitle}}",
			Pillars: []pptx.PillarSpec{
				{Num: "01 / PILLAR", Title: "{{pillar1_title}}", Body: "{{pillar1_body}}", Caption: "{{pillar1_proof}}"},
				{Num: "02 / PILLAR", Title: "{{pillar2_title}}", Body: "{{pillar2_body}}", Caption: "{{pillar2_proof}}"},
				{Num: "03 / PILLAR", Title: "{{pillar3_title}}", Body: "{{pillar3_body}}", Caption: "{{pillar3_proof}}"},
			},
			Footer: "{{company}}  ·  {{quarter}}",
		},
		{
			Layout:   "ledger",
			Kicker:   "03  //  CUSTOMER & FIELD PROOF",
			Title:    "{{case_headline}}",
			Subtitle: "{{case_subtitle}}",
			Ledger: &pptx.LedgerSpec{
				Shop:    "{{case_customer}}",
				Owner:   "{{case_owner}}",
				Quote:   "“{{pull_quote}}”",
				Before:  "{{case_before}}",
				Turning: "{{case_turning}}",
				Now:     "{{case_now}}",
			},
			Footer: "{{company}}  ·  {{quarter}}",
		},
		{
			Layout:   "tinted",
			Kicker:   "04  //  FINANCIAL SCHEDULE",
			Title:    "{{section2_title}}",
			Subtitle: "{{section2_takeaway}}",
			Table: [][]string{
				{"Line Item", "Prior Period", "Current ({{quarter}})", "YoY / QoQ Variance"},
				{"{{row1_metric}}", "{{row1_prior}}", "{{row1_curr}}", "{{row1_var}}"},
				{"{{row2_metric}}", "{{row2_prior}}", "{{row2_curr}}", "{{row2_var}}"},
				{"Total Operating Output", "{{total_prior}}", "{{total_curr}}", "{{total_var}}"},
			},
			Footer: "{{company}}  ·  {{quarter}}",
		},
		{
			Layout:   "dark",
			Kicker:   "05  //  DECISION & NEXT STEPS",
			Title:    "{{verdict_title}}",
			Subtitle: "{{verdict_subtitle}}",
			Bullets: []string{
				"{{action_1}}",
				"{{action_2}}",
				"{{action_3}}",
			},
			Footer: "{{company}}  ·  Prepared by {{author}}  ·  {{date}}",
		},
	}
}

func buildScaffoldMemoBlocks() []docx.WriteBlock {
	return []docx.WriteBlock{
		{
			Kind: "kpi_strip",
			Cards: []docx.KPICard{
				{Label: "{{kpi1_label}}", Value: "{{kpi1_value}}", Delta: "{{kpi1_delta}}"},
				{Label: "{{kpi2_label}}", Value: "{{kpi2_value}}", Delta: "{{kpi2_delta}}"},
				{Label: "{{kpi3_label}}", Value: "{{kpi3_value}}", Delta: "{{kpi3_delta}}"},
			},
		},
		{Kind: "kicker", Text: "01 // EXECUTIVE THESIS"},
		{Kind: "heading", Level: 1, Text: "{{section1_title}}"},
		{Kind: "callout", Kicker: "BOARD RECOMMENDATION", Text: "{{recommendation}}"},
		{Kind: "paragraph", Text: "{{summary}}"},
		{
			Kind: "two_col", Kicker: "OPERATIONAL DRIVER", Text: "{{bullet_1}}",
			RightKicker: "COMMERCIAL IMPACT", RightText: "{{bullet_2}}",
		},
		{Kind: "quote", Text: "{{pull_quote}}"},
		{Kind: "kicker", Text: "02 // CUSTOMER PROOF LEDGER"},
		{Kind: "heading", Level: 1, Text: "{{case_headline}}"},
		{
			Kind: "ledger", Title: "{{case_customer}}", Kicker: "{{case_owner}}", Quote: "“{{pull_quote}}”",
			Rows: [][]string{{"{{case_before}}", "{{case_turning}}", "{{case_now}}"}},
		},
		{Kind: "kicker", Text: "03 // FINANCIAL PERFORMANCE & SCHEDULE"},
		{Kind: "heading", Level: 1, Text: "{{section2_title}}"},
		{
			Kind: "table",
			Rows: [][]string{
				{"Metric", "Prior Period", "{{quarter}}", "Variance"},
				{"{{row1_metric}}", "{{row1_prior}}", "{{row1_curr}}", "{{row1_var}}"},
				{"{{row2_metric}}", "{{row2_prior}}", "{{row2_curr}}", "{{row2_var}}"},
				{"Total Operating Output", "{{total_prior}}", "{{total_curr}}", "{{total_var}}"},
			},
		},
		{Kind: "kicker", Text: "04 // NEXT 90-DAY ACTION PLAN"},
		{Kind: "heading", Level: 1, Text: "{{verdict_title}}"},
		{Kind: "bullet", Text: "{{action_1}}"},
		{Kind: "bullet", Text: "{{action_2}}"},
		{Kind: "bullet", Text: "{{action_3}}"},
	}
}

var reNonSlug = regexp.MustCompile(`[^a-z0-9]+`)

func slugify(s string) string {
	s = strings.ToLower(strings.TrimSpace(s))
	s = reNonSlug.ReplaceAllString(s, "_")
	s = strings.Trim(s, "_")
	if s == "" {
		return "company"
	}
	return s
}

func scaffoldExcelTemplate(path string, bk brand.BrandKit) error {
	f := excelize.NewFile()
	defer f.Close()

	execSheet := "Executive_Summary"
	assumSheet := "Assumptions"
	schedSheet := "Financial_Schedule"
	_ = f.SetSheetName("Sheet1", execSheet)
	_, _ = f.NewSheet(assumSheet)
	_, _ = f.NewSheet(schedSheet)

	bodyFont := bk.EffectiveFont("body", true)
	monoFont := bk.EffectiveFont("mono", true)
	curSym := "GH₵"
	if bk.Voice != nil && bk.Voice.CurrencySymbol != "" {
		curSym = bk.Voice.CurrencySymbol
	}
	curFmt := fmt.Sprintf(`"%s"#,##0.0`, curSym)
	pctFmt := "0.0%"

	titleStyle, _ := f.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Family: bodyFont, Bold: true, Size: 14, Color: bk.Palette.Ink},
		Alignment: &excelize.Alignment{Horizontal: "left", Vertical: "center"},
	})
	metaStyle, _ := f.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Family: monoFont, Italic: true, Size: 9, Color: bk.Palette.InkMuted},
		Border:    []excelize.Border{{Type: "bottom", Color: bk.Palette.Accent, Style: 2}},
		Alignment: &excelize.Alignment{Horizontal: "left", Vertical: "center"},
	})
	hdrLeft, _ := f.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Family: bodyFont, Bold: true, Size: 10, Color: bk.Palette.InkOnDark},
		Fill:      excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{bk.Palette.AccentDeep}},
		Border:    []excelize.Border{{Type: "bottom", Color: bk.Palette.Accent, Style: 2}},
		Alignment: &excelize.Alignment{Horizontal: "left", Vertical: "center"},
	})
	hdrRight, _ := f.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Family: bodyFont, Bold: true, Size: 10, Color: bk.Palette.InkOnDark},
		Fill:      excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{bk.Palette.AccentDeep}},
		Border:    []excelize.Border{{Type: "bottom", Color: bk.Palette.Accent, Style: 2}},
		Alignment: &excelize.Alignment{Horizontal: "right", Vertical: "center"},
	})
	lblStyle, _ := f.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Family: bodyFont, Size: 10, Color: bk.Palette.Ink},
		Border:    []excelize.Border{{Type: "bottom", Color: bk.Palette.Rule, Style: 7}},
		Alignment: &excelize.Alignment{Horizontal: "left", Vertical: "center"},
	})
	inputCurStyle, _ := f.NewStyle(&excelize.Style{
		Font:         &excelize.Font{Family: bodyFont, Size: 10, Color: bk.Palette.InputBlue},
		Border:       []excelize.Border{{Type: "bottom", Color: bk.Palette.Rule, Style: 7}},
		Alignment:    &excelize.Alignment{Horizontal: "right", Vertical: "center"},
		CustomNumFmt: &curFmt,
	})
	inputPctStyle, _ := f.NewStyle(&excelize.Style{
		Font:         &excelize.Font{Family: bodyFont, Size: 10, Color: bk.Palette.InputBlue},
		Border:       []excelize.Border{{Type: "bottom", Color: bk.Palette.Rule, Style: 7}},
		Alignment:    &excelize.Alignment{Horizontal: "right", Vertical: "center"},
		CustomNumFmt: &pctFmt,
	})
	crossCurStyle, _ := f.NewStyle(&excelize.Style{
		Font:         &excelize.Font{Family: bodyFont, Size: 10, Color: bk.Palette.CrossGreen},
		Border:       []excelize.Border{{Type: "bottom", Color: bk.Palette.Rule, Style: 7}},
		Alignment:    &excelize.Alignment{Horizontal: "right", Vertical: "center"},
		CustomNumFmt: &curFmt,
	})
	pctFormulaStyle, _ := f.NewStyle(&excelize.Style{
		Font:         &excelize.Font{Family: bodyFont, Size: 10, Color: bk.Palette.Ink},
		Border:       []excelize.Border{{Type: "bottom", Color: bk.Palette.Rule, Style: 7}},
		Alignment:    &excelize.Alignment{Horizontal: "right", Vertical: "center"},
		CustomNumFmt: &pctFmt,
	})
	totalLblStyle, _ := f.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Family: bodyFont, Bold: true, Size: 10, Color: bk.Palette.Ink},
		Fill:      excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{bk.Palette.SurfaceAlt}},
		Border:    []excelize.Border{{Type: "top", Color: bk.Palette.Ink, Style: 1}, {Type: "bottom", Color: bk.Palette.Ink, Style: 6}},
		Alignment: &excelize.Alignment{Horizontal: "left", Vertical: "center"},
	})
	totalNumStyle, _ := f.NewStyle(&excelize.Style{
		Font:         &excelize.Font{Family: bodyFont, Bold: true, Size: 10, Color: bk.Palette.Ink},
		Fill:         excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{bk.Palette.SurfaceAlt}},
		Border:       []excelize.Border{{Type: "top", Color: bk.Palette.Ink, Style: 1}, {Type: "bottom", Color: bk.Palette.Ink, Style: 6}},
		Alignment:    &excelize.Alignment{Horizontal: "right", Vertical: "center"},
		CustomNumFmt: &curFmt,
	})
	totalPctStyle, _ := f.NewStyle(&excelize.Style{
		Font:         &excelize.Font{Family: bodyFont, Bold: true, Italic: true, Size: 10, Color: bk.Palette.Ink},
		Fill:         excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{bk.Palette.SurfaceAlt}},
		Border:       []excelize.Border{{Type: "top", Color: bk.Palette.Ink, Style: 1}, {Type: "bottom", Color: bk.Palette.Ink, Style: 6}},
		Alignment:    &excelize.Alignment{Horizontal: "right", Vertical: "center"},
		CustomNumFmt: &pctFmt,
	})

	// --- Tab 2: Assumptions ---
	_ = f.MergeCell(assumSheet, "A1", "C1")
	_ = f.SetCellValue(assumSheet, "A1", "{{company}} — Operating Drivers ({{quarter}})")
	_ = f.SetCellStyle(assumSheet, "A1", "C1", titleStyle)
	_ = f.MergeCell(assumSheet, "A2", "C2")
	_ = f.SetCellValue(assumSheet, "A2", "Prepared by {{author}} · {{date}} · Blue = Fillable Driver Input")
	_ = f.SetCellStyle(assumSheet, "A2", "C2", metaStyle)
	_ = f.SetCellValue(assumSheet, "A4", "Driver")
	_ = f.SetCellValue(assumSheet, "B4", "Value")
	_ = f.SetCellValue(assumSheet, "C4", "Notes")
	_ = f.SetCellStyle(assumSheet, "A4", "A4", hdrLeft)
	_ = f.SetCellStyle(assumSheet, "B4", "B4", hdrRight)
	_ = f.SetCellStyle(assumSheet, "C4", "C4", hdrLeft)

	_ = f.SetCellValue(assumSheet, "A5", "Gross Margin Target")
	_ = f.SetCellValue(assumSheet, "B5", 0.82)
	_ = f.SetCellValue(assumSheet, "C5", "Core software + payments margin")
	_ = f.SetCellStyle(assumSheet, "A5", "A5", lblStyle)
	_ = f.SetCellStyle(assumSheet, "B5", "B5", inputPctStyle)
	_ = f.SetCellStyle(assumSheet, "C5", "C5", lblStyle)

	_ = f.SetDefinedName(&excelize.DefinedName{Name: "TargetGrossMargin", RefersTo: "Assumptions!$B$5"})

	// --- Tab 3: Financial_Schedule (supports numeric placeholder coercion!) ---
	_ = f.MergeCell(schedSheet, "A1", "D1")
	_ = f.SetCellValue(schedSheet, "A1", "{{company}} — {{quarter}} Revenue Schedule")
	_ = f.SetCellStyle(schedSheet, "A1", "D1", titleStyle)
	_ = f.MergeCell(schedSheet, "A2", "D2")
	_ = f.SetCellValue(schedSheet, "A2", fmt.Sprintf("Figures in %s Thousands · Blue = Fillable Input · Black = Formula", curSym))
	_ = f.SetCellStyle(schedSheet, "A2", "D2", metaStyle)

	for i, h := range []string{"Revenue Stream", "Prior Period", "Current ({{quarter}})", "Growth %"} {
		c, _ := excelize.CoordinatesToCellName(i+1, 4)
		_ = f.SetCellValue(schedSheet, c, h)
		if i == 0 {
			_ = f.SetCellStyle(schedSheet, c, c, hdrLeft)
		} else {
			_ = f.SetCellStyle(schedSheet, c, c, hdrRight)
		}
	}
	streams := []struct {
		lbl        string
		pSlot, cur any
	}{
		{"{{line_item_1}}", "{{line1_prior_num}}", "{{line1_curr_num}}"},
		{"{{line_item_2}}", "{{line2_prior_num}}", "{{line2_curr_num}}"},
		{"{{line_item_3}}", 180.0, 245.0},
	}
	for i, st := range streams {
		r := 5 + i
		_ = f.SetCellValue(schedSheet, fmt.Sprintf("A%d", r), st.lbl)
		_ = f.SetCellValue(schedSheet, fmt.Sprintf("B%d", r), st.pSlot)
		_ = f.SetCellValue(schedSheet, fmt.Sprintf("C%d", r), st.cur)
		_ = f.SetCellFormula(schedSheet, fmt.Sprintf("D%d", r), fmt.Sprintf("IFERROR((C%d-B%d)/B%d,0)", r, r, r))
		_ = f.SetCellStyle(schedSheet, fmt.Sprintf("A%d", r), fmt.Sprintf("A%d", r), lblStyle)
		_ = f.SetCellStyle(schedSheet, fmt.Sprintf("B%d", r), fmt.Sprintf("C%d", r), inputCurStyle)
		_ = f.SetCellStyle(schedSheet, fmt.Sprintf("D%d", r), fmt.Sprintf("D%d", r), pctFormulaStyle)
	}
	_ = f.SetCellValue(schedSheet, "A8", "Total Revenue")
	_ = f.SetCellFormula(schedSheet, "B8", "SUM(B5:B7)")
	_ = f.SetCellFormula(schedSheet, "C8", "SUM(C5:C7)")
	_ = f.SetCellFormula(schedSheet, "D8", "IFERROR((C8-B8)/B8,0)")
	_ = f.SetCellStyle(schedSheet, "A8", "A8", totalLblStyle)
	_ = f.SetCellStyle(schedSheet, "B8", "C8", totalNumStyle)
	_ = f.SetCellStyle(schedSheet, "D8", "D8", totalPctStyle)

	// --- Tab 1: Executive_Summary (cross-sheet linked + native chart) ---
	_ = f.MergeCell(execSheet, "A1", "D1")
	_ = f.SetCellValue(execSheet, "A1", "{{company}} — {{quarter}} Executive Financial Summary")
	_ = f.SetCellStyle(execSheet, "A1", "D1", titleStyle)
	_ = f.MergeCell(execSheet, "A2", "D2")
	_ = f.SetCellValue(execSheet, "A2", "Prepared by {{author}} · {{date}} · Blue = Input · Green = Cross-Sheet · Black = Formula")
	_ = f.SetCellStyle(execSheet, "A2", "D2", metaStyle)

	for i, h := range []string{"Summary Line", "Prior Period", "Current ({{quarter}})", "Change %"} {
		c, _ := excelize.CoordinatesToCellName(i+1, 4)
		_ = f.SetCellValue(execSheet, c, h)
		if i == 0 {
			_ = f.SetCellStyle(execSheet, c, c, hdrLeft)
		} else {
			_ = f.SetCellStyle(execSheet, c, c, hdrRight)
		}
	}
	_ = f.SetCellValue(execSheet, "A5", "Total Revenue")
	_ = f.SetCellFormula(execSheet, "B5", "Financial_Schedule!B8")
	_ = f.SetCellFormula(execSheet, "C5", "Financial_Schedule!C8")
	_ = f.SetCellFormula(execSheet, "D5", "IFERROR((C5-B5)/B5,0)")
	_ = f.SetCellStyle(execSheet, "A5", "A5", lblStyle)
	_ = f.SetCellStyle(execSheet, "B5", "C5", crossCurStyle)
	_ = f.SetCellStyle(execSheet, "D5", "D5", pctFormulaStyle)

	_ = f.SetCellValue(execSheet, "A6", "Gross Profit")
	_ = f.SetCellFormula(execSheet, "B6", "B5*Assumptions!$B$5")
	_ = f.SetCellFormula(execSheet, "C6", "C5*Assumptions!$B$5")
	_ = f.SetCellFormula(execSheet, "D6", "IFERROR((C6-B6)/B6,0)")
	_ = f.SetCellStyle(execSheet, "A6", "A6", totalLblStyle)
	_ = f.SetCellStyle(execSheet, "B6", "C6", totalNumStyle)
	_ = f.SetCellStyle(execSheet, "D6", "D6", totalPctStyle)

	_ = f.AddChart(execSheet, "A8", &excelize.Chart{
		Type: excelize.Col,
		Series: []excelize.ChartSeries{
			{Name: "Executive_Summary!$B$4", Categories: "Executive_Summary!$A$5:$A$6", Values: "Executive_Summary!$B$5:$B$6"},
			{Name: "Executive_Summary!$C$4", Categories: "Executive_Summary!$A$5:$A$6", Values: "Executive_Summary!$C$5:$C$6"},
		},
		Title:     excelize.ChartTitle{Paragraph: []excelize.RichTextRun{{Text: "Executive Revenue & Gross Profit Bridge"}}},
		Dimension: excelize.ChartDimension{Width: 540, Height: 260},
	})

	showGrid := false
	for _, sh := range []string{execSheet, assumSheet, schedSheet} {
		_ = f.SetRowHeight(sh, 1, 28)
		_ = f.SetRowHeight(sh, 2, 19)
		_ = f.SetRowHeight(sh, 4, 25)
		for r := 5; r <= 8; r++ {
			_ = f.SetRowHeight(sh, r, 22)
		}
		_ = f.SetColWidth(sh, "A", "A", 30)
		_ = f.SetColWidth(sh, "B", "D", 19)
		_ = f.SetSheetView(sh, 0, &excelize.ViewOptions{ShowGridLines: &showGrid})
		_ = f.SetPanes(sh, &excelize.Panes{Freeze: true, YSplit: 4, TopLeftCell: "A5", ActivePane: "bottomLeft"})
	}

	return f.SaveAs(path)
}
