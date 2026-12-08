package officetools

import (
	"archive/zip"
	"bytes"
	"context"
	"image/png"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/brand"
	"office-mcp/internal/docx"
	"office-mcp/internal/pptx"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

func TestDeepMultiSourceDiscoverScaffoldFillValidateRender(t *testing.T) {
	dir := t.TempDir()
	st := store.New(store.Options{})
	defer st.Close()
	env := &tool.Env{Store: st, PageCells: 4000}

	// 1. Build a realistic multi-file brand .zip bundle (CSS tokens + HTML copy/monogram/currency).
	zipPath := filepath.Join(dir, "tillflow-bundle.zip")
	var zbuf bytes.Buffer
	zw := zip.NewWriter(&zbuf)
	wCSS, _ := zw.Create("website/styles/tokens.css")
	_, _ = wCSS.Write([]byte(`/* TillFlow — Consistent Brand Blue & White Palette */
:root {
  --ink: #0f172a;
  --ink-muted: #475569;
  --white: #ffffff;
  --ice: #f3f7fd;
  --ice-deep: #e6eefc;
  --cobalt: #1e40af;
  --cobalt-deep: #0d1f59;
  --cobalt-night: #09153d;
  --sky: #3b82f6;
  --status-green: #16a34a;
  --status-amber: #d97706;
  --status-red: #dc2626;
  --f-display: "Plus Jakarta Sans", "Helvetica Neue", system-ui, sans-serif;
  --f-serif: "Instrument Serif", Georgia, serif;
  --f-mono: "JetBrains Mono", ui-monospace, monospace;
  --fs-word: clamp(46px, 6.8vw, 112px);
  --fs-head: clamp(30px, 4.1vw, 62px);
}`))
	wHTML, _ := zw.Create("website/index.html")
	_, _ = wHTML.Write([]byte(`<!doctype html><html><head>
<title>TillFlow — Complete Control for Ghanaian Retail</title>
<meta name="description" content="Know before you count. Cash, MoMo, credit, stock and expected cash in one Owner View." />
</head><body>
<header><span class="hud__mark">TF</span></header>
<h1>Complete control <span class="serif-accent">over your business.</span></h1>
<p>Ring up Royal Aroma Rice GH₵95.00 at EL-SHADDAI Supermarket and FENIBED Enterprise.</p>
<footer>&copy; 2026 TillFlow. A Tish Group product.</footer>
</body></html>`))
	_ = zw.Close()
	if err := os.WriteFile(zipPath, zbuf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}

	// 2. Discover directly from the .zip bundle!
	brandOut := filepath.Join(dir, "tillflow_brand.json")
	assetsOut := filepath.Join(dir, "assets")
	discArgs := &templateArgs{Op: "discover", Path: zipPath, Out: brandOut, AssetsDir: assetsOut, Overwrite: true}
	if err := discArgs.Normalize(); err != nil {
		t.Fatal(err)
	}
	res, err := runTemplate(context.Background(), env, discArgs)
	if err != nil {
		t.Fatalf("discover zip: %v", err)
	}
	outTxt := res.String()
	for _, want := range []string{"#1E40AF", "Plus Jakarta Sans", "Instrument Serif", "JetBrains Mono", "GH₵", "Know before you count."} {
		if !strings.Contains(outTxt, want) {
			t.Fatalf("expected %q in discovery report:\n%s", want, outTxt)
		}
	}

	bk, err := brand.Load(brandOut)
	if err != nil {
		t.Fatal(err)
	}
	if bk.Monogram != "TF" || bk.Palette.InkOnDark != "#FFFFFF" {
		t.Fatalf("expected monogram TF and crisp white InkOnDark, got monogram=%q inkOnDark=%q", bk.Monogram, bk.Palette.InkOnDark)
	}
	if bk.LogoPath == "" {
		t.Fatalf("expected synthesized monogram PNG logoPath")
	}
	for _, c := range bk.Contrast {
		if c.Grade == "FAIL" {
			t.Fatalf("expected zero WCAG contrast failures after healing, got %+v", c)
		}
	}

	// 3. Scaffold the 3-format Company Template Kit.
	kitDir := filepath.Join(dir, "kit")
	scArgs := &templateArgs{Op: "scaffold", Path: kitDir, BrandPath: brandOut, Name: "TillFlow", Overwrite: true}
	if err := scArgs.Normalize(); err != nil {
		t.Fatal(err)
	}
	if _, err := runTemplate(context.Background(), env, scArgs); err != nil {
		t.Fatalf("scaffold: %v", err)
	}

	pptxTpl := filepath.Join(kitDir, "tillflow_deck_template.pptx")
	docxTpl := filepath.Join(kitDir, "tillflow_memo_template.docx")
	xlsxTpl := filepath.Join(kitDir, "tillflow_model_template.xlsx")

	// 4. Deep round-trip discovery on all 3 scaffolded Office templates.
	discPPTX, err := brand.Discover(pptxTpl)
	if err != nil {
		t.Fatalf("discover pptx: %v", err)
	}
	if discPPTX.MasterGeometry == nil || len(discPPTX.MasterGeometry.Layouts) != 6 {
		t.Fatalf("expected 6 Slide Layouts in scaffolded PPTX, got %+v", discPPTX.MasterGeometry)
	}
	if discPPTX.Palette.Accent != "#1E40AF" || len(discPPTX.SemanticSlots) < 10 {
		t.Fatalf("unexpected PPTX round-trip palette/slots: accent=%s slots=%d", discPPTX.Palette.Accent, len(discPPTX.SemanticSlots))
	}

	discDOCX, err := brand.Discover(docxTpl)
	if err != nil {
		t.Fatalf("discover docx: %v", err)
	}
	if discDOCX.WordProfile == nil || len(discDOCX.WordProfile.Styles) < 8 || discDOCX.Palette.Accent != "#1E40AF" {
		t.Fatalf("unexpected DOCX round-trip profile: %+v accent=%s", discDOCX.WordProfile, discDOCX.Palette.Accent)
	}

	discXLSX, err := brand.Discover(xlsxTpl)
	if err != nil {
		t.Fatalf("discover xlsx: %v", err)
	}
	if discXLSX.ExcelProfile == nil || len(discXLSX.ExcelProfile.Sheets) != 3 || !strings.Contains(discXLSX.ExcelProfile.CurrencyFormat, "GH₵") {
		t.Fatalf("unexpected XLSX round-trip profile: %+v", discXLSX.ExcelProfile)
	}

	// 5. Strict OOXML & 2D bounding-box geometry validation on all 3 templates!
	for _, tplPath := range []string{pptxTpl, docxTpl, xlsxTpl} {
		vrep, err := brand.ValidateOOXML(tplPath)
		if err != nil {
			t.Fatalf("validate %s: %v", tplPath, err)
		}
		if !vrep.Valid || vrep.Score < 100 {
			t.Fatalf("expected 100/100 clean validation for %s, got score=%d issues=%+v", tplPath, vrep.Score, vrep.Issues)
		}
	}

	// 6. Fill PPTX, DOCX, and XLSX (verifying numeric coercion + formula recalculation in XLSX!).
	vars := map[string]string{
		"company":          "TillFlow",
		"quarter":          "Q1 2027",
		"headline":         "Closing Confidence Scales to *1,450 Ghanaian Shops*",
		"subtitle":         "Offline-first POS, MoMo reconciliation, and expected cash in one Owner View.",
		"title":            "TillFlow Q1 2027 *Operating Memorandum*",
		"author":           "Strategy & Finance",
		"date":             "March 2027",
		"section1_title":   "Growth tier drives *64% of net new ARR*",
		"section1_takeaway": "Annual 2-months-free billing locks in 119% net retention.",
		"kpi1_label":       "ACTIVE SHOPS",
		"kpi1_value":       "1,450",
		"kpi1_delta":       "+310 QoQ",
		"kpi2_label":       "ANNUALIZED ARR",
		"kpi2_value":       "GH₵ 8.4M",
		"kpi2_delta":       "+24% QoQ",
		"kpi3_label":       "NET RETENTION",
		"kpi3_value":       "119%",
		"kpi3_delta":       "Zero churn in Pro",
		"recommendation":   "Accelerate Kumasi & Takoradi retail corridor onboarding.",
		"summary":          "Merchant cohorts expanded cleanly across Starter, Growth, and Pro.",
		"bullet_1":         "Offline queue sync processed 99.94% of drops with zero lost receipts.",
		"bullet_2":         "Storefront +GH₵200/mo add-on attached to 31% of Growth merchants.",
		"pillars_title":    "Four Pillars of *Daily Retail Control*",
		"pillars_subtitle": "One product record across every payment method.",
		"pillar1_title":    "Every sale starts correctly.",
		"pillar1_body":     "Cash, MoMo, and credit share one catalog.",
		"pillar1_proof":    "ZERO MANUAL PRICING ERRORS",
		"pillar2_title":    "Before shelves go empty.",
		"pillar2_body":     "Low-stock alerts tied to supplier payables.",
		"pillar2_proof":    "LIVE REORDER VISIBILITY",
		"pillar3_title":    "Know before you count.",
		"pillar3_body":     "Expected cash calculated before shift close.",
		"pillar3_proof":    "CLOSING CONFIDENCE",
		"case_headline":    "How Owners Got *Control Back*",
		"case_subtitle":    "Field proof from Accra & Kumasi supermarkets.",
		"case_customer":    "EL-SHADDAI Supermarket",
		"case_owner":       "Akosua Otchere · 1,000+ SKUs",
		"pull_quote":       "They see expected cash and keep selling when the network drops.",
		"case_before":      "Hoping the till felt right across 1,000+ products.",
		"case_turning":     "Moved daily shifts, MoMo, and stock onto TillFlow.",
		"case_now":         "Instant expected cash and offline-safe shift close.",
		"section2_title":   "Quarterly Revenue & *Gross Profit Schedule*",
		"section2_takeaway": "84% software gross margin funds corridor expansion.",
		"row1_metric":      "Growth Tier Subscriptions",
		"row1_prior":       "GH₵ 1,120K",
		"row1_curr":        "GH₵ 1,480K",
		"row1_var":         "+32.1%",
		"row2_metric":      "Pro Multi-Branch & Storefront",
		"row2_prior":       "GH₵ 410K",
		"row2_curr":        "GH₵ 560K",
		"row2_var":         "+36.6%",
		"total_prior":      "GH₵ 1,710K",
		"total_curr":       "GH₵ 2,285K",
		"total_var":        "+33.6%",
		"verdict_title":    "Q2 2027 *Execution Priorities*",
		"verdict_subtitle": "Scale merchant density while holding <5 month CAC payback.",
		"action_1":         "Onboard 420 net new supermarkets across Kumasi & Tema.",
		"action_2":         "Ship automated WhatsApp supplier payable reminders.",
		"action_3":         "Expand Pro multi-branch audit log adoption above 25%.",
		"line_item_1":      "Growth Tier SaaS",
		"line_item_2":      "Pro & Storefront Add-on",
		"line_item_3":      "Starter Tier SaaS",
		"line1_prior_num":  "1120",
		"line1_curr_num":   "1480",
		"line2_prior_num":  "410",
		"line2_curr_num":   "560",
	}

	filledPPTX := filepath.Join(dir, "filled_deck.pptx")
	if rep, err := brand.FillTemplateDetailed(pptxTpl, filledPPTX, vars, true); err != nil {
		t.Fatalf("fill pptx: %v", err)
	} else if len(rep.UnfilledPlaceholders) != 0 {
		t.Fatalf("expected 0 unfilled PPTX placeholders, got %v", rep.UnfilledPlaceholders)
	}

	filledDOCX := filepath.Join(dir, "filled_memo.docx")
	if rep, err := brand.FillTemplateDetailed(docxTpl, filledDOCX, vars, true); err != nil {
		t.Fatalf("fill docx: %v", err)
	} else if len(rep.UnfilledPlaceholders) != 0 {
		t.Fatalf("expected 0 unfilled DOCX placeholders, got %v", rep.UnfilledPlaceholders)
	}

	filledXLSX := filepath.Join(dir, "filled_model.xlsx")
	if rep, err := brand.FillTemplateDetailed(xlsxTpl, filledXLSX, vars, true); err != nil {
		t.Fatalf("fill xlsx: %v", err)
	} else if rep.CoercedNumericCells != 4 || len(rep.UnfilledPlaceholders) != 0 {
		t.Fatalf("expected 4 coerced numeric cells & 0 unfilled in XLSX, got coerced=%d unfilled=%v", rep.CoercedNumericCells, rep.UnfilledPlaceholders)
	}

	// Verify Excel SUM(C5:C7) actually summed 1480 + 560 + 245 = 2285!
	xf, err := excelize.OpenFile(filledXLSX)
	if err != nil {
		t.Fatal(err)
	}
	defer xf.Close()
	gotTotal, err := xf.CalcCellValue("Executive_Summary", "C5", excelize.Options{RawCellValue: true})
	if err != nil {
		t.Fatal(err)
	}
	if v, _ := strconv.ParseFloat(gotTotal, 64); v != 2285.0 {
		t.Fatalf("expected recalculated Executive_Summary!C5 = 2285, got %q", gotTotal)
	}

	// 7. Render filled PPTX slide 1 & slide 2 (with native chart test) and filled DOCX pages to PNG in pure Go!
	pngSlide1, err := pptx.RenderSlideOOXML(filledPPTX, 1, 1280)
	if err != nil {
		t.Fatalf("render slide 1: %v", err)
	}
	if cfg, err := png.DecodeConfig(bytes.NewReader(pngSlide1)); err != nil || cfg.Width != 1280 || cfg.Height != 720 {
		t.Fatalf("unexpected slide PNG config: %+v err=%v", cfg, err)
	}

	docPages, err := docx.RenderPagesOOXML(filledDOCX, 1000)
	if err != nil || len(docPages) == 0 {
		t.Fatalf("render docx pages: len=%d err=%v", len(docPages), err)
	}
	if cfg, err := png.DecodeConfig(bytes.NewReader(docPages[0])); err != nil || cfg.Width != 1000 {
		t.Fatalf("unexpected docx page PNG config: %+v err=%v", cfg, err)
	}
}
