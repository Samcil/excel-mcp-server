// Package brand discovers deep visual design DNA (palette, WCAG contrast,
// 3-font editorial grammar with OS fallback resolution, slide master geometry,
// layout placeholder slots, Word paragraph/table style scales, Excel number
// formats, brand monograms/logos, semantic template slots, and voice/domain
// signals) across single files, directories, and .zip brand bundles.
package brand

import (
	"bytes"
	"encoding/json"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"math"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"

	"golang.org/x/image/font"
	"golang.org/x/image/font/gofont/gobold"
	"golang.org/x/image/font/opentype"
	"golang.org/x/image/math/fixed"
)

// Fonts defines the 3-font editorial grammar: a grotesque for display & body,
// an expressive serif (italic) for pull quotes, subtitles & accents, and a
// monospace face for kickers, metadata, cell references & section ornament.
type Fonts struct {
	Display string `json:"display"`
	Body    string `json:"body"`
	Serif   string `json:"serif"`
	Mono    string `json:"mono"`
}

// Palette defines a restrained editorial color system: ground, near-black ink,
// soft tint surface, hairline rule, one primary signal accent (+ deep & soft
// variants), dark room ground, and semantic status colors.
type Palette struct {
	Ground      string `json:"ground"`      // main light surface, e.g. #FFFFFF or #FAF8F4
	Surface     string `json:"surface"`     // subtle tint / zebra / callout fill, e.g. #F3F7FD
	SurfaceAlt  string `json:"surfaceAlt"`  // deeper tint for total rows / secondary surface, e.g. #E6EEFC
	DarkGround  string `json:"darkGround"`  // dark cover / closing room surface, e.g. #09153D
	Ink         string `json:"ink"`         // primary text on light ground, e.g. #0F172A
	InkMuted    string `json:"inkMuted"`    // secondary text / captions / footers, e.g. #475569
	InkOnDark   string `json:"inkOnDark"`   // primary text on dark ground, e.g. #FFFFFF
	MutedOnDark string `json:"mutedOnDark"` // secondary text on dark ground, e.g. #93C5FD or #CBD5E1
	Accent      string `json:"accent"`      // single primary signal accent, e.g. #1E40AF
	AccentDeep  string `json:"accentDeep"`  // deeper shade for headers & heavy rules, e.g. #0D1F59
	AccentSoft  string `json:"accentSoft"`  // light accent text for kickers on dark rooms, e.g. #93C5FD
	Rule        string `json:"rule"`        // hairline divider, e.g. #DCE6F8
	InputBlue   string `json:"inputBlue"`   // Excel hardcoded input color
	CrossGreen  string `json:"crossGreen"`  // Excel cross-sheet link / positive variance color
	WarnAmber   string `json:"warnAmber"`   // warning / seasonal gold / external link color
	ErrRed      string `json:"errRed"`      // error / negative variance color
}

// ContrastCheck records a WCAG 2.1 contrast audit between foreground and background hex colors.
type ContrastCheck struct {
	Pair       string  `json:"pair"`
	Foreground string  `json:"foreground"`
	Background string  `json:"background"`
	Ratio      float64 `json:"ratio"`
	Grade      string  `json:"grade"` // "AAA" (>=7.0), "AA" (>=4.5), "AA-Large" (>=3.0), "FAIL"
}

// TypeRoleProfile describes an extracted typographic style role (from CSS scale, PPTX, or DOCX styles.xml).
type TypeRoleProfile struct {
	Role         string  `json:"role"`
	StyleID      string  `json:"styleId,omitempty"`
	Font         string  `json:"font,omitempty"`
	SizePt       float64 `json:"sizePt,omitempty"`
	ScaleExpr    string  `json:"scaleExpr,omitempty"` // e.g. CSS clamp(...)
	Bold         bool    `json:"bold,omitempty"`
	Italic       bool    `json:"italic,omitempty"`
	ColorHex     string  `json:"colorHex,omitempty"`
	SpaceBefore  float64 `json:"spaceBeforePt,omitempty"`
	SpaceAfter   float64 `json:"spaceAfterPt,omitempty"`
	BottomBorder bool    `json:"bottomBorder,omitempty"`
}

// LayoutSlot describes one placeholder or content slot on a PowerPoint Slide Layout.
type LayoutSlot struct {
	Placeholder  string  `json:"placeholder"` // title, ctrTitle, subTitle, body, pic, chart, tbl, ftr, sldNum
	Idx          string  `json:"idx,omitempty"`
	Name         string  `json:"name,omitempty"`
	SemanticRole string  `json:"semanticRole"` // headline, subtitle, kicker, body_left, body_right, visual, footer, slide_num
	LeftPt       float64 `json:"leftPt"`
	TopPt        float64 `json:"topPt"`
	WidthPt      float64 `json:"widthPt"`
	HeightPt     float64 `json:"heightPt"`
}

// LayoutProfile describes a discovered Slide Layout inside a .pptx/.potx template.
type LayoutProfile struct {
	Name          string       `json:"name"`
	Type          string       `json:"type,omitempty"`
	Part          string       `json:"part,omitempty"`
	BackgroundHex string       `json:"backgroundHex,omitempty"`
	Slots         []LayoutSlot `json:"slots,omitempty"`
}

// SlideGeometryProfile captures master geometry and layouts from a .pptx/.potx template.
type SlideGeometryProfile struct {
	WidthPt     float64         `json:"widthPt"`
	HeightPt    float64         `json:"heightPt"`
	AspectRatio string          `json:"aspectRatio"`
	MasterCount int             `json:"masterCount"`
	SlideCount  int             `json:"slideCount"`
	Layouts     []LayoutProfile `json:"layouts,omitempty"`
}

// WordTemplateProfile captures page geometry, headers/footers, SDT slots, and style hierarchy from .docx/.dotx.
type WordTemplateProfile struct {
	PageWidthPt        float64           `json:"pageWidthPt"`
	PageHeightPt       float64           `json:"pageHeightPt"`
	Orientation        string            `json:"orientation"`
	MarginsPt          map[string]float64 `json:"marginsPt,omitempty"`
	HeaderCount        int               `json:"headerCount"`
	FooterCount        int               `json:"footerCount"`
	TableBorderGrammar string            `json:"tableBorderGrammar,omitempty"`
	ContentControls    []string          `json:"contentControls,omitempty"`
	Styles             []TypeRoleProfile `json:"styles,omitempty"`
}

// ExcelTemplateProfile captures workbook conventions, custom number formats, and grid settings from .xlsx/.xltx.
type ExcelTemplateProfile struct {
	Sheets          []string `json:"sheets,omitempty"`
	CurrencyFormat  string   `json:"currencyFormat,omitempty"`
	PercentFormat   string   `json:"percentFormat,omitempty"`
	MultipleFormat  string   `json:"multipleFormat,omitempty"`
	GridlinesHidden bool     `json:"gridlinesHidden"`
	FrozenSheets    []string `json:"frozenSheets,omitempty"`
	DefinedNames    []string `json:"definedNames,omitempty"`
}

// LogoAsset records a discovered or synthesized company brand mark / logo.
type LogoAsset struct {
	Name       string  `json:"name"`
	SourcePart string  `json:"sourcePart"`
	SavedPath  string  `json:"savedPath,omitempty"`
	Format     string  `json:"format"`
	Width      int     `json:"width,omitempty"`
	Height     int     `json:"height,omitempty"`
	Placement  string  `json:"placement"` // master_corner, word_header, html_monogram, slide_badge, media_asset
	Confidence float64 `json:"confidence"`
}

// TemplateSlot records a semantic fillable placeholder or content control across Office formats.
type TemplateSlot struct {
	Token        string `json:"token"`        // e.g. "{{company}}" or "[CLIENT_NAME]"
	Key          string `json:"key"`          // normalized key, e.g. "company"
	Syntax       string `json:"syntax"`       // mustache, double_bracket, sdt_control, named_cell
	Part         string `json:"part"`         // e.g. "ppt/slides/slide1.xml"
	Location     string `json:"location"`     // human-readable location, e.g. "Slide 1" or "Executive_Summary!A1"
	InferredType string `json:"inferredType"` // company, period, currency, percent, kpi_value, headline, narrative, date, author
}

// VoiceProfile captures extracted copy, currency, and brand tone cues from source documents/HTML.
type VoiceProfile struct {
	Tagline         string   `json:"tagline,omitempty"`
	CurrencySymbol  string   `json:"currencySymbol,omitempty"`
	PrimaryDomain   string   `json:"primaryDomain,omitempty"`
	KickerPattern   string   `json:"kickerPattern,omitempty"`
	SampleHeadlines []string `json:"sampleHeadlines,omitempty"`
	KeyEntities     []string `json:"keyEntities,omitempty"`
}

// TokenProvenance records the exact source and confidence for an extracted design token.
type TokenProvenance struct {
	Token      string  `json:"token"`
	Value      string  `json:"value"`
	Source     string  `json:"source"`
	Confidence float64 `json:"confidence"`
}

// BrandKit is the portable company design specification shared across Excel,
// PowerPoint, and Word. Fully backward-compatible with v1 JSON files while
// carrying deep v2 template audit & discovery metadata.
type BrandKit struct {
	Name            string                `json:"name"`
	Monogram        string                `json:"monogram,omitempty"`
	LogoPath        string                `json:"logoPath,omitempty"`
	Source          string                `json:"source,omitempty"`
	Sources         []string              `json:"sources,omitempty"`
	Footer          string                `json:"footer,omitempty"`
	Confidence      float64               `json:"confidence,omitempty"`
	Palette         Palette               `json:"palette"`
	Fonts           Fonts                 `json:"fonts"`
	FontFallbacks   map[string][]string   `json:"fontFallbacks,omitempty"`
	ResolvedFonts   map[string]string     `json:"resolvedFonts,omitempty"`
	Contrast        []ContrastCheck       `json:"contrast,omitempty"`
	TypographyScale []TypeRoleProfile     `json:"typographyScale,omitempty"`
	MasterGeometry  *SlideGeometryProfile `json:"masterGeometry,omitempty"`
	WordProfile     *WordTemplateProfile  `json:"wordProfile,omitempty"`
	ExcelProfile    *ExcelTemplateProfile `json:"excelProfile,omitempty"`
	ExtractedLogos  []LogoAsset           `json:"extractedLogos,omitempty"`
	SemanticSlots   []TemplateSlot        `json:"semanticSlots,omitempty"`
	Voice           *VoiceProfile         `json:"voice,omitempty"`
	Provenance      []TokenProvenance     `json:"provenance,omitempty"`

	// Legacy v1 flat summary slices kept in sync for full compatibility:
	Layouts      []string `json:"layouts,omitempty"`
	Styles       []string `json:"styles,omitempty"`
	Placeholders []string `json:"placeholders,omitempty"`
	Logos        []string `json:"logos,omitempty"`
	Notes        []string `json:"notes,omitempty"`
}

// Preset returns a curated, high-craft BrandKit by name.
func Preset(name string) BrandKit {
	var bk BrandKit
	switch strings.ToLower(strings.TrimSpace(name)) {
	case "cobalt", "tillflow":
		bk = BrandKit{
			Name:     "TillFlow",
			Monogram: "TF",
			Footer:   "TILLFLOW  ·  COMPLETE CONTROL FOR GHANAIAN RETAIL  ·  A TISH GROUP PRODUCT",
			Palette: Palette{
				Ground: "#FFFFFF", Surface: "#F3F7FD", SurfaceAlt: "#E6EEFC",
				DarkGround: "#09153D", Ink: "#0F172A", InkMuted: "#475569",
				InkOnDark: "#FFFFFF", MutedOnDark: "#93C5FD",
				Accent: "#1E40AF", AccentDeep: "#0D1F59", AccentSoft: "#93C5FD",
				Rule: "#DCE6F8", InputBlue: "#1E40AF", CrossGreen: "#16A34A",
				WarnAmber: "#D97706", ErrRed: "#DC2626",
			},
			Fonts: Fonts{Display: "Plus Jakarta Sans", Body: "Plus Jakarta Sans", Serif: "Instrument Serif", Mono: "JetBrains Mono"},
		}
	case "wallstreet":
		bk = BrandKit{
			Name:     "Wall Street Institutional",
			Monogram: "WS",
			Palette: Palette{
				Ground: "#FFFFFF", Surface: "#F3F6FA", SurfaceAlt: "#E8EEF5",
				DarkGround: "#0F1E36", Ink: "#111827", InkMuted: "#4B5563",
				InkOnDark: "#FFFFFF", MutedOnDark: "#CBD5E1",
				Accent: "#1B365D", AccentDeep: "#102340", AccentSoft: "#93C5FD",
				Rule: "#D1D5DB", InputBlue: "#0000FF", CrossGreen: "#008000",
				WarnAmber: "#C2410C", ErrRed: "#B91C1C",
			},
			Fonts: Fonts{Display: "Calibri", Body: "Calibri", Serif: "Georgia", Mono: "Consolas"},
		}
	case "minimal":
		bk = BrandKit{
			Name:     "Minimal Print",
			Monogram: "MP",
			Palette: Palette{
				Ground: "#FFFFFF", Surface: "#F9FAFB", SurfaceAlt: "#F3F4F6",
				DarkGround: "#141413", Ink: "#141413", InkMuted: "#6B7280",
				InkOnDark: "#FAF8F4", MutedOnDark: "#D6D3D1",
				Accent: "#141413", AccentDeep: "#141413", AccentSoft: "#D6D3D1",
				Rule: "#E5E7EB", InputBlue: "#1D4ED8", CrossGreen: "#15803D",
				WarnAmber: "#C2410C", ErrRed: "#B91C1C",
			},
			Fonts: Fonts{Display: "Segoe UI", Body: "Segoe UI", Serif: "Georgia", Mono: "Consolas"},
		}
	case "obsidian":
		bk = BrandKit{
			Name:     "Obsidian & Vermilion",
			Monogram: "OV",
			Palette: Palette{
				Ground: "#FAF8F4", Surface: "#F3F0EA", SurfaceAlt: "#EAE5DC",
				DarkGround: "#111110", Ink: "#141413", InkMuted: "#57534E",
				InkOnDark: "#FAF8F4", MutedOnDark: "#D6D3D1",
				Accent: "#C2410C", AccentDeep: "#141413", AccentSoft: "#FDBA74",
				Rule: "#E2DDD4", InputBlue: "#1D4ED8", CrossGreen: "#15803D",
				WarnAmber: "#D97706", ErrRed: "#DC2626",
			},
			Fonts: Fonts{Display: "Aptos Display", Body: "Aptos", Serif: "Georgia", Mono: "Consolas"},
		}
	default: // editorial
		bk = BrandKit{
			Name:     "Editorial Paper & Forest",
			Monogram: "EP",
			Palette: Palette{
				Ground: "#FAF8F4", Surface: "#F4F2EC", SurfaceAlt: "#EAE6DC",
				DarkGround: "#141413", Ink: "#141413", InkMuted: "#57534E",
				InkOnDark: "#FAF8F4", MutedOnDark: "#D6D3D1",
				Accent: "#1B4332", AccentDeep: "#141413", AccentSoft: "#86EFAC",
				Rule: "#E2DFD7", InputBlue: "#1D4ED8", CrossGreen: "#15803D",
				WarnAmber: "#C2410C", ErrRed: "#B91C1C",
			},
			Fonts: Fonts{Display: "Aptos Display", Body: "Aptos", Serif: "Georgia", Mono: "Consolas"},
		}
	}
	bk.Normalize()
	return bk
}

// Load reads a BrandKit JSON file and fills any omitted fields cleanly.
func Load(path string) (BrandKit, error) {
	raw, err := os.ReadFile(path)
	if err != nil {
		return BrandKit{}, err
	}
	var bk BrandKit
	if err := json.Unmarshal(raw, &bk); err != nil {
		return BrandKit{}, fmt.Errorf("parse brand kit %s: %w", filepath.Base(path), err)
	}
	bk.Normalize()
	return bk, nil
}

// Save writes bk to path atomically as formatted JSON.
func Save(path string, bk BrandKit) error {
	bk.Normalize()
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		return err
	}
	data, err := json.MarshalIndent(bk, "", "  ")
	if err != nil {
		return err
	}
	data = append(data, '\n')
	tmp, err := os.CreateTemp(filepath.Dir(path), ".brand-*.json")
	if err != nil {
		return os.WriteFile(path, data, 0o644)
	}
	tmpName := tmp.Name()
	if _, err := tmp.Write(data); err != nil {
		tmp.Close()
		os.Remove(tmpName)
		return err
	}
	if err := tmp.Close(); err != nil {
		os.Remove(tmpName)
		return err
	}
	if err := os.Rename(tmpName, path); err != nil {
		os.Remove(tmpName)
		return os.WriteFile(path, data, 0o644)
	}
	return nil
}

// Normalize ensures every hex color has a leading "#", ensures cool/warm dark
// rooms receive harmonious InkOnDark/MutedOnDark defaults, populates fallback
// font chains and OS-resolved fonts, and runs WCAG 2.1 contrast checks.
func (bk *BrandKit) Normalize() {
	def := PresetRawFallback()
	fixHex := func(p *string, fallback string) {
		s := strings.TrimSpace(*p)
		if s == "" {
			*p = fallback
			return
		}
		if !strings.HasPrefix(s, "#") && len(s) == 6 {
			s = "#" + s
		}
		*p = strings.ToUpper(s)
	}
	fixHex(&bk.Palette.Ground, def.Ground)
	fixHex(&bk.Palette.Surface, def.Surface)
	fixHex(&bk.Palette.SurfaceAlt, def.SurfaceAlt)
	fixHex(&bk.Palette.DarkGround, def.DarkGround)
	fixHex(&bk.Palette.Ink, def.Ink)
	fixHex(&bk.Palette.InkMuted, def.InkMuted)

	// Smart cool vs warm dark-room ink inference when InkOnDark/MutedOnDark were left blank.
	isCoolGround := bk.Palette.Ground == "#FFFFFF" || isBlueishHex(bk.Palette.DarkGround) || isBlueishHex(bk.Palette.Accent)
	defInkOnDark := def.InkOnDark
	defMutedOnDark := def.MutedOnDark
	if isCoolGround {
		defInkOnDark = "#FFFFFF"
		defMutedOnDark = "#CBD5E1"
	}
	fixHex(&bk.Palette.InkOnDark, defInkOnDark)
	fixHex(&bk.Palette.MutedOnDark, defMutedOnDark)
	fixHex(&bk.Palette.Accent, def.Accent)
	fixHex(&bk.Palette.AccentDeep, def.AccentDeep)
	fixHex(&bk.Palette.AccentSoft, def.AccentSoft)
	fixHex(&bk.Palette.Rule, def.Rule)
	fixHex(&bk.Palette.InputBlue, bk.Palette.Accent)
	fixHex(&bk.Palette.CrossGreen, def.CrossGreen)
	fixHex(&bk.Palette.WarnAmber, def.WarnAmber)
	fixHex(&bk.Palette.ErrRed, def.ErrRed)

	// Heal Contrast: if AccentSoft on DarkGround has < 4.5 contrast (e.g. #3B82F6 on #09153D = 3.9:1),
	// lighten AccentSoft automatically so dark-room kickers and deltas always pass WCAG AA!
	if ContrastRatio(bk.Palette.AccentSoft, bk.Palette.DarkGround) < 4.5 {
		bk.Palette.AccentSoft = lightenTowardWhite(bk.Palette.AccentSoft, 0.48)
	}
	if ContrastRatio(bk.Palette.MutedOnDark, bk.Palette.DarkGround) < 4.5 {
		bk.Palette.MutedOnDark = lightenTowardWhite(bk.Palette.MutedOnDark, 0.45)
	}
	if ContrastRatio(bk.Palette.InkOnDark, bk.Palette.DarkGround) < 7.0 {
		bk.Palette.InkOnDark = "#FFFFFF"
	}

	if strings.TrimSpace(bk.Fonts.Display) == "" {
		bk.Fonts.Display = "Aptos Display"
	}
	if strings.TrimSpace(bk.Fonts.Body) == "" {
		bk.Fonts.Body = bk.Fonts.Display
	}
	if strings.TrimSpace(bk.Fonts.Serif) == "" {
		bk.Fonts.Serif = "Georgia"
	}
	if strings.TrimSpace(bk.Fonts.Mono) == "" {
		bk.Fonts.Mono = "Consolas"
	}

	if strings.TrimSpace(bk.Monogram) == "" && strings.TrimSpace(bk.Name) != "" {
		bk.Monogram = deriveMonogram(bk.Name)
	}

	bk.ensureFontFallbacks()
	bk.Contrast = bk.AuditContrast()
}

// PresetRawFallback returns baseline editorial colors without recursive Normalize.
func PresetRawFallback() Palette {
	return Palette{
		Ground: "#FAF8F4", Surface: "#F4F2EC", SurfaceAlt: "#EAE6DC",
		DarkGround: "#141413", Ink: "#141413", InkMuted: "#57534E",
		InkOnDark: "#FAF8F4", MutedOnDark: "#D6D3D1",
		Accent: "#1B4332", AccentDeep: "#141413", AccentSoft: "#86EFAC",
		Rule: "#E2DFD7", InputBlue: "#1D4ED8", CrossGreen: "#15803D",
		WarnAmber: "#C2410C", ErrRed: "#B91C1C",
	}
}

func deriveMonogram(name string) string {
	var runes []rune
	// Handle CamelCase like "TillFlow" -> "TF".
	for i, r := range name {
		if i == 0 && ((r >= 'A' && r <= 'Z') || (r >= 'a' && r <= 'z')) {
			runes = append(runes, r)
			continue
		}
		if r >= 'A' && r <= 'Z' {
			runes = append(runes, r)
			if len(runes) == 2 {
				break
			}
		}
	}
	if len(runes) < 2 {
		words := strings.Fields(name)
		runes = nil
		for _, w := range words {
			for _, r := range w {
				if (r >= 'A' && r <= 'Z') || (r >= 'a' && r <= 'z') {
					runes = append(runes, r)
					break
				}
			}
			if len(runes) == 2 {
				break
			}
		}
	}
	if len(runes) == 0 {
		return "CO"
	}
	return strings.ToUpper(string(runes))
}

func (bk *BrandKit) ensureFontFallbacks() {
	if bk.FontFallbacks == nil {
		bk.FontFallbacks = map[string][]string{}
	}
	buildChain := func(primary string, defaults ...string) []string {
		var out []string
		seen := map[string]bool{}
		add := func(f string) {
			f = strings.TrimSpace(strings.Trim(f, `"'`))
			if f == "" {
				return
			}
			k := strings.ToLower(f)
			if !seen[k] {
				seen[k] = true
				out = append(out, f)
			}
		}
		add(primary)
		for _, existing := range bk.FontFallbacks {
			_ = existing
		}
		for _, d := range defaults {
			add(d)
		}
		return out
	}
	if len(bk.FontFallbacks["display"]) == 0 {
		bk.FontFallbacks["display"] = buildChain(bk.Fonts.Display, "Segoe UI", "Arial Nova", "Calibri", "Arial")
	}
	if len(bk.FontFallbacks["body"]) == 0 {
		bk.FontFallbacks["body"] = buildChain(bk.Fonts.Body, "Segoe UI", "Calibri", "Arial")
	}
	if len(bk.FontFallbacks["serif"]) == 0 {
		bk.FontFallbacks["serif"] = buildChain(bk.Fonts.Serif, "Georgia Pro", "Georgia", "Cambria", "Times New Roman")
	}
	if len(bk.FontFallbacks["mono"]) == 0 {
		bk.FontFallbacks["mono"] = buildChain(bk.Fonts.Mono, "Cascadia Mono", "Consolas", "Courier New")
	}

	bk.ResolvedFonts = map[string]string{
		"display": resolveInstalledFont(bk.FontFallbacks["display"]),
		"body":    resolveInstalledFont(bk.FontFallbacks["body"]),
		"serif":   resolveInstalledFont(bk.FontFallbacks["serif"]),
		"mono":    resolveInstalledFont(bk.FontFallbacks["mono"]),
	}
}

var knownWindowsFontFiles = map[string][]string{
	"plus jakarta sans": {"PlusJakartaSans-Regular.ttf", "PlusJakartaSans[wght].ttf"},
	"instrument serif":  {"InstrumentSerif-Regular.ttf", "InstrumentSerif-Italic.ttf"},
	"jetbrains mono":    {"JetBrainsMono-Regular.ttf", "JetBrainsMono[wght].ttf"},
	"inter":             {"Inter-Regular.ttf", "InterVariable.ttf"},
	"aptos display":     {"Aptos-Display.ttf", "aptos-display.ttf"},
	"aptos":             {"Aptos.ttf", "aptos.ttf"},
	"segoe ui":          {"segoeui.ttf"},
	"arial nova":        {"ArialNova.ttf"},
	"calibri":           {"calibri.ttf"},
	"arial":             {"arial.ttf"},
	"georgia pro":       {"GeorgiaPro-Regular.ttf", "GeorgiaPro-Italic.ttf"},
	"georgia":           {"georgia.ttf"},
	"cambria":           {"cambria.ttc", "cambriab.ttf"},
	"times new roman":   {"times.ttf"},
	"cascadia mono":     {"CascadiaMono.ttf", "CascadiaCode.ttf"},
	"consolas":          {"consola.ttf"},
	"courier new":       {"cour.ttf"},
}

func resolveInstalledFont(chain []string) string {
	var dirs []string
	if runtime.GOOS == "windows" {
		winDir := os.Getenv("WINDIR")
		if winDir == "" {
			winDir = `C:\Windows`
		}
		dirs = append(dirs, filepath.Join(winDir, "Fonts"))
		if local := os.Getenv("LOCALAPPDATA"); local != "" {
			dirs = append(dirs, filepath.Join(local, "Microsoft", "Windows", "Fonts"))
		}
	} else if runtime.GOOS == "darwin" {
		dirs = append(dirs, "/System/Library/Fonts", "/System/Library/Fonts/Supplemental", "/Library/Fonts")
	} else {
		dirs = append(dirs, "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/TTF")
	}

	for _, candidate := range chain {
		files := knownWindowsFontFiles[strings.ToLower(strings.TrimSpace(candidate))]
		for _, d := range dirs {
			for _, f := range files {
				if _, err := os.Stat(filepath.Join(d, f)); err == nil {
					return candidate
				}
			}
		}
	}
	if len(chain) > 0 {
		return chain[len(chain)-1]
	}
	return "Segoe UI"
}

// EffectiveFont returns the OS-installed font from the fallback chain when
// rendering locally or when embedSafe is requested, or the primary font name.
func (bk BrandKit) EffectiveFont(role string, installedOnly bool) string {
	if installedOnly && bk.ResolvedFonts != nil {
		if f := bk.ResolvedFonts[role]; f != "" {
			return f
		}
	}
	switch role {
	case "display":
		return bk.Fonts.Display
	case "body":
		return bk.Fonts.Body
	case "serif":
		return bk.Fonts.Serif
	case "mono":
		return bk.Fonts.Mono
	}
	return bk.Fonts.Body
}

// AuditContrast evaluates WCAG 2.1 contrast ratios across the BrandKit's core pairs.
func (bk BrandKit) AuditContrast() []ContrastCheck {
	pairs := [][3]string{
		{"Ink on Ground", bk.Palette.Ink, bk.Palette.Ground},
		{"Ink on Surface", bk.Palette.Ink, bk.Palette.Surface},
		{"InkMuted on Ground", bk.Palette.InkMuted, bk.Palette.Ground},
		{"InkOnDark on DarkGround", bk.Palette.InkOnDark, bk.Palette.DarkGround},
		{"InkOnDark on AccentDeep", bk.Palette.InkOnDark, bk.Palette.AccentDeep},
		{"AccentSoft on DarkGround", bk.Palette.AccentSoft, bk.Palette.DarkGround},
		{"Accent on Ground", bk.Palette.Accent, bk.Palette.Ground},
	}
	out := make([]ContrastCheck, 0, len(pairs))
	for _, p := range pairs {
		ratio := math.Round(ContrastRatio(p[1], p[2])*100) / 100
		grade := "FAIL"
		switch {
		case ratio >= 7.0:
			grade = "AAA"
		case ratio >= 4.5:
			grade = "AA"
		case ratio >= 3.0:
			grade = "AA-Large"
		}
		out = append(out, ContrastCheck{
			Pair: p[0], Foreground: p[1], Background: p[2], Ratio: ratio, Grade: grade,
		})
	}
	return out
}

// ContrastRatio computes the WCAG 2.1 contrast ratio (1.0 .. 21.0) between two hex colors.
func ContrastRatio(hex1, hex2 string) float64 {
	l1 := relativeLuminance(hex1)
	l2 := relativeLuminance(hex2)
	if l1 < l2 {
		l1, l2 = l2, l1
	}
	return (l1 + 0.05) / (l2 + 0.05)
}

func relativeLuminance(hex string) float64 {
	r, g, b := ParseHexRGB(hex)
	lin := func(c uint8) float64 {
		v := float64(c) / 255.0
		if v <= 0.03928 {
			return v / 12.92
		}
		return math.Pow((v+0.055)/1.055, 2.4)
	}
	return 0.2126*lin(r) + 0.7152*lin(g) + 0.0722*lin(b)
}

// ParseHexRGB parses "#RRGGBB" or "RRGGBB" into uint8 RGB components.
func ParseHexRGB(hex string) (uint8, uint8, uint8) {
	h := HexBare(hex)
	if len(h) != 6 {
		return 0, 0, 0
	}
	v, err := strconv.ParseUint(h, 16, 32)
	if err != nil {
		return 0, 0, 0
	}
	return uint8(v >> 16), uint8((v >> 8) & 0xFF), uint8(v & 0xFF)
}

func isBlueishHex(hex string) bool {
	r, g, b := ParseHexRGB(hex)
	return int(b) > int(r)+20 && int(b) >= int(g)
}

func lightenTowardWhite(hex string, t float64) string {
	r, g, b := ParseHexRGB(hex)
	mix := func(c uint8) uint8 {
		v := float64(c) + (255.0-float64(c))*t
		return uint8(math.Max(0, math.Min(255, math.Round(v))))
	}
	return fmt.Sprintf("#%02X%02X%02X", mix(r), mix(g), mix(b))
}

// HexBare strips the leading "#" for OOXML attributes (<a:srgbClr val="..."/>).
func HexBare(hex string) string {
	return strings.ToUpper(strings.TrimPrefix(strings.TrimSpace(hex), "#"))
}

// Resolve loads a BrandKit from brandPath (.json brand kit, or auto-discovered
// from a company .css/.html/.zip/directory/.pptx/.docx/.xlsx), or returns the
// named preset when brandPath is empty.
func Resolve(brandPath, theme string) (BrandKit, error) {
	if strings.TrimSpace(brandPath) != "" {
		if strings.EqualFold(filepath.Ext(brandPath), ".json") {
			return Load(brandPath)
		}
		return Discover(brandPath)
	}
	return Preset(theme), nil
}

// RenderMonogramPNG synthesizes a crisp, anti-aliased vector-quality rounded
// monogram badge PNG (e.g. TillFlow's "TF" mark) so discovered web brands and
// scaffolded templates have a genuine high-DPI brand mark ready to embed.
func RenderMonogramPNG(bk BrandKit, sizePx int, onDark bool) ([]byte, error) {
	bk.Normalize()
	if sizePx < 64 {
		sizePx = 256
	}
	img := image.NewNRGBA(image.Rect(0, 0, sizePx, sizePx))

	var bgR, bgG, bgB, fgR, fgG, fgB, ringR, ringG, ringB uint8
	if onDark {
		bgR, bgG, bgB = ParseHexRGB(bk.Palette.InkOnDark)
		fgR, fgG, fgB = ParseHexRGB(bk.Palette.AccentDeep)
		ringR, ringG, ringB = ParseHexRGB(bk.Palette.AccentSoft)
	} else {
		bgR, bgG, bgB = ParseHexRGB(bk.Palette.Accent)
		fgR, fgG, fgB = ParseHexRGB(bk.Palette.InkOnDark)
		ringR, ringG, ringB = ParseHexRGB(bk.Palette.AccentDeep)
	}

	rad := float64(sizePx) * 0.24
	pad := float64(sizePx) * 0.04
	stroke := math.Max(2.0, float64(sizePx)*0.025)

	// 4x4 supersampled signed-distance rounded rectangle for razor-sharp edges.
	sdfRoundRect := func(px, py, x0, y0, x1, y1, r float64) float64 {
		cx := (x0 + x1) * 0.5
		cy := (y0 + y1) * 0.5
		hx := (x1-x0)*0.5 - r
		hy := (y1-y0)*0.5 - r
		dx := math.Abs(px-cx) - hx
		dy := math.Abs(py-cy) - hy
		outDist := math.Hypot(math.Max(dx, 0), math.Max(dy, 0))
		inDist := math.Min(math.Max(dx, dy), 0)
		return outDist + inDist - r
	}

	for y := 0; y < sizePx; y++ {
		for x := 0; x < sizePx; x++ {
			var covBg, covRing float64
			for sy := 0; sy < 4; sy++ {
				for sx := 0; sx < 4; sx++ {
					fx := float64(x) + (float64(sx)+0.5)/4.0
					fy := float64(y) + (float64(sy)+0.5)/4.0
					d := sdfRoundRect(fx, fy, pad, pad, float64(sizePx)-pad, float64(sizePx)-pad, rad)
					if d <= 0 {
						covBg += 1.0 / 16.0
						if d >= -stroke {
							covRing += 1.0 / 16.0
						}
					}
				}
			}
			if covBg > 0 {
				t := covRing / covBg
				r := uint8(math.Round(float64(bgR)*(1-t) + float64(ringR)*t))
				g := uint8(math.Round(float64(bgG)*(1-t) + float64(ringG)*t))
				b := uint8(math.Round(float64(bgB)*(1-t) + float64(ringB)*t))
				a := uint8(math.Round(covBg * 255))
				img.SetNRGBA(x, y, color.NRGBA{R: r, G: g, B: b, A: a})
			}
		}
	}

	// Render bold monogram letters centered inside the badge.
	var fnt *opentype.Font
	winFont := filepath.Join(os.Getenv("WINDIR"), "Fonts", "segoeuib.ttf")
	if raw, err := os.ReadFile(winFont); err == nil {
		fnt, _ = opentype.Parse(raw)
	}
	if fnt == nil {
		fnt, _ = opentype.Parse(gobold.TTF)
	}
	if fnt != nil {
		mono := bk.Monogram
		if len(mono) > 3 {
			mono = mono[:2]
		}
		ptSize := float64(sizePx) * 0.44
		if len(mono) == 3 {
			ptSize = float64(sizePx) * 0.34
		}
		face, err := opentype.NewFace(fnt, &opentype.FaceOptions{Size: ptSize, DPI: 72, Hinting: font.HintingFull})
		if err == nil {
			defer face.Close()
			adv := font.MeasureString(face, mono)
			m := face.Metrics()
			ascent := m.Ascent.Ceil()
			descent := m.Descent.Ceil()
			xFixed := (fixed.I(sizePx) - adv) / 2
			yPx := (sizePx + ascent - descent) / 2 - int(float64(sizePx)*0.02)
			d := &font.Drawer{
				Dst:  img,
				Src:  image.NewUniform(color.NRGBA{R: fgR, G: fgG, B: fgB, A: 255}),
				Face: face,
				Dot:  fixed.Point26_6{X: xFixed, Y: fixed.I(yPx)},
			}
			d.DrawString(mono)
		}
	}

	var buf bytes.Buffer
	if err := png.Encode(&buf, img); err != nil {
		return nil, err
	}
	return buf.Bytes(), nil
}
