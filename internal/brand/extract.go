package brand

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"image"
	_ "image/gif"
	_ "image/jpeg"
	_ "image/png"
	"io"
	"math"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

// DiscoverOptions configures multi-file brand & template discovery.
type DiscoverOptions struct {
	AssetOutDir string // optional directory to write extracted/synthesized PNG logos
}

// FillReport summarizes an op=fill execution across .pptx, .docx, or .xlsx.
type FillReport struct {
	ReplacedCount        int      `json:"replacedCount"`
	MatchedKeys          []string `json:"matchedKeys,omitempty"`
	UnfilledPlaceholders []string `json:"unfilledPlaceholders,omitempty"`
	CoercedNumericCells  int      `json:"coercedNumericCells,omitempty"`
}

// Discover inspects a single company asset (.pptx, .potx, .docx, .dotx, .xlsx,
// .xltx, .css, .html), a directory of brand assets, or a .zip brand package
// (such as tillflow-outlay-package.zip), extracting deep BrandKit DNA.
func Discover(path string) (BrandKit, error) {
	return DiscoverWithOptions([]string{path}, DiscoverOptions{})
}

// DiscoverWithOptions fuses brand and template DNA across one or more paths
// (files, directories, or .zip bundles).
func DiscoverWithOptions(paths []string, opts DiscoverOptions) (BrandKit, error) {
	if len(paths) == 0 {
		return BrandKit{}, fmt.Errorf("at least one path is required for discovery")
	}

	type sourceBlob struct {
		label    string
		ext      string
		priority int // lower = processed later so higher specificity wins, or ordered carefully
		data     []byte
	}
	var blobs []sourceBlob

	classifyExt := func(name string) (string, int, bool) {
		low := strings.ToLower(name)
		ext := strings.ToLower(filepath.Ext(low))
		base := filepath.Base(low)
		switch ext {
		case ".css":
			if strings.Contains(base, "token") || strings.Contains(base, "theme") || strings.Contains(base, "var") {
				return ".css-tokens", 100, true
			}
			return ".css", 70, true
		case ".potx", ".pptx", ".pptm", ".ppsx":
			return ".pptx", 85, true
		case ".dotx", ".docx":
			return ".docx", 80, true
		case ".xltx", ".xlsx", ".xlsm":
			return ".xlsx", 75, true
		case ".html", ".htm":
			return ".html", 60, true
		case ".png", ".svg":
			if strings.Contains(base, "logo") || strings.Contains(base, "mark") || strings.Contains(base, "brand") || strings.Contains(base, "icon") {
				return ext, 50, true
			}
		}
		return "", 0, false
	}

	for _, p := range paths {
		p = strings.TrimSpace(p)
		if p == "" {
			continue
		}
		st, err := os.Stat(p)
		if err != nil {
			return BrandKit{}, err
		}
		if st.IsDir() {
			_ = filepath.WalkDir(p, func(fp string, d os.DirEntry, walkErr error) error {
				if walkErr != nil || d.IsDir() {
					if d != nil && d.IsDir() && (d.Name() == ".git" || d.Name() == "node_modules") {
						return filepath.SkipDir
					}
					return nil
				}
				kind, prio, ok := classifyExt(fp)
				if !ok {
					return nil
				}
				if b, err := os.ReadFile(fp); err == nil {
					rel, _ := filepath.Rel(p, fp)
					blobs = append(blobs, sourceBlob{label: filepath.ToSlash(rel), ext: kind, priority: prio, data: b})
				}
				return nil
			})
			continue
		}

		ext := strings.ToLower(filepath.Ext(p))
		if ext == ".zip" {
			raw, err := os.ReadFile(p)
			if err != nil {
				return BrandKit{}, err
			}
			zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
			if err != nil {
				return BrandKit{}, fmt.Errorf("open zip %s: %w", filepath.Base(p), err)
			}
			for _, zf := range zr.File {
				if zf.FileInfo().IsDir() || zf.UncompressedSize64 > 25*1024*1024 {
					continue
				}
				kind, prio, ok := classifyExt(zf.Name)
				if !ok {
					continue
				}
				rc, err := zf.Open()
				if err != nil {
					continue
				}
				b, _ := io.ReadAll(rc)
				rc.Close()
				blobs = append(blobs, sourceBlob{label: filepath.ToSlash(zf.Name), ext: kind, priority: prio, data: b})
			}
			continue
		}

		kind, prio, ok := classifyExt(p)
		if !ok {
			return BrandKit{}, fmt.Errorf("unsupported brand source %q; use .pptx, .potx, .docx, .dotx, .xlsx, .xltx, .css, .html, .zip, or a directory", filepath.Base(p))
		}
		b, err := os.ReadFile(p)
		if err != nil {
			return BrandKit{}, err
		}
		blobs = append(blobs, sourceBlob{label: p, ext: kind, priority: prio, data: b})
	}

	if len(blobs) == 0 {
		return BrandKit{}, fmt.Errorf("no discoverable Office/CSS/HTML brand files found in %v", paths)
	}

	// Process lower priority first so high-specificity token files (.css-tokens, .potx/.pptx) override general defaults cleanly.
	slices.SortStableFunc(blobs, func(a, b sourceBlob) int {
		if a.priority != b.priority {
			return a.priority - b.priority
		}
		return strings.Compare(a.label, b.label)
	})

	bk := BrandKit{
		Name:          inferInitialName(paths[0]),
		Source:        paths[0],
		Palette:       PresetRawFallback(),
		FontFallbacks: map[string][]string{},
	}
	for _, p := range paths {
		bk.Sources = append(bk.Sources, p)
	}

	paletteHits := 0
	fontHits := 0

	for _, bl := range blobs {
		switch bl.ext {
		case ".css", ".css-tokens":
			ph, fh := fuseCSSBytes(bl.data, bl.label, &bk)
			paletteHits += ph
			fontHits += fh
		case ".html":
			fuseHTMLBytes(bl.data, bl.label, &bk)
		case ".pptx":
			ph, fh, err := fuseOOXMLBytes(bl.data, bl.label, "pptx", opts, &bk)
			if err != nil && len(blobs) == 1 {
				return BrandKit{}, err
			}
			paletteHits += ph
			fontHits += fh
		case ".docx":
			ph, fh, err := fuseOOXMLBytes(bl.data, bl.label, "docx", opts, &bk)
			if err != nil && len(blobs) == 1 {
				return BrandKit{}, err
			}
			paletteHits += ph
			fontHits += fh
		case ".xlsx":
			ph, fh, err := fuseOOXMLBytes(bl.data, bl.label, "xlsx", opts, &bk)
			if err != nil && len(blobs) == 1 {
				return BrandKit{}, err
			}
			paletteHits += ph
			fontHits += fh
		case ".png":
			if cfg, _, err := image.DecodeConfig(bytes.NewReader(bl.data)); err == nil {
				saved := ""
				if opts.AssetOutDir != "" {
					_ = os.MkdirAll(opts.AssetOutDir, 0o755)
					dst := filepath.Join(opts.AssetOutDir, filepath.Base(bl.label))
					if os.WriteFile(dst, bl.data, 0o644) == nil {
						saved = dst
						if bk.LogoPath == "" {
							bk.LogoPath = dst
						}
					}
				}
				bk.ExtractedLogos = append(bk.ExtractedLogos, LogoAsset{
					Name: filepath.Base(bl.label), SourcePart: bl.label, SavedPath: saved,
					Format: "png", Width: cfg.Width, Height: cfg.Height, Placement: "standalone_logo", Confidence: 0.92,
				})
				bk.Logos = appendUnique(bk.Logos, bl.label)
			}
		}
	}

	bk.Normalize()

	// If we discovered a brand monogram (e.g. "TF" from HTML or company name) and
	// AssetOutDir was requested (or no external logo PNG was found yet), synthesize
	// crisp light & dark monogram PNG badges in AssetOutDir!
	if opts.AssetOutDir != "" && bk.LogoPath == "" {
		if err := os.MkdirAll(opts.AssetOutDir, 0o755); err == nil {
			slug := strings.ToLower(regexp.MustCompile(`[^a-zA-Z0-9]+`).ReplaceAllString(bk.Name, "_"))
			slug = strings.Trim(slug, "_")
			if slug == "" {
				slug = "brand"
			}
			if pngLight, err := RenderMonogramPNG(bk, 256, false); err == nil {
				lightPath := filepath.Join(opts.AssetOutDir, slug+"_monogram_cobalt.png")
				if os.WriteFile(lightPath, pngLight, 0o644) == nil {
					bk.LogoPath = lightPath
					bk.ExtractedLogos = append(bk.ExtractedLogos, LogoAsset{
						Name: filepath.Base(lightPath), SourcePart: "synthesized_monogram", SavedPath: lightPath,
						Format: "png", Width: 256, Height: 256, Placement: "brand_monogram_badge", Confidence: 0.95,
					})
				}
			}
			if pngDark, err := RenderMonogramPNG(bk, 256, true); err == nil {
				darkPath := filepath.Join(opts.AssetOutDir, slug+"_monogram_ondark.png")
				if os.WriteFile(darkPath, pngDark, 0o644) == nil {
					bk.ExtractedLogos = append(bk.ExtractedLogos, LogoAsset{
						Name: filepath.Base(darkPath), SourcePart: "synthesized_monogram_dark", SavedPath: darkPath,
						Format: "png", Width: 256, Height: 256, Placement: "brand_monogram_ondark", Confidence: 0.95,
					})
				}
			}
		}
	}

	// Compute holistic confidence score from palette, font, structure, and voice coverage.
	score := 0.35
	if paletteHits >= 5 {
		score += 0.30
	} else if paletteHits > 0 {
		score += 0.18
	}
	if fontHits >= 2 {
		score += 0.20
	} else if fontHits > 0 {
		score += 0.10
	}
	if bk.MasterGeometry != nil || bk.WordProfile != nil || bk.ExcelProfile != nil || len(bk.TypographyScale) > 0 {
		score += 0.10
	}
	if bk.Voice != nil || len(bk.ExtractedLogos) > 0 {
		score += 0.05
	}
	if score > 0.99 {
		score = 0.99
	}
	bk.Confidence = math.Round(score*100) / 100

	slices.Sort(bk.Layouts)
	slices.Sort(bk.Styles)
	slices.Sort(bk.Placeholders)
	slices.Sort(bk.Logos)
	return bk, nil
}

func inferInitialName(p string) string {
	base := filepath.Base(strings.TrimRight(p, `/\`))
	ext := filepath.Ext(base)
	name := strings.TrimSuffix(base, ext)
	name = strings.TrimSuffix(name, "-outlay-package")
	name = strings.TrimSuffix(name, "-package")
	if strings.EqualFold(name, "tokens") || strings.EqualFold(name, "styles") || strings.EqualFold(name, "website") {
		parent := filepath.Base(filepath.Dir(p))
		if parent != "." && parent != "" && !strings.EqualFold(parent, "styles") {
			name = parent
		}
	}
	return name
}

var (
	reCSSVar        = regexp.MustCompile(`--([A-Za-z0-9_-]+)\s*:\s*([^;]+);`)
	reHex6          = regexp.MustCompile(`#[0-9A-Fa-f]{6}\b`)
	rePlaceholder   = regexp.MustCompile(`\{\{[A-Za-z0-9_.\- ]+\}\}|\[\[[A-Za-z0-9_.\- ]+\]\]`)
	reHTMLTitle     = regexp.MustCompile(`(?is)<title[^>]*>(.*?)</title>`)
	reHTMLMetaDesc  = regexp.MustCompile(`(?is)<meta\b[^>]*name=["']description["'][^>]*content=["']([^"']+)["']`)
	reHTMLHudMark   = regexp.MustCompile(`(?is)<span\b[^>]*class=["'][^"']*hud__mark[^"']*["'][^>]*>\s*([A-Za-z0-9]{1,3})\b`)
	reHTMLStrongTag = regexp.MustCompile(`(?is)<strong[^>]*>([^<]{6,64}\.)</strong>`)
	reHTMLHeading   = regexp.MustCompile(`(?is)<h[12]\b[^>]*>(.*?)</h[12]>`)
	reHTMLTags      = regexp.MustCompile(`(?s)<[^>]+>`)
	reFooterCopy    = regexp.MustCompile(`(?is)&copy;\s*\d{4}\s+([^.<]+(?:\.\s*A\s+[^.<]+product)?)`)
)

func fuseCSSBytes(raw []byte, label string, bk *BrandKit) (int, int) {
	text := string(raw)
	// Extract brand name from top CSS banner comment if present (e.g. "TillFlow — Consistent Brand...").
	if idx := strings.Index(text, "*/"); idx > 0 && idx < 400 {
		hdr := text[:idx]
		for _, line := range strings.Split(hdr, "\n") {
			line = strings.TrimSpace(strings.TrimLeft(line, "/*=- "))
			if parts := strings.Split(line, "—"); len(parts) >= 2 {
				cand := strings.TrimSpace(parts[0])
				if len(cand) >= 2 && len(cand) <= 32 && !strings.Contains(cand, ":") {
					bk.Name = cand
					break
				}
			}
		}
	}

	vars := map[string]string{}
	for _, m := range reCSSVar.FindAllStringSubmatch(text, -1) {
		vars[strings.ToLower(m[1])] = strings.TrimSpace(m[2])
	}
	if len(vars) == 0 {
		return 0, 0
	}
	varKeys := make([]string, 0, len(vars))
	for k := range vars {
		varKeys = append(varKeys, k)
	}
	slices.Sort(varKeys)

	palHits := 0
	fontHits := 0

	pickHexWithKey := func(keys ...string) (string, string) {
		for _, k := range keys {
			if vv, ok := vars[k]; ok {
				if hx := reHex6.FindString(vv); hx != "" {
					return strings.ToUpper(hx), "--" + k
				}
			}
		}
		for _, k := range keys {
			for _, vk := range varKeys {
				if strings.Contains(vk, k) {
					if hx := reHex6.FindString(vars[vk]); hx != "" {
						return strings.ToUpper(hx), "--" + vk
					}
				}
			}
		}
		return "", ""
	}

	recordProv := func(tok, val, prop string, conf float64) {
		bk.Provenance = append(bk.Provenance, TokenProvenance{
			Token: tok, Value: val, Source: fmt.Sprintf("%s (%s)", filepath.Base(label), prop), Confidence: conf,
		})
	}

	if v, k := pickHexWithKey("white", "paper", "bg", "ground"); v != "" {
		bk.Palette.Ground = v
		bk.Palette.InkOnDark = v
		recordProv("palette.ground", v, k, 0.98)
		palHits++
	}
	if v, k := pickHexWithKey("ice", "surface", "tint", "paper-soft"); v != "" {
		bk.Palette.Surface = v
		recordProv("palette.surface", v, k, 0.96)
		palHits++
	}
	if v, k := pickHexWithKey("ice-deep", "surface-alt", "rule", "border"); v != "" {
		bk.Palette.SurfaceAlt = v
		bk.Palette.Rule = v
		recordProv("palette.surfaceAlt", v, k, 0.95)
		palHits++
	}
	if v, k := pickHexWithKey("cobalt-night", "night", "dark", "navy-deep"); v != "" {
		bk.Palette.DarkGround = v
		recordProv("palette.darkGround", v, k, 0.98)
		palHits++
	}
	if v, k := pickHexWithKey("ink", "text"); v != "" {
		bk.Palette.Ink = v
		recordProv("palette.ink", v, k, 0.98)
		palHits++
	}
	if v, k := pickHexWithKey("ink-muted", "muted", "slate"); v != "" {
		bk.Palette.InkMuted = v
		recordProv("palette.inkMuted", v, k, 0.96)
		palHits++
	}
	if v, k := pickHexWithKey("accent", "brand", "primary", "cobalt", "signal"); v != "" {
		bk.Palette.Accent = v
		bk.Palette.InputBlue = v
		recordProv("palette.accent", v, k, 0.99)
		palHits++
	}
	if v, k := pickHexWithKey("cobalt-deep", "navy", "accent-deep", "primary-dark"); v != "" {
		bk.Palette.AccentDeep = v
		recordProv("palette.accentDeep", v, k, 0.98)
		palHits++
	}
	if v, k := pickHexWithKey("sky", "accent-soft", "accent-light"); v != "" {
		bk.Palette.AccentSoft = v
		recordProv("palette.accentSoft", v, k, 0.94)
		palHits++
	}
	if v, k := pickHexWithKey("status-green", "green", "success"); v != "" {
		bk.Palette.CrossGreen = v
		recordProv("palette.crossGreen", v, k, 0.95)
		palHits++
	}
	if v, k := pickHexWithKey("status-amber", "amber", "gold", "warn"); v != "" {
		bk.Palette.WarnAmber = v
		recordProv("palette.warnAmber", v, k, 0.95)
		palHits++
	}
	if v, k := pickHexWithKey("status-red", "red", "crimson", "error", "danger"); v != "" {
		bk.Palette.ErrRed = v
		recordProv("palette.errRed", v, k, 0.95)
		palHits++
	}

	parseFontStack := func(keys ...string) (string, []string, string) {
		cleanStack := func(vv string) (string, []string) {
			v := strings.TrimSpace(vv)
			low := strings.ToLower(v)
			if strings.Contains(low, "clamp(") || strings.Contains(low, "calc(") || strings.Contains(low, "var(") ||
				strings.HasPrefix(low, "#") || strings.HasPrefix(low, "rgb") ||
				(len(low) > 0 && low[0] >= '0' && low[0] <= '9') {
				return "", nil
			}
			var chain []string
			for _, part := range strings.Split(v, ",") {
				f := strings.Trim(strings.TrimSpace(part), `"'`)
				if f == "" || strings.ContainsAny(f, "():;") {
					continue
				}
				switch strings.ToLower(f) {
				case "system-ui", "-apple-system", "blinkmacsystemfont", "sans-serif", "serif", "monospace", "ui-monospace", "ui-sans-serif", "sfmono-regular", "inherit", "initial":
					continue
				}
				chain = append(chain, f)
			}
			if len(chain) == 0 {
				return "", nil
			}
			return chain[0], chain
		}
		for _, k := range keys {
			if vv, ok := vars[k]; ok {
				if p, ch := cleanStack(vv); p != "" {
					return p, ch, "--" + k
				}
			}
		}
		for _, k := range keys {
			for _, vk := range varKeys {
				if strings.Contains(vk, k) {
					if p, ch := cleanStack(vars[vk]); p != "" {
						return p, ch, "--" + vk
					}
				}
			}
		}
		return "", nil, ""
	}

	if bk.FontFallbacks == nil {
		bk.FontFallbacks = map[string][]string{}
	}
	if f, ch, k := parseFontStack("f-display", "font-display", "display"); f != "" {
		bk.Fonts.Display = f
		bk.Fonts.Body = f
		bk.FontFallbacks["display"] = append(ch, "Segoe UI", "Calibri")
		bk.FontFallbacks["body"] = append(ch, "Segoe UI", "Calibri")
		recordProv("fonts.display", f, k, 0.99)
		fontHits++
	}
	if f, ch, k := parseFontStack("f-body", "font-body", "body"); f != "" {
		bk.Fonts.Body = f
		bk.FontFallbacks["body"] = append(ch, "Segoe UI", "Calibri")
		recordProv("fonts.body", f, k, 0.99)
		fontHits++
	}
	if f, ch, k := parseFontStack("f-serif", "font-serif", "serif"); f != "" {
		bk.Fonts.Serif = f
		bk.FontFallbacks["serif"] = append(ch, "Georgia Pro", "Georgia", "Cambria")
		recordProv("fonts.serif", f, k, 0.99)
		fontHits++
	}
	if f, ch, k := parseFontStack("f-mono", "font-mono", "mono"); f != "" {
		bk.Fonts.Mono = f
		bk.FontFallbacks["mono"] = append(ch, "Cascadia Mono", "Consolas")
		recordProv("fonts.mono", f, k, 0.99)
		fontHits++
	}

	// Extract fluid typography scale expressions (--fs-word, --fs-head, --fs-cap, --fs-body, --fs-mono).
	scaleRoles := [][2]string{
		{"fs-word", "Display Hero"},
		{"fs-head", "Section Heading"},
		{"fs-cap", "Lead / Caption"},
		{"fs-body", "Body Copy"},
		{"fs-mono", "Monospace Kicker & Metadata"},
	}
	for _, sr := range scaleRoles {
		if expr, ok := vars[sr[0]]; ok {
			bk.TypographyScale = append(bk.TypographyScale, TypeRoleProfile{
				Role: sr[1], StyleID: "--" + sr[0], ScaleExpr: expr,
			})
		}
	}

	bk.Notes = appendUnique(bk.Notes, fmt.Sprintf("Extracted %d CSS custom properties from %s", len(vars), filepath.Base(label)))
	return palHits, fontHits
}

func fuseHTMLBytes(raw []byte, label string, bk *BrandKit) {
	text := string(raw)
	if bk.Voice == nil {
		bk.Voice = &VoiceProfile{}
	}

	if m := reHTMLTitle.FindStringSubmatch(text); m != nil {
		title := strings.TrimSpace(htmlUnescapeSimple(m[1]))
		if parts := strings.Split(title, "—"); len(parts) >= 2 {
			cand := strings.TrimSpace(parts[0])
			if len(cand) >= 2 && len(cand) <= 32 {
				bk.Name = cand
			}
			bk.Voice.PrimaryDomain = strings.TrimSpace(parts[1])
		}
	}
	if m := reHTMLHudMark.FindStringSubmatch(text); m != nil {
		bk.Monogram = strings.ToUpper(strings.TrimSpace(m[1]))
		bk.Provenance = append(bk.Provenance, TokenProvenance{
			Token: "monogram", Value: bk.Monogram, Source: filepath.Base(label) + " (.hud__mark)", Confidence: 0.99,
		})
	}
	if m := reHTMLMetaDesc.FindStringSubmatch(text); m != nil {
		desc := strings.TrimSpace(htmlUnescapeSimple(m[1]))
		if dot := strings.Index(desc, "."); dot > 4 && dot < 48 {
			bk.Voice.Tagline = desc[:dot+1]
		}
	}
	if bk.Voice.Tagline == "" {
		if m := reHTMLStrongTag.FindStringSubmatch(text); m != nil {
			bk.Voice.Tagline = strings.TrimSpace(htmlUnescapeSimple(m[1]))
		}
	}
	for _, cur := range []string{"GH₵", "£", "€", "$"} {
		if strings.Contains(text, cur) {
			bk.Voice.CurrencySymbol = cur
			break
		}
	}
	if strings.Contains(text, "01 / POS") || strings.Contains(text, "00 / HERO") {
		bk.Voice.KickerPattern = "NN / SECTION"
	}
	for _, hm := range reHTMLHeading.FindAllStringSubmatch(text, 6) {
		clean := strings.Join(strings.Fields(htmlUnescapeSimple(reHTMLTags.ReplaceAllString(hm[1], " "))), " ")
		if clean != "" && len(bk.Voice.SampleHeadlines) < 5 {
			bk.Voice.SampleHeadlines = appendUnique(bk.Voice.SampleHeadlines, clean)
		}
	}
	for _, ent := range []string{"EL-SHADDAI Supermarket", "FENIBED Enterprise", "ASEDA Enterprise", "Tish Group"} {
		if strings.Contains(text, ent) {
			bk.Voice.KeyEntities = appendUnique(bk.Voice.KeyEntities, ent)
		}
	}
	if m := reFooterCopy.FindStringSubmatch(text); m != nil && bk.Footer == "" {
		bk.Footer = strings.ToUpper(strings.TrimSpace(htmlUnescapeSimple(m[1])))
	}
	bk.Notes = appendUnique(bk.Notes, fmt.Sprintf("Mined brand voice, monogram (%s), and domain copy (%s) from %s", bk.Monogram, bk.Voice.CurrencySymbol, filepath.Base(label)))
}

func htmlUnescapeSimple(s string) string {
	r := strings.NewReplacer(
		"&rsquo;", "’", "&lsquo;", "‘", "&ldquo;", "“", "&rdquo;", "”",
		"&mdash;", "—", "&ndash;", "–", "&amp;", "&", "&copy;", "©", "&times;", "×",
	)
	return r.Replace(s)
}

func fuseOOXMLBytes(raw []byte, label, kind string, opts DiscoverOptions, bk *BrandKit) (int, int, error) {
	zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
	if err != nil {
		return 0, 0, fmt.Errorf("open %s as OOXML zip: %w", filepath.Base(label), err)
	}
	parts := map[string][]byte{}
	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			continue
		}
		b, _ := io.ReadAll(rc)
		rc.Close()
		parts[strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")] = b
	}

	palHits, fontHits := 0, 0
	themePath := map[string]string{
		"pptx": "ppt/theme/theme1.xml",
		"docx": "word/theme/theme1.xml",
		"xlsx": "xl/theme/theme1.xml",
	}[kind]
	if tb, ok := parts[themePath]; ok {
		ph, fh := parseOOXMLTheme(tb, themePath, bk)
		palHits += ph
		fontHits += fh
		bk.Notes = appendUnique(bk.Notes, "Extracted OOXML theme palette & fonts from "+themePath)
	}

	slotSeen := map[string]bool{}
	recordSlot := func(tok, partName, loc string) {
		key := strings.TrimSpace(tok[2 : len(tok)-2])
		syntax := "mustache"
		if strings.HasPrefix(tok, "[[") {
			syntax = "double_bracket"
		}
		dedup := partName + "::" + tok
		if !slotSeen[dedup] {
			slotSeen[dedup] = true
			bk.SemanticSlots = append(bk.SemanticSlots, TemplateSlot{
				Token: tok, Key: key, Syntax: syntax, Part: partName, Location: loc, InferredType: inferSlotType(key),
			})
		}
		bk.Placeholders = appendUnique(bk.Placeholders, tok)
	}

	// Media & logo discovery across OOXML packages.
	for name, data := range parts {
		if strings.Contains(name, "/media/") {
			bk.Logos = appendUnique(bk.Logos, name)
			ext := strings.TrimPrefix(strings.ToLower(filepath.Ext(name)), ".")
			w, h := 0, 0
			if cfg, _, err := image.DecodeConfig(bytes.NewReader(data)); err == nil {
				w, h = cfg.Width, cfg.Height
			}
			// Distinguish compact logo/monogram marks from full-slide screenshots/charts.
			isLogoLike := strings.Contains(strings.ToLower(name), "logo") ||
				(w > 0 && h > 0 && w <= 600 && h <= 600 && float64(w)/float64(max(1, h)) >= 0.4 && float64(w)/float64(max(1, h)) <= 4.5)
			placement := "embedded_media"
			conf := 0.55
			if isLogoLike {
				placement = "brand_logo_mark"
				conf = 0.88
			}
			saved := ""
			if isLogoLike && opts.AssetOutDir != "" {
				_ = os.MkdirAll(opts.AssetOutDir, 0o755)
				dst := filepath.Join(opts.AssetOutDir, filepath.Base(name))
				if os.WriteFile(dst, data, 0o644) == nil {
					saved = dst
					if bk.LogoPath == "" {
						bk.LogoPath = dst
					}
				}
			}
			bk.ExtractedLogos = append(bk.ExtractedLogos, LogoAsset{
				Name: filepath.Base(name), SourcePart: name, SavedPath: saved,
				Format: ext, Width: w, Height: h, Placement: placement, Confidence: conf,
			})
		}
	}

	switch kind {
	case "pptx":
		profilePPTX(parts, bk, recordSlot)
	case "docx":
		profileDOCX(parts, bk, recordSlot)
	case "xlsx":
		profileXLSX(parts, raw, bk, recordSlot)
	}

	return palHits, fontHits, nil
}

var (
	reSldSz       = regexp.MustCompile(`<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"`)
	reLayoutAttr  = regexp.MustCompile(`<p:sldLayout\b[^>]*?(?:\btype="([^"]+)")?[^>]*>`)
	reCSldName    = regexp.MustCompile(`<p:cSld\b[^>]*\bname="([^"]+)"`)
	reBgSrgb      = regexp.MustCompile(`(?s)<p:bg>.*?<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})".*?</p:bg>`)
	reSpBlock     = regexp.MustCompile(`(?s)<p:sp\b[^>]*>.*?</p:sp>`)
	rePhTag       = regexp.MustCompile(`<p:ph\b([^>]*)/?>`)
	reAttrType    = regexp.MustCompile(`\btype="([^"]+)"`)
	reAttrIdx     = regexp.MustCompile(`\bidx="([^"]+)"`)
	reCNvName     = regexp.MustCompile(`<p:cNvPr\b[^>]*\bname="([^"]*)"`)
	reXfrmBox     = regexp.MustCompile(`(?s)<a:xfrm\b[^>]*>.*?<a:off\b[^>]*\bx="(-?\d+)"[^>]*\by="(-?\d+)".*?<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"`)
	reAnySrgb     = regexp.MustCompile(`<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"`)
	reAnyTypeface = regexp.MustCompile(`<a:latin\b[^>]*\btypeface="([^"+][^"]*)"`)
)

func profilePPTX(parts map[string][]byte, bk *BrandKit, recordSlot func(tok, part, loc string)) {
	geom := &SlideGeometryProfile{WidthPt: 960, HeightPt: 540, AspectRatio: "16:9"}
	if pres, ok := parts["ppt/presentation.xml"]; ok {
		if m := reSldSz.FindSubmatch(pres); m != nil {
			cx, _ := strconv.ParseFloat(string(m[1]), 64)
			cy, _ := strconv.ParseFloat(string(m[2]), 64)
			if cx > 0 && cy > 0 {
				geom.WidthPt = math.Round(cx/12700.0*10) / 10
				geom.HeightPt = math.Round(cy/12700.0*10) / 10
				r := cx / cy
				switch {
				case math.Abs(r-16.0/9.0) < 0.02:
					geom.AspectRatio = "16:9"
				case math.Abs(r-16.0/10.0) < 0.02:
					geom.AspectRatio = "16:10"
				case math.Abs(r-4.0/3.0) < 0.02:
					geom.AspectRatio = "4:3"
				default:
					geom.AspectRatio = fmt.Sprintf("%.2f:1", r)
				}
			}
		}
	}

	colorCounts := map[string]int{}
	darkBgCandidate := ""
	fontCounts := map[string]int{}

	partNames := make([]string, 0, len(parts))
	for k := range parts {
		partNames = append(partNames, k)
	}
	slices.Sort(partNames)

	for _, name := range partNames {
		data := parts[name]
		if strings.HasPrefix(name, "ppt/slideMasters/slideMaster") && strings.HasSuffix(name, ".xml") {
			geom.MasterCount++
		}
		if strings.HasPrefix(name, "ppt/slideLayouts/slideLayout") && strings.HasSuffix(name, ".xml") {
			lp := LayoutProfile{Part: name}
			if m := reCSldName.FindSubmatch(data); m != nil {
				lp.Name = string(m[1])
			} else {
				lp.Name = strings.TrimSuffix(filepath.Base(name), ".xml")
			}
			if m := reLayoutAttr.FindSubmatch(data); m != nil && len(m[1]) > 0 {
				lp.Type = string(m[1])
			}
			if m := reBgSrgb.FindSubmatch(data); m != nil {
				lp.BackgroundHex = "#" + strings.ToUpper(string(m[1]))
			}
			for _, sp := range reSpBlock.FindAll(data, -1) {
				pm := rePhTag.FindSubmatch(sp)
				if pm == nil {
					continue
				}
				phAttrs := string(pm[1])
				phType := "body"
				if tm := reAttrType.FindStringSubmatch(phAttrs); tm != nil {
					phType = tm[1]
				}
				phIdx := ""
				if im := reAttrIdx.FindStringSubmatch(phAttrs); im != nil {
					phIdx = im[1]
				}
				shName := ""
				if nm := reCNvName.FindSubmatch(sp); nm != nil {
					shName = string(nm[1])
				}
				slot := LayoutSlot{Placeholder: phType, Idx: phIdx, Name: shName, SemanticRole: classifyLayoutSlot(phType, shName)}
				if xm := reXfrmBox.FindSubmatch(sp); xm != nil {
					x, _ := strconv.ParseFloat(string(xm[1]), 64)
					y, _ := strconv.ParseFloat(string(xm[2]), 64)
					cx, _ := strconv.ParseFloat(string(xm[3]), 64)
					cy, _ := strconv.ParseFloat(string(xm[4]), 64)
					slot.LeftPt = math.Round(x/12700.0*10) / 10
					slot.TopPt = math.Round(y/12700.0*10) / 10
					slot.WidthPt = math.Round(cx/12700.0*10) / 10
					slot.HeightPt = math.Round(cy/12700.0*10) / 10
				}
				lp.Slots = append(lp.Slots, slot)
			}
			geom.Layouts = append(geom.Layouts, lp)
			bk.Layouts = appendUnique(bk.Layouts, lp.Name)
		}
		if strings.HasPrefix(name, "ppt/slides/slide") && strings.HasSuffix(name, ".xml") {
			geom.SlideCount++
			if m := reBgSrgb.FindSubmatch(data); m != nil {
				bgHex := "#" + strings.ToUpper(string(m[1]))
				if relativeLuminance(bgHex) < 0.08 && darkBgCandidate == "" {
					darkBgCandidate = bgHex
				}
			}
			for _, cm := range reAnySrgb.FindAllSubmatch(data, -1) {
				colorCounts["#"+strings.ToUpper(string(cm[1]))]++
			}
			for _, fm := range reAnyTypeface.FindAllSubmatch(data, -1) {
				fontCounts[strings.TrimSpace(string(fm[1]))]++
			}
			// Extract text after joining split runs per paragraph so split {{placeholders}} are discovered too!
			for _, tok := range extractJoinedPlaceholders(data, ".pptx") {
				recordSlot(tok, name, fmt.Sprintf("Slide %d", geom.SlideCount))
			}
		}
		if (strings.HasPrefix(name, "ppt/notesSlides/") || strings.HasPrefix(name, "ppt/charts/chart")) && strings.HasSuffix(name, ".xml") {
			for _, tok := range rePlaceholder.FindAllString(string(data), -1) {
				recordSlot(tok, name, filepath.Base(name))
			}
		}
	}

	if darkBgCandidate != "" {
		bk.Palette.DarkGround = darkBgCandidate
	}
	// Empirical font role detection for serif/mono faces used on slides (since OOXML theme1.xml only stores majorFont & minorFont!).
	for f := range fontCounts {
		low := strings.ToLower(f)
		switch {
		case strings.Contains(low, "mono") || strings.Contains(low, "consolas") || strings.Contains(low, "cascadia") || strings.Contains(low, "menlo") || strings.Contains(low, "courier"):
			bk.Fonts.Mono = f
		case strings.Contains(low, "serif") || strings.Contains(low, "georgia") || strings.Contains(low, "cambria") || strings.Contains(low, "garamond") || strings.Contains(low, "times"):
			bk.Fonts.Serif = f
		}
	}

	bk.MasterGeometry = geom
	bk.Notes = appendUnique(bk.Notes, fmt.Sprintf("Audited PPTX geometry: %.0f×%.0f pt (%s), %d master(s), %d layout(s), %d slide(s)",
		geom.WidthPt, geom.HeightPt, geom.AspectRatio, geom.MasterCount, len(geom.Layouts), geom.SlideCount))
}

func classifyLayoutSlot(phType, name string) string {
	low := strings.ToLower(name)
	switch {
	case strings.Contains(low, "kicker") || strings.Contains(low, "eyebrow"):
		return "kicker"
	case phType == "title" || phType == "ctrTitle":
		return "headline"
	case phType == "subTitle":
		return "subtitle"
	case phType == "pic" || strings.Contains(low, "visual") || strings.Contains(low, "image"):
		return "visual"
	case phType == "chart" || strings.Contains(low, "chart"):
		return "chart"
	case phType == "tbl" || strings.Contains(low, "table"):
		return "table"
	case phType == "ftr":
		return "footer"
	case phType == "sldNum":
		return "slide_number"
	}
	return "body"
}

var (
	reWordStyleBlock = regexp.MustCompile(`(?s)<w:style\b([^>]*)>(.*?)</w:style>`)
	reWordStyleID    = regexp.MustCompile(`\bw:styleId="([^"]+)"`)
	reWordStyleName  = regexp.MustCompile(`<w:name\b[^>]*\bw:val="([^"]+)"`)
	reWordFontAscii  = regexp.MustCompile(`<w:rFonts\b[^>]*\bw:ascii="([^"]+)"`)
	reWordSz         = regexp.MustCompile(`<w:sz\b[^>]*\bw:val="(\d+)"`)
	reWordColor      = regexp.MustCompile(`<w:color\b[^>]*\bw:val="([0-9A-Fa-f]{6})"`)
	reWordSpcBefore  = regexp.MustCompile(`<w:spacing\b[^>]*\bw:before="(\d+)"`)
	reWordSpcAfter   = regexp.MustCompile(`<w:spacing\b[^>]*\bw:after="(\d+)"`)
	reWordPgSz       = regexp.MustCompile(`<w:pgSz\b([^>]*)/?>`)
	reWordPgMar      = regexp.MustCompile(`<w:pgMar\b([^>]*)/?>`)
	reWordSDTAlias   = regexp.MustCompile(`<w:(?:alias|tag)\b[^>]*\bw:val="([^"]+)"`)
)

func profileDOCX(parts map[string][]byte, bk *BrandKit, recordSlot func(tok, part, loc string)) {
	wp := &WordTemplateProfile{
		PageWidthPt:  612,
		PageHeightPt: 792,
		Orientation:  "portrait",
		MarginsPt:    map[string]float64{},
	}

	if stBytes, ok := parts["word/styles.xml"]; ok {
		for _, m := range reWordStyleBlock.FindAllSubmatch(stBytes, -1) {
			attrs, inner := string(m[1]), string(m[2])
			idM := reWordStyleID.FindStringSubmatch(attrs)
			if idM == nil {
				continue
			}
			sid := idM[1]
			bk.Styles = appendUnique(bk.Styles, sid)

			tp := TypeRoleProfile{StyleID: sid, Role: sid}
			if nm := reWordStyleName.FindStringSubmatch(inner); nm != nil {
				tp.Role = nm[1]
			}
			if fm := reWordFontAscii.FindStringSubmatch(inner); fm != nil {
				tp.Font = fm[1]
				low := strings.ToLower(tp.Font)
				if strings.Contains(low, "mono") || strings.Contains(low, "consolas") {
					bk.Fonts.Mono = tp.Font
				} else if strings.Contains(low, "serif") || strings.Contains(low, "georgia") {
					bk.Fonts.Serif = tp.Font
				} else if strings.EqualFold(sid, "Heading1") || strings.EqualFold(sid, "Title") {
					bk.Fonts.Display = tp.Font
				} else if strings.EqualFold(sid, "Normal") {
					bk.Fonts.Body = tp.Font
				}
			}
			if sm := reWordSz.FindStringSubmatch(inner); sm != nil {
				hp, _ := strconv.ParseFloat(sm[1], 64)
				tp.SizePt = hp / 2.0
			}
			tp.Bold = strings.Contains(inner, "<w:b/>") || strings.Contains(inner, `<w:b w:val="1"`)
			tp.Italic = strings.Contains(inner, "<w:i/>") || strings.Contains(inner, `<w:i w:val="1"`)
			tp.BottomBorder = strings.Contains(inner, "<w:bottom ")
			if cm := reWordColor.FindStringSubmatch(inner); cm != nil {
				tp.ColorHex = "#" + strings.ToUpper(cm[1])
				if strings.EqualFold(sid, "Heading1") && bk.Palette.AccentDeep == PresetRawFallback().AccentDeep {
					bk.Palette.AccentDeep = tp.ColorHex
				}
				if strings.EqualFold(sid, "Heading2") && bk.Palette.Accent == PresetRawFallback().Accent {
					bk.Palette.Accent = tp.ColorHex
				}
			}
			if bm := reWordSpcBefore.FindStringSubmatch(inner); bm != nil {
				tw, _ := strconv.ParseFloat(bm[1], 64)
				tp.SpaceBefore = tw / 20.0
			}
			if am := reWordSpcAfter.FindStringSubmatch(inner); am != nil {
				tw, _ := strconv.ParseFloat(am[1], 64)
				tp.SpaceAfter = tw / 20.0
			}
			wp.Styles = append(wp.Styles, tp)
			bk.TypographyScale = append(bk.TypographyScale, tp)
		}
	}

	if docBytes, ok := parts["word/document.xml"]; ok {
		s := string(docBytes)
		if pm := reWordPgSz.FindStringSubmatch(s); pm != nil {
			if wm := regexp.MustCompile(`\bw:w="(\d+)"`).FindStringSubmatch(pm[1]); wm != nil {
				v, _ := strconv.ParseFloat(wm[1], 64)
				wp.PageWidthPt = v / 20.0
			}
			if hm := regexp.MustCompile(`\bw:h="(\d+)"`).FindStringSubmatch(pm[1]); hm != nil {
				v, _ := strconv.ParseFloat(hm[1], 64)
				wp.PageHeightPt = v / 20.0
			}
			if wp.PageWidthPt > wp.PageHeightPt {
				wp.Orientation = "landscape"
			}
		}
		if mm := reWordPgMar.FindStringSubmatch(s); mm != nil {
			for _, side := range []string{"top", "right", "bottom", "left"} {
				if sm := regexp.MustCompile(`\bw:` + side + `="(\d+)"`).FindStringSubmatch(mm[1]); sm != nil {
					v, _ := strconv.ParseFloat(sm[1], 64)
					wp.MarginsPt[side] = v / 20.0
				}
			}
		}
		for _, sm := range reWordSDTAlias.FindAllStringSubmatch(s, -1) {
			wp.ContentControls = appendUnique(wp.ContentControls, sm[1])
		}
		if strings.Contains(s, `<w:insideV w:val="none"`) {
			wp.TableBorderGrammar = "editorial-horizontal-hairline"
		} else if strings.Contains(s, "<w:tbl") {
			wp.TableBorderGrammar = "standard-grid"
		}
		for _, tok := range extractJoinedPlaceholders(docBytes, ".docx") {
			recordSlot(tok, "word/document.xml", "Document Body")
		}
	}

	for name, data := range parts {
		if strings.HasPrefix(name, "word/header") && strings.HasSuffix(name, ".xml") {
			wp.HeaderCount++
			for _, tok := range extractJoinedPlaceholders(data, ".docx") {
				recordSlot(tok, name, "Document Header")
			}
		}
		if strings.HasPrefix(name, "word/footer") && strings.HasSuffix(name, ".xml") {
			wp.FooterCount++
			for _, tok := range extractJoinedPlaceholders(data, ".docx") {
				recordSlot(tok, name, "Document Footer")
			}
		}
	}

	bk.WordProfile = wp
	bk.Notes = appendUnique(bk.Notes, fmt.Sprintf("Audited DOCX profile: %.0f×%.0f pt (%s), %d style(s), %d header(s), %d footer(s)",
		wp.PageWidthPt, wp.PageHeightPt, wp.Orientation, len(wp.Styles), wp.HeaderCount, wp.FooterCount))
}

func profileXLSX(parts map[string][]byte, rawZip []byte, bk *BrandKit, recordSlot func(tok, part, loc string)) {
	xp := &ExcelTemplateProfile{}
	if f, err := excelize.OpenReader(bytes.NewReader(rawZip)); err == nil {
		defer f.Close()
		xp.Sheets = f.GetSheetList()
		for _, dn := range f.GetDefinedName() {
			if !strings.HasPrefix(dn.Name, "_xlnm.") {
				xp.DefinedNames = appendUnique(xp.DefinedNames, dn.Name)
			}
		}
		for _, sh := range xp.Sheets {
			rows, _ := f.GetRows(sh)
			for rIdx, row := range rows {
				for cIdx, val := range row {
					for _, tok := range rePlaceholder.FindAllString(val, -1) {
						cell, _ := excelize.CoordinatesToCellName(cIdx+1, rIdx+1)
						recordSlot(tok, "xl/worksheets/"+sh, sh+"!"+cell)
					}
				}
			}
		}
	}

	if st, ok := parts["xl/styles.xml"]; ok {
		s := string(st)
		for _, m := range regexp.MustCompile(`formatCode="([^"]+)"`).FindAllStringSubmatch(s, -1) {
			fc := htmlUnescapeSimple(strings.ReplaceAll(m[1], "&quot;", `"`))
			if xp.CurrencyFormat == "" && (strings.Contains(fc, "GH₵") || strings.Contains(fc, "£") || strings.Contains(fc, "$") || strings.Contains(fc, "€")) {
				xp.CurrencyFormat = fc
			}
			if xp.PercentFormat == "" && strings.Contains(fc, "%") {
				xp.PercentFormat = fc
			}
			if xp.MultipleFormat == "" && strings.Contains(fc, "x") {
				xp.MultipleFormat = fc
			}
		}
		// Empirical xl/styles.xml fill & font census: real corporate .xlsx templates frequently keep stock Office
		// xl/theme/theme1.xml (#5B9BD5 / Calibri) while encoding the actual company palette & typography in cell styles.
		isStockOfficeTheme := strings.EqualFold(bk.Palette.Accent, "#5B9BD5") || bk.Palette.Accent == ""
		for _, fm := range regexp.MustCompile(`<fgColor\b[^>]*\brgb="([0-9A-Fa-f]{6,8})"`).FindAllStringSubmatch(s, -1) {
			rawRGB := strings.ToUpper(fm[1])
			if len(rawRGB) == 8 {
				rawRGB = rawRGB[2:] // strip ARGB alpha prefix
			}
			hexClr := "#" + rawRGB
			lum := relativeLuminance(hexClr)
			if lum < 0.08 && (bk.Palette.DarkGround == "" || strings.EqualFold(bk.Palette.DarkGround, "#0F172A") || isStockOfficeTheme) {
				bk.Palette.DarkGround = hexClr
				bk.Palette.AccentDeep = hexClr
			} else if lum >= 0.04 && lum <= 0.45 && isStockOfficeTheme {
				cr, cg, cb := ParseHexRGB(hexClr)
				r, g, b := int(cr), int(cg), int(cb)
				mx := max(r, max(g, b))
				mn := min(r, min(g, b))
				if mx > 0 && float64(mx-mn)/float64(mx) > 0.35 {
					bk.Palette.Accent = hexClr
					isStockOfficeTheme = false
				}
			} else if lum >= 0.88 && lum < 0.99 && (bk.Palette.Surface == "" || strings.EqualFold(bk.Palette.Surface, "#F8FAFC")) {
				cr, cg, cb := ParseHexRGB(hexClr)
				r, g, b := int(cr), int(cg), int(cb)
				if max(r, max(g, b))-min(r, min(g, b)) >= 4 {
					bk.Palette.Surface = hexClr
				}
			}
		}
		for _, nm := range regexp.MustCompile(`<font>.*?<name\b[^>]*\bval="([^"]+)"`).FindAllStringSubmatch(s, -1) {
			fn := strings.TrimSpace(nm[1])
			if fn == "" || strings.EqualFold(fn, "Calibri") || strings.EqualFold(fn, "Calibri Light") {
				continue
			}
			if bk.Fonts.Body == "" || strings.EqualFold(bk.Fonts.Body, "Calibri") {
				bk.Fonts.Body = fn
			}
			if bk.Fonts.Display == "" || strings.EqualFold(bk.Fonts.Display, "Calibri") || strings.EqualFold(bk.Fonts.Display, "Calibri Light") {
				bk.Fonts.Display = fn
			}
		}
	}
	for name, data := range parts {
		if strings.HasPrefix(name, "xl/worksheets/sheet") && strings.HasSuffix(name, ".xml") {
			s := string(data)
			if strings.Contains(s, `showGridLines="0"`) {
				xp.GridlinesHidden = true
			}
			if strings.Contains(s, `state="frozen"`) {
				xp.FrozenSheets = appendUnique(xp.FrozenSheets, filepath.Base(name))
			}
		}
	}
	bk.ExcelProfile = xp
	bk.Notes = appendUnique(bk.Notes, fmt.Sprintf("Audited XLSX profile: %d sheet(s), %d defined name(s), gridlinesHidden=%v",
		len(xp.Sheets), len(xp.DefinedNames), xp.GridlinesHidden))
}

func extractJoinedPlaceholders(xmlData []byte, ext string) []string {
	var out []string
	seen := map[string]bool{}
	rePara, reRun := reParaDOCX, reRunDOCX
	if ext == ".pptx" {
		rePara, reRun = reParaPPTX, reRunPPTX
	}
	for _, para := range rePara.FindAllString(string(xmlData), -1) {
		var full strings.Builder
		for _, m := range reRun.FindAllStringSubmatch(para, -1) {
			full.WriteString(unescapeXML(m[2]))
		}
		for _, tok := range rePlaceholder.FindAllString(full.String(), -1) {
			if !seen[tok] {
				seen[tok] = true
				out = append(out, tok)
			}
		}
	}
	return out
}

func inferSlotType(key string) string {
	k := strings.ToLower(key)
	switch {
	case strings.Contains(k, "company") || strings.Contains(k, "client") || strings.Contains(k, "merchant"):
		return "company"
	case strings.Contains(k, "quarter") || strings.Contains(k, "period") || strings.Contains(k, "year"):
		return "period"
	case strings.Contains(k, "date"):
		return "date"
	case strings.Contains(k, "author") || strings.Contains(k, "owner") || strings.Contains(k, "prepared"):
		return "author"
	case strings.Contains(k, "pct") || strings.Contains(k, "margin") || strings.Contains(k, "delta") || strings.Contains(k, "var"):
		return "percent_or_delta"
	case strings.Contains(k, "value") || strings.Contains(k, "arr") || strings.Contains(k, "rev") || strings.Contains(k, "prior") || strings.Contains(k, "curr") || strings.Contains(k, "total") || strings.Contains(k, "price"):
		return "metric_or_currency"
	case strings.Contains(k, "title") || strings.Contains(k, "headline"):
		return "headline"
	default:
		return "narrative"
	}
}

func parseOOXMLTheme(data []byte, source string, bk *BrandKit) (int, int) {
	palHits, fontHits := 0, 0
	extractSlotColor := func(tag string) string {
		re := regexp.MustCompile(`(?s)<a:` + tag + `[^>]*>.*?(?:<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"|<a:sysClr\b[^>]*\blastClr="([0-9A-Fa-f]{6})").*?</a:` + tag + `>`)
		if m := re.FindSubmatch(data); m != nil {
			if len(m[1]) == 6 {
				return "#" + strings.ToUpper(string(m[1]))
			}
			if len(m[2]) == 6 {
				return "#" + strings.ToUpper(string(m[2]))
			}
		}
		return ""
	}
	rec := func(tok, val, slot string) {
		bk.Provenance = append(bk.Provenance, TokenProvenance{
			Token: tok, Value: val, Source: fmt.Sprintf("%s (%s)", source, slot), Confidence: 0.94,
		})
		palHits++
	}
	if c := extractSlotColor("dk1"); c != "" {
		bk.Palette.Ink = c
		bk.Palette.DarkGround = c
		rec("palette.ink", c, "a:dk1")
	}
	if c := extractSlotColor("lt1"); c != "" {
		bk.Palette.Ground = c
		bk.Palette.InkOnDark = c
		rec("palette.ground", c, "a:lt1")
	}
	if c := extractSlotColor("dk2"); c != "" {
		bk.Palette.AccentDeep = c
		rec("palette.accentDeep", c, "a:dk2")
	}
	if c := extractSlotColor("lt2"); c != "" {
		bk.Palette.Surface = c
		rec("palette.surface", c, "a:lt2")
	}
	if c := extractSlotColor("accent1"); c != "" {
		bk.Palette.Accent = c
		bk.Palette.InputBlue = c
		rec("palette.accent", c, "a:accent1")
	}
	if c := extractSlotColor("accent2"); c != "" {
		bk.Palette.CrossGreen = c
		rec("palette.crossGreen", c, "a:accent2")
	}
	if c := extractSlotColor("accent3"); c != "" {
		bk.Palette.WarnAmber = c
		rec("palette.warnAmber", c, "a:accent3")
	}
	if c := extractSlotColor("accent4"); c != "" {
		bk.Palette.ErrRed = c
		rec("palette.errRed", c, "a:accent4")
	}
	if c := extractSlotColor("accent5"); c != "" {
		bk.Palette.AccentSoft = c
		rec("palette.accentSoft", c, "a:accent5")
	}
	if c := extractSlotColor("accent6"); c != "" {
		bk.Palette.InkMuted = c
		rec("palette.inkMuted", c, "a:accent6")
	}

	extractFont := func(tag string) string {
		re := regexp.MustCompile(`(?s)<a:` + tag + `[^>]*>.*?<a:latin\b[^>]*\btypeface="([^"]+)"`)
		if m := re.FindSubmatch(data); m != nil {
			f := strings.TrimSpace(string(m[1]))
			if f != "" && !strings.HasPrefix(f, "+") {
				return f
			}
		}
		return ""
	}
	if f := extractFont("majorFont"); f != "" {
		bk.Fonts.Display = f
		bk.Provenance = append(bk.Provenance, TokenProvenance{Token: "fonts.display", Value: f, Source: source + " (a:majorFont)", Confidence: 0.95})
		fontHits++
	}
	if f := extractFont("minorFont"); f != "" {
		bk.Fonts.Body = f
		bk.Provenance = append(bk.Provenance, TokenProvenance{Token: "fonts.body", Value: f, Source: source + " (a:minorFont)", Confidence: 0.95})
		fontHits++
	}
	return palHits, fontHits
}

func appendUnique(slice []string, item string) []string {
	if item == "" || slices.Contains(slice, item) {
		return slice
	}
	return append(slice, item)
}

// FillTemplate clones src to dst and substitutes every {{key}} or [[key]] in vars,
// preserving 100% of masters, styles, logos, and run formatting.
func FillTemplate(src, dst string, vars map[string]string, overwrite bool) (int, error) {
	rep, err := FillTemplateDetailed(src, dst, vars, overwrite)
	if err != nil {
		return 0, err
	}
	return rep.ReplacedCount, nil
}

// FillTemplateDetailed performs template placeholder substitution across .pptx,
// .docx, and .xlsx — including automatic numeric coercion & formula cache
// recalculation for .xlsx templates — and reports unfilled remaining slots.
func FillTemplateDetailed(src, dst string, vars map[string]string, overwrite bool) (*FillReport, error) {
	if !overwrite {
		if _, err := os.Stat(dst); err == nil {
			return nil, fmt.Errorf("%s already exists; pass overwrite=true to replace it", dst)
		}
	}
	if err := os.MkdirAll(filepath.Dir(dst), 0o755); err != nil {
		return nil, err
	}

	repls := make(map[string]string, len(vars))
	for k, v := range vars {
		clean := strings.TrimSpace(k)
		clean = strings.TrimSuffix(strings.TrimPrefix(clean, "{{"), "}}")
		clean = strings.TrimSuffix(strings.TrimPrefix(clean, "[["), "]]")
		clean = strings.TrimSpace(clean)
		if clean != "" {
			repls[strings.ToLower(clean)] = v
		}
	}

	ext := strings.ToLower(filepath.Ext(src))
	if ext == ".xlsx" || ext == ".xlsm" || ext == ".xltx" {
		return fillExcelTemplate(src, dst, repls)
	}

	raw, err := os.ReadFile(src)
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
	if err != nil {
		return nil, err
	}

	isTextPart := func(name string) bool {
		switch ext {
		case ".pptx", ".pptm", ".potx", ".ppsx":
			return (strings.HasPrefix(name, "ppt/slides/slide") ||
				strings.HasPrefix(name, "ppt/notesSlides/notesSlide") ||
				strings.HasPrefix(name, "ppt/slideLayouts/slideLayout") ||
				strings.HasPrefix(name, "ppt/charts/chart")) && strings.HasSuffix(name, ".xml")
		case ".docx", ".dotx":
			return (name == "word/document.xml" ||
				name == "docProps/core.xml" ||
				strings.HasPrefix(name, "word/header") ||
				strings.HasPrefix(name, "word/footer")) && strings.HasSuffix(name, ".xml")
		}
		return false
	}

	// If converting .potx -> .pptx or .dotx -> .docx, update [Content_Types].xml main content type!
	fixContentType := func(data []byte) []byte {
		s := string(data)
		if ext == ".potx" && strings.EqualFold(filepath.Ext(dst), ".pptx") {
			s = strings.ReplaceAll(s, "presentationml.template.main+xml", "presentationml.presentation.main+xml")
		} else if ext == ".dotx" && strings.EqualFold(filepath.Ext(dst), ".docx") {
			s = strings.ReplaceAll(s, "wordprocessingml.template.main+xml", "wordprocessingml.document.main+xml")
		}
		return []byte(s)
	}

	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	rep := &FillReport{}
	matchedSet := map[string]bool{}
	unfilledSet := map[string]bool{}

	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			return nil, err
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			return nil, err
		}
		name := strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")
		if name == "[Content_Types].xml" {
			data = fixContentType(data)
		} else if isTextPart(name) {
			var n int
			data, n = replaceTemplatePlaceholdersTracked(data, ext, name, repls, matchedSet, unfilledSet)
			rep.ReplacedCount += n
		}
		w, err := zw.Create(f.Name)
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(data); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	for k := range matchedSet {
		rep.MatchedKeys = append(rep.MatchedKeys, k)
	}
	for k := range unfilledSet {
		rep.UnfilledPlaceholders = append(rep.UnfilledPlaceholders, k)
	}
	slices.Sort(rep.MatchedKeys)
	slices.Sort(rep.UnfilledPlaceholders)

	if err := atomicWriteBytes(dst, out.Bytes()); err != nil {
		return nil, err
	}
	return rep, nil
}

func fillExcelTemplate(src, dst string, repls map[string]string) (*FillReport, error) {
	f, err := excelize.OpenFile(src)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	rep := &FillReport{}
	matchedSet := map[string]bool{}
	unfilledSet := map[string]bool{}

	applyStr := func(s string) (string, int) {
		n := 0
		out := rePlaceholder.ReplaceAllStringFunc(s, func(tok string) string {
			inner := strings.TrimSpace(tok[2 : len(tok)-2])
			low := strings.ToLower(inner)
			val, ok := repls[low]
			if !ok {
				unfilledSet[tok] = true
				return tok
			}
			matchedSet[low] = true
			n++
			if inner == strings.ToUpper(inner) && inner != strings.ToLower(inner) {
				return strings.ToUpper(val)
			}
			return val
		})
		return out, n
	}

	for _, sh := range f.GetSheetList() {
		rows, err := f.GetRows(sh, excelize.Options{RawCellValue: true})
		if err != nil {
			continue
		}
		for rIdx, row := range rows {
			for cIdx, val := range row {
				if !strings.Contains(val, "{{") && !strings.Contains(val, "[[") {
					continue
				}
				cell, _ := excelize.CoordinatesToCellName(cIdx+1, rIdx+1)
				if formula, _ := f.GetCellFormula(sh, cell); formula != "" {
					continue
				}
				updated, n := applyStr(val)
				if n == 0 {
					continue
				}
				rep.ReplacedCount += n
				// Coerce standalone numeric values into real Excel numbers so downstream SUM/formulas recalculate!
				cleanNum := strings.ReplaceAll(strings.TrimSpace(updated), ",", "")
				if num, err := strconv.ParseFloat(cleanNum, 64); err == nil && cleanNum != "" {
					_ = f.SetCellValue(sh, cell, num)
					rep.CoercedNumericCells++
				} else {
					_ = f.SetCellValue(sh, cell, updated)
				}
			}
		}
	}

	// Evaluate every formula cell via excelize's pure-Go engine and inject cached <v> values into
	// worksheet XML so QuickLook, SharePoint, Google Sheets, and excel_render show live totals immediately.
	cachedBySheet := map[string]map[string]string{}
	for _, sh := range f.GetSheetList() {
		sMap := map[string]string{}
		rows, err := f.Rows(sh)
		if err != nil {
			continue
		}
		rNum := 0
		for rows.Next() {
			rNum++
			cols, _ := rows.Columns(excelize.Options{RawCellValue: true})
			for cIdx := 0; cIdx < len(cols)+4; cIdx++ {
				cell, _ := excelize.CoordinatesToCellName(cIdx+1, rNum)
				if formula, _ := f.GetCellFormula(sh, cell); formula != "" {
					if val, cErr := f.CalcCellValue(sh, cell, excelize.Options{RawCellValue: true}); cErr == nil && val != "" {
						sMap[cell] = val
					}
				}
			}
		}
		_ = rows.Close()
		if len(sMap) > 0 {
			cachedBySheet[sh] = sMap
		}
	}

	for k := range matchedSet {
		rep.MatchedKeys = append(rep.MatchedKeys, k)
	}
	for k := range unfilledSet {
		rep.UnfilledPlaceholders = append(rep.UnfilledPlaceholders, k)
	}
	slices.Sort(rep.MatchedKeys)
	slices.Sort(rep.UnfilledPlaceholders)

	var rawOut bytes.Buffer
	if err := f.Write(&rawOut); err != nil {
		return nil, err
	}
	patchedZip, err := injectXLSXCachedValues(rawOut.Bytes(), cachedBySheet)
	if err != nil {
		patchedZip = rawOut.Bytes()
	}
	if err := atomicWriteBytes(dst, patchedZip); err != nil {
		return nil, err
	}
	return rep, nil
}

var (
	reXLSXCell    = regexp.MustCompile(`(?s)<c\b[^>]*>.*?</c>`)
	reXLSXCellRef = regexp.MustCompile(`\br="([A-Z]+\d+)"`)
	reXLSXCellT   = regexp.MustCompile(`\bt="[^"]*"`)
	reXLSXValTag  = regexp.MustCompile(`(?s)<v>.*?</v>|<v/>`)
)

func injectXLSXCachedValues(zipBytes []byte, bySheet map[string]map[string]string) ([]byte, error) {
	if len(bySheet) == 0 {
		return zipBytes, nil
	}
	zr, err := zip.NewReader(bytes.NewReader(zipBytes), int64(len(zipBytes)))
	if err != nil {
		return nil, err
	}
	readPart := func(target string) []byte {
		for _, zf := range zr.File {
			if strings.TrimPrefix(strings.ReplaceAll(zf.Name, "\\", "/"), "/") == target {
				rc, oErr := zf.Open()
				if oErr != nil {
					return nil
				}
				b, _ := io.ReadAll(rc)
				rc.Close()
				return b
			}
		}
		return nil
	}
	var rels struct {
		Items []struct {
			ID     string `xml:"Id,attr"`
			Target string `xml:"Target,attr"`
		} `xml:"Relationship"`
	}
	_ = xml.Unmarshal(readPart("xl/_rels/workbook.xml.rels"), &rels)
	idToTarget := map[string]string{}
	for _, r := range rels.Items {
		t := strings.TrimPrefix(strings.ReplaceAll(r.Target, "\\", "/"), "/")
		if !strings.HasPrefix(t, "xl/") {
			t = "xl/" + strings.TrimPrefix(t, "./")
		}
		idToTarget[r.ID] = t
	}
	var wb struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			RID  string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	_ = xml.Unmarshal(readPart("xl/workbook.xml"), &wb)
	byPart := map[string]map[string]string{}
	for _, s := range wb.Sheets {
		if part, ok := idToTarget[s.RID]; ok {
			if m, has := bySheet[s.Name]; has {
				byPart[part] = m
			}
		}
	}
	if len(byPart) == 0 {
		return zipBytes, nil
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		rc, oErr := zf.Open()
		if oErr != nil {
			return nil, oErr
		}
		data, rErr := io.ReadAll(rc)
		rc.Close()
		if rErr != nil {
			return nil, rErr
		}
		norm := strings.TrimPrefix(strings.ReplaceAll(zf.Name, "\\", "/"), "/")
		if vals, ok := byPart[norm]; ok {
			data = []byte(reXLSXCell.ReplaceAllStringFunc(string(data), func(cell string) string {
				if !strings.Contains(cell, "<f") {
					return cell
				}
				m := reXLSXCellRef.FindStringSubmatch(cell)
				if m == nil {
					return cell
				}
				vStr, exists := vals[m[1]]
				if !exists {
					return cell
				}
				gt := strings.IndexByte(cell, '>')
				if gt < 0 {
					return cell
				}
				openTag := reXLSXCellT.ReplaceAllString(cell[:gt+1], "")
				body := cell[gt+1:]
				if _, fErr := strconv.ParseFloat(vStr, 64); fErr != nil {
					openTag = openTag[:len(openTag)-1] + ` t="str">`
				}
				vTag := "<v>" + escapeXML(vStr) + "</v>"
				if reXLSXValTag.MatchString(body) {
					body = reXLSXValTag.ReplaceAllString(body, vTag)
				} else if endIdx := strings.LastIndex(body, "</c>"); endIdx >= 0 {
					body = body[:endIdx] + vTag + body[endIdx:]
				}
				return openTag + body
			}))
		}
		w, cErr := zw.Create(zf.Name)
		if cErr != nil {
			return nil, cErr
		}
		if _, wErr := w.Write(data); wErr != nil {
			return nil, wErr
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

func atomicWriteBytes(dst string, data []byte) error {
	tmp, err := os.CreateTemp(filepath.Dir(dst), "."+strings.TrimSuffix(filepath.Base(dst), filepath.Ext(dst))+"-*"+filepath.Ext(dst))
	if err != nil {
		return err
	}
	tmpPath := tmp.Name()
	if _, err := tmp.Write(data); err != nil {
		tmp.Close()
		os.Remove(tmpPath)
		return err
	}
	if err := tmp.Close(); err != nil {
		os.Remove(tmpPath)
		return err
	}
	if err := os.Rename(tmpPath, dst); err != nil {
		os.Remove(tmpPath)
		return os.WriteFile(dst, data, 0o644)
	}
	return nil
}

var (
	reParaPPTX  = regexp.MustCompile(`(?s)<a:p(?:\s[^>]*)?>.*?</a:p>`)
	reRunPPTX   = regexp.MustCompile(`(?s)(<a:t(?:\s[^>]*)?>)(.*?)(</a:t>)`)
	reParaDOCX  = regexp.MustCompile(`(?s)<w:p(?:\s[^>]*)?>.*?</w:p>`)
	reRunDOCX   = regexp.MustCompile(`(?s)(<w:t(?:\s[^>]*)?>)(.*?)(</w:t>)`)
	reChartText = regexp.MustCompile(`(?s)(<c:v(?:\s[^>]*)?>)(.*?)(</c:v>)`)
	reCoreText  = regexp.MustCompile(`(?s)(<dc:title(?:\s[^>]*)?>)(.*?)(</dc:title>)`)
)

func replaceTemplatePlaceholdersTracked(data []byte, ext, partName string, repls map[string]string, matched, unfilled map[string]bool) ([]byte, int) {
	count := 0
	apply := func(s string) (string, int) {
		n := 0
		out := rePlaceholder.ReplaceAllStringFunc(s, func(tok string) string {
			inner := strings.TrimSpace(tok[2 : len(tok)-2])
			low := strings.ToLower(inner)
			val, ok := repls[low]
			if !ok {
				unfilled[tok] = true
				return tok
			}
			matched[low] = true
			n++
			if inner == strings.ToUpper(inner) && inner != strings.ToLower(inner) {
				return strings.ToUpper(val)
			}
			return val
		})
		return out, n
	}

	if partName == "docProps/core.xml" {
		out := reCoreText.ReplaceAllStringFunc(string(data), func(tag string) string {
			m := reCoreText.FindStringSubmatch(tag)
			if m == nil {
				return tag
			}
			rep, n := apply(unescapeXML(m[2]))
			count += n
			return m[1] + escapeXML(rep) + m[3]
		})
		return []byte(out), count
	}

	sData := string(data)
	if strings.HasPrefix(partName, "ppt/charts/chart") {
		sData = reChartText.ReplaceAllStringFunc(sData, func(tag string) string {
			m := reChartText.FindStringSubmatch(tag)
			if m == nil {
				return tag
			}
			rep, n := apply(unescapeXML(m[2]))
			count += n
			return m[1] + escapeXML(rep) + m[3]
		})
	}

	rePara, reRun := reParaDOCX, reRunDOCX
	if ext == ".pptx" || ext == ".pptm" || ext == ".potx" || ext == ".ppsx" || strings.HasPrefix(partName, "ppt/") {
		rePara, reRun = reParaPPTX, reRunPPTX
	}

	out := rePara.ReplaceAllStringFunc(sData, func(para string) string {
		subs := reRun.FindAllStringSubmatchIndex(para, -1)
		if len(subs) == 0 {
			return para
		}
		// Check whether cross-run concatenation is needed first by testing individual runs.
		changed := false
		var b strings.Builder
		last := 0
		for _, loc := range subs {
			inner := unescapeXML(para[loc[4]:loc[5]])
			if rep, n := apply(inner); n > 0 {
				changed = true
				count += n
				b.WriteString(para[last:loc[4]])
				b.WriteString(escapeXML(rep))
				last = loc[5]
			}
		}
		if changed {
			b.WriteString(para[last:])
			return b.String()
		}
		if len(subs) < 2 {
			return para
		}
		var full strings.Builder
		for _, loc := range subs {
			full.WriteString(unescapeXML(para[loc[4]:loc[5]]))
		}
		rep, n := apply(full.String())
		if n == 0 {
			return para
		}
		count += n
		var rebuilt strings.Builder
		pos := 0
		for i, loc := range subs {
			rebuilt.WriteString(para[pos:loc[4]])
			if i == 0 {
				rebuilt.WriteString(escapeXML(rep))
			}
			pos = loc[5]
		}
		rebuilt.WriteString(para[pos:])
		return rebuilt.String()
	})
	return []byte(out), count
}

func escapeXML(s string) string {
	var b bytes.Buffer
	_ = xml.EscapeText(&b, []byte(s))
	return b.String()
}

func unescapeXML(s string) string {
	var out string
	dec := xml.NewDecoder(strings.NewReader("<x>" + s + "</x>"))
	if err := dec.Decode(&out); err != nil {
		return s
	}
	return out
}
