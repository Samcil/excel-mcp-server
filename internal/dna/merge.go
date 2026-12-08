package dna

import (
	"archive/zip"
	"encoding/json"
	"fmt"
	"io"
	"math"
	"os"
	"path/filepath"
	"sort"
	"strings"

	"office-mcp/internal/brand"
)

// SchemaID identifies the brand.json produced by this package. The file is a
// superset of the v1 BrandKit: v1 readers see palette and fonts as before.
const SchemaID = "office-mcp/brand-dna/v2"

// LayoutBrief is the short form of a layout carried in the spec.
type LayoutBrief struct {
	Name  string   `json:"name"`
	Role  string   `json:"role"`
	Slots []string `json:"slots"`
	Dark  bool     `json:"dark,omitempty"`
}

// DeckSpec is the slide canvas the brand uses.
type DeckSpec struct {
	WidthEmu  int64         `json:"widthEmu"`
	HeightEmu int64         `json:"heightEmu"`
	Aspect    string        `json:"aspect"`
	Grid      Grid          `json:"grid"`
	Layouts   []LayoutBrief `json:"layouts,omitempty"`
	Source    string        `json:"source"`
}

// Spec is the portable brand specification: what a template builder needs.
type Spec struct {
	Schema  string        `json:"$schema"`
	Name    string        `json:"name"`
	Tagline string        `json:"tagline,omitempty"`
	Footer  string        `json:"footer,omitempty"`
	Palette brand.Palette `json:"palette"` // v1-compatible projection
	Fonts   brand.Fonts   `json:"fonts"`   // v1-compatible: the Office-resolved faces

	Colors     []ColorToken `json:"colors"`
	Type       []FontChoice `json:"type"`
	Scale      []TypeStep   `json:"scale,omitempty"`
	Deck       DeckSpec     `json:"deck"`
	Page       PageSetup    `json:"page"`
	Table      TableProfile `json:"table"`
	Logo       *Logo        `json:"logo,omitempty"`
	Voice      Voice        `json:"voice"`
	Facts      []string     `json:"facts,omitempty"`
	Links      []string     `json:"links,omitempty"`
	Restraint  []string     `json:"restraint,omitempty"` // observed design rules worth keeping
	Confidence float64      `json:"confidence"`
	Notes      []string     `json:"notes,omitempty"`
}

// Audit is the full result of a discovery run.
type Audit struct {
	Schema      string       `json:"$schema"`
	Sources     []string     `json:"sources"`
	Spec        Spec         `json:"spec"`
	Decks       []*DeckAudit `json:"decks,omitempty"`
	Docs        []*DocAudit  `json:"documents,omitempty"`
	Books       []*BookAudit `json:"workbooks,omitempty"`
	Web         *WebAudit    `json:"web,omitempty"`
	Diagnostics []Diagnostic `json:"diagnostics"`
}

// Options steer a discovery run.
type Options struct {
	Name      string // overrides the discovered brand name
	Footer    string
	ExportDir string // where logos are extracted; empty disables export
}

var (
	deckExt = map[string]bool{".pptx": true, ".potx": true, ".pptm": true, ".ppsx": true}
	docExt  = map[string]bool{".docx": true, ".dotx": true, ".docm": true}
	bookExt = map[string]bool{".xlsx": true, ".xltx": true, ".xlsm": true}
	webExt  = map[string]bool{".css": true, ".html": true, ".htm": true, ".js": true, ".mjs": true}
)

func knownExt(e string) bool { return deckExt[e] || docExt[e] || bookExt[e] || webExt[e] }

// expand turns directories and .zip archives into the brand-bearing files
// they contain. Zip members are extracted to a temporary directory.
func expand(inputs []string) (files []string, cleanup func(), err error) {
	var temps []string
	cleanup = func() {
		for _, t := range temps {
			os.RemoveAll(t)
		}
	}
	for _, in := range inputs {
		st, e := os.Stat(in)
		if e != nil {
			return nil, cleanup, e
		}
		switch {
		case st.IsDir():
			_ = filepath.WalkDir(in, func(p string, d os.DirEntry, err error) error {
				if err != nil {
					return nil
				}
				if d.IsDir() {
					if n := d.Name(); n == "node_modules" || n == ".git" || n == "dist" {
						return filepath.SkipDir
					}
					return nil
				}
				if knownExt(strings.ToLower(filepath.Ext(p))) && !strings.HasPrefix(d.Name(), "~$") {
					files = append(files, p)
				}
				return nil
			})
		case strings.EqualFold(filepath.Ext(in), ".zip"):
			zr, e := zip.OpenReader(in)
			if e != nil {
				return nil, cleanup, e
			}
			tmp, e := os.MkdirTemp("", "dna-zip-")
			if e != nil {
				zr.Close()
				return nil, cleanup, e
			}
			temps = append(temps, tmp)
			for i, f := range zr.File {
				name := strings.ReplaceAll(f.Name, "\\", "/")
				ext := strings.ToLower(filepath.Ext(name))
				if f.FileInfo().IsDir() || !knownExt(ext) || strings.Contains(name, "node_modules/") || f.UncompressedSize64 > 64<<20 {
					continue
				}
				rc, e := f.Open()
				if e != nil {
					continue
				}
				// Flatten to a safe name: never trust archive paths.
				out := filepath.Join(tmp, fmt.Sprintf("%03d_%s", i, filepath.Base(name)))
				if w, e := os.Create(out); e == nil {
					_, _ = io.Copy(w, io.LimitReader(rc, 64<<20))
					w.Close()
					files = append(files, out)
				}
				rc.Close()
			}
			zr.Close()
		default:
			files = append(files, in)
		}
	}
	sort.Strings(files)
	return files, cleanup, nil
}

type vote struct {
	hex      string
	weight   float64
	conf     float64
	evidence string
}

// Discover audits every source and synthesises one brand specification.
// Inputs may be Office files, CSS/HTML/JS files, directories, or .zip
// archives containing any of those.
func Discover(inputs []string, opts Options) (*Audit, error) {
	files, cleanup, err := expand(inputs)
	defer cleanup()
	if err != nil {
		return nil, err
	}
	if len(files) == 0 {
		return nil, fmt.Errorf("no brand sources found (expected .pptx/.potx, .docx/.dotx, .xlsx/.xltx, .css, .html, or a folder or .zip of them)")
	}
	a := &Audit{Schema: SchemaID}
	var web []string
	display := displayName
	for _, f := range files {
		ext := strings.ToLower(filepath.Ext(f))
		var diags []Diagnostic
		var err error
		switch {
		case deckExt[ext]:
			var d *DeckAudit
			if d, diags, err = AuditDeck(f, opts.ExportDir); err == nil {
				a.Decks = append(a.Decks, d)
			}
		case docExt[ext]:
			var d *DocAudit
			if d, diags, err = AuditDoc(f, opts.ExportDir); err == nil {
				a.Docs = append(a.Docs, d)
			}
		case bookExt[ext]:
			var b *BookAudit
			if b, diags, err = AuditBook(f, opts.ExportDir); err == nil {
				a.Books = append(a.Books, b)
			}
		case webExt[ext]:
			web = append(web, f)
			continue
		}
		if err != nil {
			a.Diagnostics = append(a.Diagnostics, Diagnostic{Level: "error", Code: "source.unreadable", Message: err.Error(), Source: display(f)})
			continue
		}
		a.Sources = append(a.Sources, display(f))
		a.Diagnostics = append(a.Diagnostics, diags...)
	}
	if len(web) > 0 {
		w, diags, err := AuditWeb(web, opts.ExportDir)
		if err != nil {
			return nil, err
		}
		a.Sources = append(a.Sources, w.Files...)
		a.Web = w
		a.Diagnostics = append(a.Diagnostics, diags...)
	}
	a.synthesise(opts)
	sort.SliceStable(a.Diagnostics, func(i, j int) bool {
		rank := map[string]int{"error": 0, "warn": 1, "info": 2}
		return rank[a.Diagnostics[i].Level] < rank[a.Diagnostics[j].Level]
	})
	return a, nil
}

func (a *Audit) diag(level, code, format string, args ...any) {
	a.Diagnostics = append(a.Diagnostics, Diagnostic{Level: level, Code: code, Message: fmt.Sprintf(format, args...), Source: "synthesis"})
}

func (a *Audit) synthesise(opts Options) {
	s := &a.Spec
	s.Schema = SchemaID
	votes := map[string][]vote{}
	put := func(role, hex string, weight, conf float64, evidence string) {
		if c, ok := ParseHex(hex); ok {
			votes[role] = append(votes[role], vote{c.Hex(), weight, conf, evidence})
		}
	}

	// --- Web tokens: the most explicit statement of a brand there is.
	if w := a.Web; w != nil {
		cands := w.hexVars()
		ev := func(c webColor) string { return fmt.Sprintf("--%s, referenced %dx in the stylesheets", c.name, c.uses) }
		exact := func(role string, conf float64, names ...string) {
			for _, n := range names {
				for _, c := range cands {
					if c.name == n {
						put(role, c.rgb.Hex(), 1, conf, ev(c))
						return
					}
				}
			}
		}
		exact("ground", 0.95, "white", "paper", "bg", "background", "ground", "canvas", "surface")
		exact("ink", 0.95, "ink", "text", "fg", "foreground")
		// A dark ground the brand names outright ("--night", "--bg-dark",
		// "--inverse") outranks one inferred from the accent's hue family.
		for _, c := range cands {
			named := false
			for _, k := range []string{"night", "midnight", "inverse", "dark"} {
				named = named || strings.Contains(c.name, k)
			}
			if named && c.rgb.Lum() < 0.06 && !strings.Contains(c.name, "ink") && !strings.Contains(c.name, "text") {
				put("darkGround", c.rgb.Hex(), 1.5, 0.92, ev(c)+"; named as the dark ground")
			}
		}
		status := func(role string, keys ...string) {
			var best *webColor
			for i, c := range cands {
				for _, k := range keys {
					if strings.Contains(c.name, k) && (best == nil || len(c.name) < len(best.name)) {
						best = &cands[i]
					}
				}
			}
			if best != nil {
				put(role, best.rgb.Hex(), 1, 0.9, ev(*best))
			}
		}
		status("positive", "green", "success", "positive")
		status("negative", "red", "error", "danger", "negative")
		status("warning", "amber", "warn", "yellow")
		isStatus := func(n string) bool {
			for _, k := range []string{"status", "green", "red", "amber", "success", "error", "warn", "danger"} {
				if strings.Contains(n, k) {
					return true
				}
			}
			return false
		}
		for _, c := range cands {
			if (strings.Contains(c.name, "muted") || strings.Contains(c.name, "subtle") || strings.Contains(c.name, "secondary")) && c.rgb.Chroma() < 0.25 {
				put("inkMuted", c.rgb.Hex(), 1, 0.9, ev(c))
			}
			if strings.Contains(c.name, "rule") || strings.Contains(c.name, "border") || strings.Contains(c.name, "hairline") {
				put("rule", c.rgb.Hex(), 1, 0.9, ev(c))
			}
		}
		// Accent: the chromatic colour the stylesheets lean on hardest.
		var accent *webColor
		best := 0.0
		for i, c := range cands {
			lum := c.rgb.Lum()
			if isStatus(c.name) || c.rgb.Chroma() < 0.3 || lum < 0.03 || lum > 0.45 {
				continue
			}
			score := float64(c.uses+1) * (0.5 + c.rgb.Chroma())
			for _, k := range []string{"accent", "brand", "primary", "signal"} {
				if strings.Contains(c.name, k) {
					score *= 1.6
				}
			}
			if score > best {
				best, accent = score, &cands[i]
			}
		}
		if accent != nil {
			put("accent", accent.rgb.Hex(), 1, 0.9, ev(*accent)+"; the most-used chromatic token")
			ah, _, _ := accent.rgb.HSL()
			var darker, lighter, tints []webColor
			for _, c := range cands {
				h, sat, _ := c.rgb.HSL()
				dh := math.Abs(h - ah)
				if dh > 180 {
					dh = 360 - dh
				}
				if isStatus(c.name) || c.name == accent.name || dh > 28 || sat < 0.2 {
					continue
				}
				switch lum := c.rgb.Lum(); {
				case lum < accent.rgb.Lum():
					if c.rgb.Chroma() < 0.15 {
						continue // a tinted near-black is an ink, not a member of the accent family
					}
					darker = append(darker, c)
				case lum > 0.8:
					tints = append(tints, c)
				default:
					lighter = append(lighter, c)
				}
			}
			sort.Slice(darker, func(i, j int) bool { return darker[i].rgb.Lum() < darker[j].rgb.Lum() })
			if n := len(darker); n > 0 {
				put("darkGround", darker[0].rgb.Hex(), 1, 0.85, ev(darker[0])+"; darkest member of the accent hue family")
				deep := darker[min(1, n-1)]
				for _, c := range darker {
					if strings.Contains(c.name, "deep") {
						deep = c
					}
				}
				put("accentDeep", deep.rgb.Hex(), 1, 0.85, ev(deep)+"; a darker member of the accent hue family")
			}
			sort.Slice(lighter, func(i, j int) bool { return lighter[i].uses > lighter[j].uses })
			if len(lighter) > 0 {
				put("accentSoft", lighter[0].rgb.Hex(), 1, 0.8, ev(lighter[0])+"; lighter member of the accent hue family")
			}
			sort.Slice(tints, func(i, j int) bool { return tints[i].rgb.Lum() > tints[j].rgb.Lum() })
			if len(tints) > 0 {
				put("surface", tints[0].rgb.Hex(), 1, 0.85, ev(tints[0])+"; lightest tint of the accent hue")
			}
			if len(tints) > 1 {
				put("surfaceAlt", tints[1].rgb.Hex(), 1, 0.85, ev(tints[1])+"; second tint of the accent hue")
			}
			// A light, saturated literal in the accent hue is what the site
			// uses for small text on its dark rooms.
			for _, u := range w.Literals {
				c, _ := ParseHex(u.Value)
				h, sat, _ := c.HSL()
				if math.Abs(h-ah) <= 28 && sat > 0.5 && c.Lum() > 0.4 && c.Lum() < 0.8 {
					put("accentOnDark", c.Hex(), 1, 0.75, fmt.Sprintf("literal %s written %dx in rules and markup, on dark surfaces", u.Value, u.Count))
					break
				}
			}
		}
	}

	// --- Office sources vote with their themes and, more heavily, with what
	// they actually use.
	chromaTop := func(use []Usage) (string, int) {
		for _, u := range use {
			if c, ok := ParseHex(u.Value); ok && c.Chroma() >= 0.3 && c.Lum() < 0.5 && c.Lum() > 0.02 {
				return u.Value, u.Count
			}
		}
		return "", 0
	}
	for _, d := range a.Decks {
		if len(d.Masters) == 0 {
			continue
		}
		th, src := d.Masters[0].Theme, filepath.Base(d.Path)
		put("ground", th.Colors["lt1"], 0.8, 0.85, src+" theme lt1")
		put("ink", th.Colors["dk1"], 0.8, 0.85, src+" theme dk1")
		if c, ok := ParseHex(th.Colors["lt2"]); ok && c.Lum() > 0.75 {
			put("surface", c.Hex(), 0.6, 0.6, src+" theme lt2")
		}
		if hx, n := chromaTop(d.ColorUse); hx != "" {
			put("accent", hx, 0.8, 0.8, fmt.Sprintf("%s: most-used chromatic colour (%dx)", src, n))
		} else {
			put("accent", th.Colors["accent1"], 0.5, 0.6, src+" theme accent1")
		}
		if c, ok := ParseHex(th.Colors["dk2"]); ok && c.Lum() < 0.12 && c.Chroma() > 0.1 {
			put("accentDeep", c.Hex(), 0.6, 0.65, src+" theme dk2")
		}
		for _, l := range d.Masters[0].Layouts {
			if l.Dark {
				put("darkGround", l.Background, 0.8, 0.8, fmt.Sprintf("%s: background of layout %q", src, l.Name))
			}
		}
	}
	for _, d := range a.Docs {
		src := filepath.Base(d.Path)
		put("ground", d.Theme.Colors["lt1"], 0.5, 0.7, src+" theme lt1")
		for _, sp := range d.Styles {
			switch sp.Role {
			case "body":
				if sp.Text.Color != "" {
					put("ink", sp.Text.Color, 0.7, 0.8, src+" body style colour")
				}
			case "heading1":
				if c, ok := ParseHex(sp.Text.Color); ok && c.Chroma() >= 0.3 {
					put("accent", c.Hex(), 0.7, 0.75, src+" Heading 1 colour")
				}
			}
		}
		for _, t := range d.Tables {
			if c, ok := ParseHex(t.HeaderFill); ok && t.Uses > 0 && c.Lum() < 0.3 {
				put("accentDeep", c.Hex(), 0.5, 0.6, src+" table header fill")
			}
		}
	}
	for _, b := range a.Books {
		src := filepath.Base(b.Path)
		if c, ok := ParseHex(b.HeaderFill); ok && c.Lum() < 0.3 {
			put("accentDeep", c.Hex(), 0.6, 0.65, src+" header row fill")
		}
		for _, cv := range b.Conventions {
			if cv.Name == "hard-coded inputs" {
				if i := strings.Index(cv.Rule, "#"); i >= 0 && i+7 <= len(cv.Rule) {
					put("input", cv.Rule[i:i+7], 0.9, cv.Confidence, src+": "+cv.Evidence)
				}
			}
		}
		put("accent", b.Theme.Colors["accent1"], 0.3, 0.5, src+" theme accent1")
	}

	// Tally.
	chosen := map[string]RGB{}
	roles := make([]string, 0, len(votes))
	for r := range votes {
		roles = append(roles, r)
	}
	order := []string{"ground", "surface", "surfaceAlt", "rule", "ink", "inkMuted", "accent", "accentDeep", "accentSoft", "darkGround", "inkOnDark", "accentOnDark", "positive", "warning", "negative", "input"}
	rank := map[string]int{}
	for i, r := range order {
		rank[r] = i
	}
	sort.Slice(roles, func(i, j int) bool { return rank[roles[i]] < rank[roles[j]] })
	for _, role := range roles {
		groups := map[string]*ColorToken{}
		weights := map[string]float64{}
		total := 0.0
		for _, v := range votes[role] {
			key := v.hex
			for k := range groups {
				a1, _ := ParseHex(k)
				b1, _ := ParseHex(v.hex)
				if Dist(a1, b1) < 10 {
					key = k
				}
			}
			g := groups[key]
			if g == nil {
				g = &ColorToken{Role: role, Hex: key}
				groups[key] = g
			}
			g.Evidence = append(g.Evidence, v.evidence)
			g.Confidence = math.Max(g.Confidence, v.conf)
			weights[key] += v.weight
			total += v.weight
		}
		var win *ColorToken
		for k, g := range groups {
			if win == nil || weights[k] > weights[win.Hex] || (weights[k] == weights[win.Hex] && k < win.Hex) {
				win = g
			}
		}
		share := weights[win.Hex] / total
		win.Confidence = math.Min(0.99, win.Confidence+0.03*float64(len(win.Evidence)-1))
		if share < 0.6 && len(groups) > 1 {
			win.Confidence *= 0.8
			var alts []string
			for k := range groups {
				if k != win.Hex {
					alts = append(alts, k)
				}
			}
			sort.Strings(alts)
			a.diag("warn", "brand.color-conflict", "sources disagree on %s: chose %s (%.0f%% of the weight) over %s", role, win.Hex, share*100, strings.Join(alts, ", "))
		}
		win.Confidence = round(win.Confidence, 2)
		c, _ := ParseHex(win.Hex)
		chosen[role] = c
		s.Colors = append(s.Colors, *win)
	}
	derive := func(role string, c RGB, how string) {
		if _, ok := chosen[role]; ok {
			return
		}
		chosen[role] = c
		s.Colors = append(s.Colors, ColorToken{Role: role, Hex: c.Hex(), Confidence: 0.4, Evidence: []string{"derived: " + how}})
	}
	white, black := RGB{255, 255, 255}, RGB{15, 23, 42}
	derive("ground", white, "no source declares a ground; white assumed")
	derive("ink", black, "no source declares an ink; near-black assumed")
	derive("accent", RGB{30, 64, 175}, "no chromatic colour found in any source")
	acc, ground, ink := chosen["accent"], chosen["ground"], chosen["ink"]
	derive("accentDeep", acc.Mix(RGB{0, 0, 0}, 0.45), "accent darkened 45%")
	derive("darkGround", chosen["accentDeep"].Mix(RGB{0, 0, 0}, 0.3), "accentDeep darkened 30%")
	derive("accentSoft", acc.Mix(white, 0.35), "accent lightened 35%")
	derive("surface", ground.Mix(acc, 0.05), "ground tinted 5% toward the accent")
	derive("surfaceAlt", ground.Mix(acc, 0.11), "ground tinted 11% toward the accent")
	derive("rule", chosen["surfaceAlt"].Mix(acc, 0.12), "surfaceAlt nudged 12% toward the accent so a hairline holds on tinted panels")
	derive("inkMuted", ink.Mix(ground, 0.35), "ink mixed 35% toward the ground")
	derive("inkOnDark", white, "white on the dark ground")
	derive("accentOnDark", acc.Mix(white, 0.6), "accent lightened 60% for small text on the dark ground")
	derive("positive", RGB{22, 163, 74}, "conventional green")
	derive("warning", RGB{217, 119, 6}, "conventional amber")
	derive("negative", RGB{220, 38, 38}, "conventional red")
	if acc.HueName() == "blue" {
		derive("input", acc, "accent is blue, which is the modelling convention for inputs")
	} else {
		derive("input", RGB{29, 78, 216}, "modelling convention: inputs in blue")
	}
	for i := range s.Colors {
		c, _ := ParseHex(s.Colors[i].Hex)
		on := ground
		if s.Colors[i].Role == "inkOnDark" || s.Colors[i].Role == "accentOnDark" {
			on = chosen["darkGround"]
		}
		s.Colors[i].Contrast = round(Contrast(c, on), 2)
	}
	sort.SliceStable(s.Colors, func(i, j int) bool { return rank[s.Colors[i].Role] < rank[s.Colors[j].Role] })
	hexOf := func(role string) string { return chosen[role].Hex() }
	s.Palette = brand.Palette{
		Ground: hexOf("ground"), Surface: hexOf("surface"), SurfaceAlt: hexOf("surfaceAlt"), DarkGround: hexOf("darkGround"),
		Ink: hexOf("ink"), InkMuted: hexOf("inkMuted"), InkOnDark: hexOf("inkOnDark"), MutedOnDark: hexOf("accentOnDark"),
		Accent: hexOf("accent"), AccentDeep: hexOf("accentDeep"), AccentSoft: hexOf("accentSoft"), Rule: hexOf("rule"),
		InputBlue: hexOf("input"), CrossGreen: hexOf("positive"), WarnAmber: hexOf("warning"), ErrRed: hexOf("negative"),
	}

	// --- Typography.
	type fvote struct {
		stack    []string
		weight   float64
		evidence string
	}
	fv := map[string][]fvote{}
	putFont := func(role string, stack []string, weight float64, evidence string) {
		if len(stack) > 0 && stack[0] != "" {
			fv[role] = append(fv[role], fvote{stack, weight, evidence})
		}
	}
	if w := a.Web; w != nil {
		for role, st := range w.FontStacks {
			putFont(role, st, 1, "CSS font stack")
		}
	}
	classify := func(f string) string {
		low := strings.ToLower(f)
		switch {
		case strings.Contains(low, "mono") || strings.Contains(low, "consolas") || strings.Contains(low, "courier") || strings.Contains(low, "code"):
			return "mono"
		case strings.Contains(low, "serif") && !strings.Contains(low, "sans"), strings.Contains(low, "georgia"), strings.Contains(low, "times"),
			strings.Contains(low, "cambria"), strings.Contains(low, "garamond"), strings.Contains(low, "sitka"), strings.Contains(low, "constantia"), strings.Contains(low, "baskerville"):
			return "serif"
		}
		return ""
	}
	for _, d := range a.Decks {
		if len(d.Masters) == 0 {
			continue
		}
		src := filepath.Base(d.Path)
		putFont("display", []string{d.Masters[0].Theme.MajorFont}, 0.8, src+" theme heading font")
		putFont("body", []string{d.Masters[0].Theme.MinorFont}, 0.8, src+" theme body font")
		for _, u := range d.FontUse {
			if r := classify(u.Value); r != "" {
				putFont(r, []string{u.Value}, 0.7, fmt.Sprintf("%s: used %dx", src, u.Count))
			}
		}
	}
	for _, d := range a.Docs {
		src := filepath.Base(d.Path)
		for _, sp := range d.Styles {
			switch sp.Role {
			case "heading1", "title":
				putFont("display", []string{sp.Text.Font}, 0.7, src+" "+sp.Name+" style")
			case "body":
				putFont("body", []string{sp.Text.Font}, 0.7, src+" body style")
			}
			if r := classify(sp.Text.Font); r != "" && sp.Uses > 0 {
				putFont(r, []string{sp.Text.Font}, 0.6, src+" "+sp.Name+" style")
			}
		}
	}
	for _, b := range a.Books {
		putFont("body", []string{b.BodyFont}, 0.4, filepath.Base(b.Path)+" cell font")
	}
	for _, role := range []string{"display", "body", "serif", "mono"} {
		vs := fv[role]
		if len(vs) == 0 && role == "body" && len(fv["display"]) > 0 {
			vs = []fvote{{fv["display"][0].stack, 0.5, "no separate body face declared; the display face sets body text too"}}
		}
		tally := map[string]float64{}
		for _, v := range vs {
			tally[strings.ToLower(v.stack[0])] += v.weight
		}
		var win *fvote
		for i := range vs {
			if win == nil || tally[strings.ToLower(vs[i].stack[0])] > tally[strings.ToLower(win.stack[0])] {
				win = &vs[i]
			}
		}
		var fc FontChoice
		if win == nil {
			fc = ResolveStack(role, nil)
			fc.Why = "no source declares a " + role + " face; " + fc.Why
			if role == "serif" || role == "mono" {
				a.diag("info", "brand.font-role-missing", "no %s face found in any source; %s is proposed so the template still has a three-family grammar", role, fc.Office)
			}
		} else {
			fc = ResolveStack(role, win.stack)
			for _, v := range vs {
				if strings.EqualFold(v.stack[0], win.stack[0]) {
					fc.Evidence = append(fc.Evidence, v.evidence)
				} else {
					a.diag("warn", "brand.font-conflict", "sources disagree on the %s face: %q (chosen) against %q (%s)", role, win.stack[0], v.stack[0], v.evidence)
				}
			}
			if a.Web != nil {
				fc.Weights = a.Web.Weights[fc.Brand]
			}
			if !fc.Installed && fc.Office != fc.Brand && !(role == "body" && len(s.Type) > 0 && s.Type[0].Brand == fc.Brand) {
				a.diag("warn", "font.brand-not-installed", "%s face %q is not installed; templates name %q instead (%s)", role, fc.Brand, fc.Office, fc.Why)
			}
		}
		s.Type = append(s.Type, fc)
	}
	office := func(role string) string {
		for _, t := range s.Type {
			if t.Role == role {
				return t.Office
			}
		}
		return ""
	}
	s.Fonts = brand.Fonts{Display: office("display"), Body: office("body"), Serif: office("serif"), Mono: office("mono")}

	// --- Scale.
	if a.Web != nil && len(a.Web.Scale) > 0 {
		s.Scale = a.Web.Scale
	} else {
		for _, d := range a.Decks {
			if len(d.Masters) > 0 && d.Masters[0].Title.SizePt > 0 {
				s.Scale = append(s.Scale, TypeStep{Role: "slide-title", Family: "display", SlidePt: d.Masters[0].Title.SizePt, Source: filepath.Base(d.Path) + " master title"})
				if len(d.Masters[0].Body) > 0 {
					s.Scale = append(s.Scale, TypeStep{Role: "slide-body", Family: "body", SlidePt: d.Masters[0].Body[0].SizePt, Source: filepath.Base(d.Path) + " master body level 1"})
				}
				break
			}
		}
		for _, d := range a.Docs {
			for _, sp := range d.Styles {
				if sp.Role == "title" || sp.Role == "heading1" || sp.Role == "heading2" || sp.Role == "body" {
					s.Scale = append(s.Scale, TypeStep{Role: "page-" + sp.Role, Family: "display", PagePt: sp.Text.SizePt, LineHeight: sp.LineHeight, Source: filepath.Base(d.Path) + " " + sp.Name})
				}
			}
			break
		}
	}

	// --- Canvas, page, table.
	s.Deck = DeckSpec{WidthEmu: 12192000, HeightEmu: 6858000, Aspect: "16:9", Source: "default 16:9; no deck among the sources",
		Grid: Grid{MarginLeft: 0.055, MarginRight: 0.055, MarginTop: 0.09, MarginBottom: 0.08, Columns: 12, Gutter: 0.0165}}
	for _, d := range a.Decks {
		if len(d.Masters) == 0 {
			continue
		}
		s.Deck = DeckSpec{WidthEmu: d.SlideW, HeightEmu: d.SlideH, Aspect: d.Aspect, Grid: d.Grid, Source: filepath.Base(d.Path)}
		for _, l := range d.Masters[0].Layouts {
			lb := LayoutBrief{Name: l.Name, Role: l.Role, Dark: l.Dark}
			for _, sl := range l.Slots {
				lb.Slots = append(lb.Slots, sl.Name)
			}
			s.Deck.Layouts = append(s.Deck.Layouts, lb)
		}
		break
	}
	s.Page = PageSetup{WidthPt: 595.3, HeightPt: 841.9, Paper: "A4", Orientation: "portrait", Columns: 1,
		MarginTop: 72, MarginBottom: 72, MarginLeft: 76.5, MarginRight: 76.5, TextWidthPt: 442.3}
	for _, d := range a.Docs {
		if d.Page.WidthPt > 0 {
			s.Page = d.Page
			break
		}
	}
	s.Table = TableProfile{Style: "derived: editorial rules", HeaderInk: hexOf("inkMuted"), HeaderBold: true, RuleColor: hexOf("rule"), NumericRight: true}
	for _, d := range a.Docs {
		for _, t := range d.Tables {
			if t.Uses > 0 {
				s.Table = t
				break
			}
		}
	}

	// --- Identity.
	var logos []Logo
	for _, d := range a.Decks {
		logos = append(logos, d.Logos...)
	}
	for _, d := range a.Docs {
		logos = append(logos, d.Logos...)
	}
	for _, b := range a.Books {
		logos = append(logos, b.Logos...)
	}
	if a.Web != nil {
		logos = append(logos, a.Web.Logos...)
	}
	logos = mergeLogos(logos)
	if len(logos) > 0 {
		s.Logo = &logos[0]
	} else {
		a.diag("warn", "brand.no-logo", "no logo or mark found in any source; supply one or the kit will set the name in type")
	}
	if a.Web != nil {
		s.Name, s.Voice, s.Facts, s.Links = a.Web.Brand, a.Web.Voice, a.Web.Facts, a.Web.Links
		if len(a.Web.Voice.Taglines) > 0 {
			s.Tagline = a.Web.Voice.Taglines[0]
		}
		if a.Web.Shadows <= 6 {
			s.Restraint = append(s.Restraint, "shadows are rare and reserved for physical objects, not cards")
		}
		if len(a.Web.Radii) > 0 {
			s.Restraint = append(s.Restraint, "corner radius in use: "+a.Web.Radii[0].Value)
		}
		for _, st := range a.Web.Scale {
			if st.Transform == "uppercase" && st.Family == "mono" {
				s.Restraint = append(s.Restraint, fmt.Sprintf("labels are monospace, uppercase, tracked %+.2fem", st.TrackingEm))
				break
			}
		}
		for _, st := range a.Web.Scale {
			if st.MaxPx >= 200 {
				continue
			}
			if st.TrackingEm < -0.02 && st.Weight >= 700 && st.LineHeight > 0 {
				s.Restraint = append(s.Restraint, fmt.Sprintf("display type is heavy (%d), tight (%+.3fem) and close-leaded (%.2f)", st.Weight, st.TrackingEm, st.LineHeight))
				break
			}
		}
		for _, st := range a.Web.Scale {
			if st.MaxPx >= 200 {
				s.Restraint = append(s.Restraint, fmt.Sprintf("an oversized glyph (%s, up to %.0f px) is used as a faint background watermark", st.Role, st.MaxPx))
				break
			}
		}
		if len(a.Web.FontStacks["serif"]) > 0 {
			s.Restraint = append(s.Restraint, "the serif appears only as an italic accent inside headlines and for quotes")
		}
	}
	// A fallback face that lacks the brand's currency sign would silently
	// swap fonts mid-line in every price, so say where it is safe to use.
	if cur := []rune(strings.TrimLeft(s.Voice.Currency, "ABCDEFGHIJKLMNOPQRSTUVWXYZ ")); len(cur) > 0 {
		for _, fc := range s.Type {
			if !GlyphCovered(fc.Office, false, fc.Role == "serif", cur[0]) {
				a.diag("warn", "font.glyph-missing", "%s (%s role) has no %q glyph: prices set in it would fall back to another face", fc.Office, fc.Role, string(cur[0]))
				s.Restraint = append(s.Restraint, fmt.Sprintf("never set %s amounts in the %s face (%s has no %s glyph); use the body or mono face for money", s.Voice.Currency, fc.Role, fc.Office, string(cur[0])))
			}
		}
	}
	if s.Voice.Words < 40 {
		for _, d := range a.Docs {
			if d.Voice.Words > s.Voice.Words {
				s.Voice = d.Voice
			}
		}
	}
	if opts.Name != "" {
		s.Name = opts.Name
	}
	if s.Name == "" {
		// Office files carry the organisation in their Company property; a
		// file name is the last resort.
		tally := counter{}
		var paths []string
		for _, d := range a.Decks {
			paths = append(paths, d.Path)
		}
		for _, d := range a.Docs {
			paths = append(paths, d.Path)
		}
		for _, b := range a.Books {
			paths = append(paths, b.Path)
		}
		for _, p := range paths {
			if c := companyProperty(p); c != "" {
				tally[c]++
			}
		}
		if top := tally.ranked(1); len(top) > 0 {
			s.Name = top[0].Value
			a.diag("info", "brand.name-from-company-property", "brand name taken from the Company property of the Office files: %q", s.Name)
		}
	}
	if s.Name == "" {
		for _, src := range a.Sources {
			s.Name = strings.TrimSuffix(src, filepath.Ext(src))
			break
		}
		a.diag("info", "brand.name-from-filename", "brand name taken from a file name: %q", s.Name)
	}
	s.Footer = opts.Footer
	if s.Footer == "" {
		s.Footer = s.Name
		if s.Tagline != "" {
			s.Footer += "  ·  " + s.Tagline
		}
	}

	// --- Checks on the synthesised system.
	if c := Contrast(ink, ground); c < 7 {
		a.diag("warn", "brand.contrast-ink", "ink on ground is %.1f:1; body text wants 7:1 or better", c)
	}
	if c := Contrast(acc, ground); c < 4.5 {
		a.diag("warn", "brand.contrast-accent", "accent on ground is %.1f:1, below AA for text; keep it for display sizes, rules and fills", c)
	}
	if c := Contrast(chosen["accentOnDark"], chosen["darkGround"]); c < 4.5 {
		a.diag("warn", "brand.contrast-on-dark", "accentOnDark on the dark ground is %.1f:1; small labels on dark need 4.5:1", c)
	}
	if len(a.Decks)+len(a.Docs)+len(a.Books) == 0 {
		a.diag("info", "brand.no-office-source", "no Office file among the sources: slide layouts, Word styles and workbook conventions will be created from the web system, not discovered")
	}
	conf, n := 0.0, 0
	for _, c := range s.Colors {
		switch c.Role {
		case "ground", "ink", "accent", "accentDeep", "darkGround", "surface":
			conf += c.Confidence
			n++
		}
	}
	for _, t := range s.Type {
		if len(t.Evidence) > 0 {
			conf += 0.9
		} else {
			conf += 0.4
		}
		n++
	}
	if s.Logo != nil {
		conf += s.Logo.Score
	} else {
		conf += 0.2
	}
	s.Confidence = round(conf/float64(n+1), 2)
	s.Notes = []string{fmt.Sprintf("Synthesised from %d source file(s) by office-mcp brand DNA discovery", len(a.Sources))}
}

// displayName is the name a source is reported under: the base name, without
// the ordinal prefix given to members extracted from a .zip.
func displayName(p string) string {
	b := filepath.Base(p)
	if len(b) > 4 && b[3] == '_' && strings.Contains(p, "dna-zip-") {
		return b[4:]
	}
	return b
}

// Kit projects the spec onto the v1 BrandKit used by the existing writers.
func (s Spec) Kit() brand.BrandKit {
	bk := brand.BrandKit{Name: s.Name, Footer: s.Footer, Palette: s.Palette, Fonts: s.Fonts, Notes: s.Notes}
	for _, l := range s.Deck.Layouts {
		bk.Layouts = append(bk.Layouts, l.Name)
	}
	bk.Normalize()
	return bk
}

// Color returns the hex of a role, or "" when the spec has none.
func (s Spec) Color(role string) string {
	for _, c := range s.Colors {
		if c.Role == role {
			return c.Hex
		}
	}
	return ""
}

// Font returns the resolution for a typographic role.
func (s Spec) Font(role string) FontChoice {
	for _, t := range s.Type {
		if t.Role == role {
			return t
		}
	}
	return ResolveStack(role, nil)
}

// SaveSpec writes brand.json.
func SaveSpec(path string, s Spec) error {
	data, err := json.MarshalIndent(s, "", "  ")
	if err != nil {
		return err
	}
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		return err
	}
	return os.WriteFile(path, append(data, '\n'), 0o644)
}

// LoadSpec reads a brand.json written by SaveSpec. A v1 BrandKit file loads
// too: its palette and fonts are lifted into roles with modest confidence.
func LoadSpec(path string) (Spec, error) {
	raw, err := os.ReadFile(path)
	if err != nil {
		return Spec{}, err
	}
	var s Spec
	if err := json.Unmarshal(raw, &s); err != nil {
		return Spec{}, fmt.Errorf("parse %s: %w", filepath.Base(path), err)
	}
	if len(s.Colors) == 0 {
		p := s.Palette
		for _, kv := range [][2]string{{"ground", p.Ground}, {"surface", p.Surface}, {"surfaceAlt", p.SurfaceAlt}, {"rule", p.Rule}, {"ink", p.Ink},
			{"inkMuted", p.InkMuted}, {"accent", p.Accent}, {"accentDeep", p.AccentDeep}, {"accentSoft", p.AccentSoft}, {"darkGround", p.DarkGround},
			{"inkOnDark", p.InkOnDark}, {"accentOnDark", p.MutedOnDark}, {"positive", p.CrossGreen}, {"warning", p.WarnAmber}, {"negative", p.ErrRed}, {"input", p.InputBlue}} {
			if c, ok := ParseHex(kv[1]); ok {
				s.Colors = append(s.Colors, ColorToken{Role: kv[0], Hex: c.Hex(), Confidence: 0.7, Evidence: []string{"v1 brand kit"}})
			}
		}
	}
	if len(s.Type) == 0 {
		for _, kv := range [][2]string{{"display", s.Fonts.Display}, {"body", s.Fonts.Body}, {"serif", s.Fonts.Serif}, {"mono", s.Fonts.Mono}} {
			var stack []string
			if kv[1] != "" {
				stack = []string{kv[1]}
			}
			s.Type = append(s.Type, ResolveStack(kv[0], stack))
		}
	}
	if s.Deck.WidthEmu == 0 {
		s.Deck = DeckSpec{WidthEmu: 12192000, HeightEmu: 6858000, Aspect: "16:9",
			Grid: Grid{MarginLeft: 0.055, MarginRight: 0.055, MarginTop: 0.09, MarginBottom: 0.08, Columns: 12, Gutter: 0.0165}}
	}
	if s.Page.WidthPt == 0 {
		s.Page = PageSetup{WidthPt: 595.3, HeightPt: 841.9, Paper: "A4", Orientation: "portrait", Columns: 1,
			MarginTop: 72, MarginBottom: 72, MarginLeft: 76.5, MarginRight: 76.5, TextWidthPt: 442.3}
	}
	return s, nil
}

// companyProperty reads the Company extended property of an Office package.
// Placeholder values that ship in stock templates are ignored.
func companyProperty(path string) string {
	pkg, err := OpenPkg(path)
	if err != nil {
		return ""
	}
	n := pkg.XML("docProps/app.xml")
	if n == nil {
		return ""
	}
	c := strings.TrimSpace(n.TextOf("Company"))
	switch strings.ToLower(c) {
	case "", "microsoft", "microsoft corporation", "company", "company name", "your company", "your company name":
		return ""
	}
	return c
}
