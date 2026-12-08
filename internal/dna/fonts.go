package dna

import (
	"os"
	"path/filepath"
	"runtime"
	"sort"
	"strings"
	"sync"

	"golang.org/x/image/font/sfnt"
)

// FontFace is one installed font file face.
type FontFace struct {
	Family string // name ID 1 (legacy family, what Office shows: "Segoe UI Semibold")
	Style  string // name ID 2 ("Regular", "Bold", "Italic", "Bold Italic")
	Path   string
	Index  int
}

// FontChoice records how one typographic role was resolved for Office use:
// the brand's own face, the fallback chain the brand itself declared, and the
// first face in that chain that is actually installed.
type FontChoice struct {
	Role      string   `json:"role"`
	Brand     string   `json:"brand"`              // the face the brand asks for
	Stack     []string `json:"stack,omitempty"`    // full declared fallback chain
	Office    string   `json:"office"`             // what templates should name
	Installed bool     `json:"brandInstalled"`     // is the brand face on this machine
	Why       string   `json:"resolution"`         // one line on how Office was chosen
	Weights   []int    `json:"weights,omitempty"`  // weights the brand loads (from a web font link)
	Evidence  []string `json:"evidence,omitempty"` // where the role was observed
}

var (
	fontOnce     sync.Once
	fontFaces    map[string][]FontFace // lower(family) -> faces
	fontOverride map[string][]FontFace
)

// SetInstalledFonts replaces the machine probe with a fixed list of family
// names (tests, or auditing for a different target machine). Pass nil to
// return to probing.
func SetInstalledFonts(families []string) {
	if families == nil {
		fontOverride = nil
		return
	}
	fontOverride = map[string][]FontFace{}
	for _, f := range families {
		fontOverride[strings.ToLower(f)] = []FontFace{{Family: f, Style: "Regular"}}
	}
}

func fontDirs() []string {
	home, _ := os.UserHomeDir()
	switch runtime.GOOS {
	case "windows":
		win := os.Getenv("WINDIR")
		if win == "" {
			win = `C:\Windows`
		}
		local := os.Getenv("LOCALAPPDATA")
		return []string{filepath.Join(win, "Fonts"), filepath.Join(local, "Microsoft", "Windows", "Fonts")}
	case "darwin":
		return []string{"/System/Library/Fonts", "/Library/Fonts", filepath.Join(home, "Library", "Fonts")}
	}
	return []string{"/usr/share/fonts", "/usr/local/share/fonts", filepath.Join(home, ".fonts"), filepath.Join(home, ".local", "share", "fonts")}
}

func installedFonts() map[string][]FontFace {
	if fontOverride != nil {
		return fontOverride
	}
	fontOnce.Do(func() {
		fontFaces = map[string][]FontFace{}
		add := func(family, style, p string, idx int) {
			if family == "" {
				return
			}
			k := strings.ToLower(family)
			fontFaces[k] = append(fontFaces[k], FontFace{Family: family, Style: style, Path: p, Index: idx})
		}
		var buf sfnt.Buffer
		for _, dir := range fontDirs() {
			_ = filepath.WalkDir(dir, func(p string, d os.DirEntry, err error) error {
				if err != nil || d.IsDir() {
					return nil
				}
				ext := strings.ToLower(filepath.Ext(p))
				if ext != ".ttf" && ext != ".otf" && ext != ".ttc" {
					return nil
				}
				data, err := os.ReadFile(p)
				if err != nil {
					return nil
				}
				coll, err := sfnt.ParseCollection(data)
				if err != nil {
					return nil
				}
				for i := 0; i < coll.NumFonts(); i++ {
					f, err := coll.Font(i)
					if err != nil {
						continue
					}
					fam, _ := f.Name(&buf, sfnt.NameIDFamily)
					sty, _ := f.Name(&buf, sfnt.NameIDSubfamily)
					add(fam, sty, p, i)
					if tf, _ := f.Name(&buf, sfnt.NameIDTypographicFamily); tf != "" && tf != fam {
						ts, _ := f.Name(&buf, sfnt.NameIDTypographicSubfamily)
						add(tf, ts, p, i)
					}
				}
				return nil
			})
		}
		// Office "cloud fonts" are fetched on demand into a per-user cache and
		// are usable by Office even though Windows does not list them.
		if runtime.GOOS == "windows" {
			cloud := filepath.Join(os.Getenv("LOCALAPPDATA"), "Microsoft", "FontCache", "4", "CloudFonts")
			if entries, err := os.ReadDir(cloud); err == nil {
				for _, e := range entries {
					if e.IsDir() {
						k := strings.ToLower(e.Name())
						if _, ok := fontFaces[k]; !ok {
							fontFaces[k] = []FontFace{{Family: e.Name(), Style: "Office cloud font"}}
						}
					}
				}
			}
		}
	})
	return fontFaces
}

// FontInstalled reports whether family is available on this machine.
func FontInstalled(family string) bool {
	_, ok := installedFonts()[strings.ToLower(strings.TrimSpace(family))]
	return ok
}

// FontFile returns the font file for family in the given style, falling back
// to the family's regular face. ok is false when the family is not installed
// as a file (cloud-only or missing).
func FontFile(family string, bold, italic bool) (FontFace, bool) {
	faces := installedFonts()[strings.ToLower(strings.TrimSpace(family))]
	want := "regular"
	switch {
	case bold && italic:
		want = "bold italic"
	case bold:
		want = "bold"
	case italic:
		want = "italic"
	}
	var regular *FontFace
	for i := range faces {
		if faces[i].Path == "" {
			continue
		}
		s := strings.ToLower(faces[i].Style)
		if s == want {
			return faces[i], true
		}
		if s == "regular" || regular == nil {
			regular = &faces[i]
		}
	}
	if regular != nil {
		return *regular, true
	}
	return FontFace{}, false
}

// genericFamilies expands CSS generic keywords into the faces Office users on
// each platform really have, best first.
var genericFamilies = map[string][]string{
	"system-ui":     {"Segoe UI", "Aptos", "Calibri", "Helvetica Neue", "Arial"},
	"ui-sans-serif": {"Segoe UI", "Aptos", "Calibri", "Helvetica Neue", "Arial"},
	"sans-serif":    {"Segoe UI", "Aptos", "Calibri", "Arial"},
	"serif":         {"Georgia", "Cambria", "Times New Roman"},
	"ui-serif":      {"Georgia", "Cambria", "Times New Roman"},
	"monospace":     {"Consolas", "Cascadia Mono", "Courier New"},
	"ui-monospace":  {"Consolas", "Cascadia Mono", "Courier New"},
}

// roleDefaults is the last-resort chain per role when a source declares none.
var roleDefaults = map[string][]string{
	"display": {"Segoe UI", "Aptos Display", "Calibri", "Arial"},
	"body":    {"Segoe UI", "Aptos", "Calibri", "Arial"},
	"serif":   {"Georgia", "Cambria", "Times New Roman"},
	"mono":    {"Consolas", "Cascadia Mono", "Courier New"},
}

// ResolveStack walks a declared font stack and picks the first face that is
// installed, expanding CSS generic keywords on the way. The brand face is
// always stack[0].
func ResolveStack(role string, stack []string) FontChoice {
	fc := FontChoice{Role: role, Stack: stack}
	if len(stack) == 0 {
		stack = roleDefaults[role]
		fc.Stack = stack
	}
	if len(stack) > 0 {
		fc.Brand = stack[0]
	}
	fc.Installed = fc.Brand != "" && FontInstalled(fc.Brand)
	if fc.Installed {
		fc.Office = fc.Brand
		fc.Why = "brand face is installed on this machine"
		return fc
	}
	tried := []string{}
	for i, name := range stack {
		if i == 0 {
			continue
		}
		if gen, ok := genericFamilies[strings.ToLower(name)]; ok {
			for _, g := range gen {
				if FontInstalled(g) {
					fc.Office = g
					fc.Why = "brand face \"" + fc.Brand + "\" is not installed; its own stack falls through " +
						strings.Join(append(tried, name), " > ") + ", and " + name + " resolves to " + g + " here"
					return fc
				}
			}
			tried = append(tried, name)
			continue
		}
		if FontInstalled(name) {
			fc.Office = name
			fc.Why = "brand face \"" + fc.Brand + "\" is not installed; \"" + name + "\" is the first installed face in its own stack"
			return fc
		}
		tried = append(tried, name)
	}
	for _, g := range roleDefaults[role] {
		if FontInstalled(g) {
			fc.Office = g
			fc.Why = "no face in the declared stack is installed; using the platform default for the " + role + " role"
			return fc
		}
	}
	fc.Office = fc.Brand
	fc.Why = "nothing in the stack is installed; Office will substitute at open time"
	return fc
}

// InstalledFamilies lists every installed family name, sorted.
func InstalledFamilies() []string {
	m := installedFonts()
	out := make([]string, 0, len(m))
	for _, faces := range m {
		out = append(out, faces[0].Family)
	}
	sort.Strings(out)
	return out
}

// GlyphCovered reports whether the installed face of family has a glyph for
// r. Unknown families report true: absence of evidence is not a defect.
func GlyphCovered(family string, bold, italic bool, r rune) bool {
	ff, ok := FontFile(family, bold, italic)
	if !ok {
		return true
	}
	data, err := os.ReadFile(ff.Path)
	if err != nil {
		return true
	}
	coll, err := sfnt.ParseCollection(data)
	if err != nil {
		return true
	}
	f, err := coll.Font(ff.Index)
	if err != nil {
		return true
	}
	var buf sfnt.Buffer
	idx, err := f.GlyphIndex(&buf, r)
	return err != nil || idx != 0
}
