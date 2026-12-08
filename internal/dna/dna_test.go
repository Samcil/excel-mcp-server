package dna

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestColour(t *testing.T) {
	for in, want := range map[string]string{"#1e40af": "#1E40AF", "1E40AF": "#1E40AF", "#fff": "#FFFFFF"} {
		c, ok := ParseHex(in)
		if !ok || c.Hex() != want {
			t.Errorf("ParseHex(%q) = %s, %v; want %s", in, c.Hex(), ok, want)
		}
	}
	if _, ok := ParseHex("not a colour"); ok {
		t.Error("ParseHex accepted nonsense")
	}
	black, _ := ParseHex("#000000")
	white, _ := ParseHex("#FFFFFF")
	if c := Contrast(black, white); c < 20.9 || c > 21.1 {
		t.Errorf("black on white contrast = %.2f, want 21", c)
	}
	if Dist(black, black) != 0 || Dist(black, white) <= Dist(black, RGB{10, 10, 10}) {
		t.Error("Dist does not order colours by difference")
	}
}

// A brand's own font stack decides the Office face: the first installed face
// in the stack wins, and a CSS generic keyword expands to a real family.
func TestResolveStack(t *testing.T) {
	SetInstalledFonts([]string{"Segoe UI", "Georgia", "Consolas"})
	defer SetInstalledFonts(nil)

	fc := ResolveStack("display", []string{"Plus Jakarta Sans", "Helvetica Neue", "Segoe UI", "sans-serif"})
	if fc.Brand != "Plus Jakarta Sans" || fc.Office != "Segoe UI" || fc.Installed {
		t.Errorf("display resolved to %+v", fc)
	}
	if !strings.Contains(fc.Why, "not installed") {
		t.Errorf("the resolution should say why: %q", fc.Why)
	}
	if fc := ResolveStack("serif", []string{"Instrument Serif", "serif"}); fc.Office != "Georgia" {
		t.Errorf("serif generic resolved to %q, want Georgia", fc.Office)
	}
	if fc := ResolveStack("mono", []string{"Consolas"}); !fc.Installed || fc.Office != "Consolas" {
		t.Errorf("an installed brand face should be used as is: %+v", fc)
	}
}

const siteCSS = `
@import url("https://fonts.googleapis.com/css2?family=Inter+Tight:wght@400;600;800&family=Fraunces:ital@1&display=swap");
:root {
  --paper: #fbf8f1;
  --ink: #1b1a17;
  --brand: #1f6f4a;
  --brand-deep: #0f3d29;
  --night: #0c2419;
  --font-display: "Inter Tight", "Segoe UI", sans-serif;
  --font-serif: "Fraunces", Georgia, serif;
  --font-mono: "Berkeley Mono", Consolas, monospace;
}
body { background: var(--paper); color: var(--ink); font-family: var(--font-display); font-size: 17px; line-height: 1.55; }
h1 { font-size: 64px; font-weight: 800; letter-spacing: -0.03em; }
.kicker { font-family: var(--font-mono); font-size: 11px; letter-spacing: 0.12em; text-transform: uppercase; color: var(--brand); }
.button { background: var(--brand); color: #fff; }
a { color: var(--brand); }
.hero em { font-family: var(--font-serif); font-style: italic; color: var(--brand); }
`

const siteHTML = `<!doctype html><html><head><title>Baobab Foods | Grown here.</title>
<meta name="description" content="Baobab Foods buys from growers you can name.">
<link rel="stylesheet" href="site.css"></head><body>
<header><a class="brand" href="/"><span class="mark">BF</span> Baobab Foods</a></header>
<main><p class="kicker">Grown here</p><h1>Know who <em>grew it.</em></h1>
<p>You buy a bag of flour. We tell you which farm it came from, and what the grower was paid. Prices start at GH₵45 a bag.</p>
<p>You can visit the farm. You can call the grower. If you are not happy with a bag, you get your money back.</p>
<a class="button" href="/order">Order a bag</a></main>
<footer>© 2026 Baobab Foods Ltd.</footer></body></html>`

// Discovery from a website: tokens by name, faces through their own stacks,
// the brand name and tagline from the page, the currency from the copy, and
// a diagnostic for every face that had to be substituted.
func TestDiscoverWebsite(t *testing.T) {
	SetInstalledFonts([]string{"Segoe UI", "Georgia", "Consolas", "Arial"})
	defer SetInstalledFonts(nil)
	dir := t.TempDir()
	for name, body := range map[string]string{"site.css": siteCSS, "index.html": siteHTML} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte(body), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	a, err := Discover([]string{dir}, Options{})
	if err != nil {
		t.Fatal(err)
	}
	s := a.Spec
	if s.Name != "Baobab Foods" {
		t.Errorf("name = %q, want Baobab Foods", s.Name)
	}
	for role, want := range map[string]string{"ground": "#FBF8F1", "ink": "#1B1A17", "accent": "#1F6F4A", "accentDeep": "#0F3D29", "darkGround": "#0C2419"} {
		if got := s.Color(role); !strings.EqualFold(got, want) {
			t.Errorf("%s = %s, want %s", role, got, want)
		}
	}
	for role, want := range map[string][2]string{"display": {"Inter Tight", "Segoe UI"}, "serif": {"Fraunces", "Georgia"}, "mono": {"Berkeley Mono", "Consolas"}} {
		fc := s.Font(role)
		if fc.Brand != want[0] || fc.Office != want[1] {
			t.Errorf("%s: brand %q, office %q; want %q, %q", role, fc.Brand, fc.Office, want[0], want[1])
		}
	}
	if s.Voice.Currency != "GH₵" {
		t.Errorf("currency = %q, want GH₵", s.Voice.Currency)
	}
	if s.Voice.Person != "second (you)" {
		t.Errorf("person = %q, want second (you)", s.Voice.Person)
	}
	codes := map[string]int{}
	for _, d := range a.Diagnostics {
		codes[d.Code]++
	}
	if codes["font.brand-not-installed"] != 3 {
		t.Errorf("want three substituted faces reported, got %v", codes)
	}
	for _, c := range s.Colors {
		if c.Role == "accent" && (c.Confidence < 0.8 || len(c.Evidence) == 0) {
			t.Errorf("a named accent token should be confident and cite its evidence: %+v", c)
		}
	}

	// The spec survives a save and a load unchanged in what the kit reads.
	path := filepath.Join(dir, "brand.json")
	if err := SaveSpec(path, s); err != nil {
		t.Fatal(err)
	}
	back, err := LoadSpec(path)
	if err != nil {
		t.Fatal(err)
	}
	if back.Name != s.Name || back.Color("accent") != s.Color("accent") || back.Font("serif").Office != s.Font("serif").Office {
		t.Errorf("brand.json did not round-trip: %+v", back)
	}
}

// A zip is audited without trusting it: only brand-bearing data files are
// copied out, under flattened names, to a temporary folder that is removed
// afterwards. Nothing is run and nothing is left beside the archive.
func TestDiscoverReadsInsideAZip(t *testing.T) {
	SetInstalledFonts([]string{"Segoe UI", "Georgia", "Consolas"})
	defer SetInstalledFonts(nil)
	dir := t.TempDir()
	zipPath := filepath.Join(dir, "site.zip")
	if err := writeTestZip(zipPath, map[string]string{"website/site.css": siteCSS, "website/index.html": siteHTML, "website/readme.txt": "ignore me"}); err != nil {
		t.Fatal(err)
	}
	a, err := Discover([]string{zipPath}, Options{})
	if err != nil {
		t.Fatal(err)
	}
	if got := a.Spec.Color("accent"); !strings.EqualFold(got, "#1F6F4A") {
		t.Errorf("accent from the zip = %s", got)
	}
	entries, _ := os.ReadDir(dir)
	if len(entries) != 1 {
		t.Errorf("auditing a zip left files behind: %v", entries)
	}
}

func TestXMLTree(t *testing.T) {
	n, err := ParseXML([]byte(`<a:root xmlns:a="x"><a:sp name="one"><a:t>Hello</a:t></a:sp><a:sp name="two"><a:t> there</a:t></a:sp></a:root>`))
	if err != nil {
		t.Fatal(err)
	}
	if got := len(n.Find("sp")); got != 2 {
		t.Errorf("Find(sp) = %d, want 2", got)
	}
	if got := n.First("sp").A("name"); got != "one" {
		t.Errorf("first sp name = %q", got)
	}
	if got := n.TextOf("t"); got != "Hello there" {
		t.Errorf("TextOf = %q", got)
	}
}
