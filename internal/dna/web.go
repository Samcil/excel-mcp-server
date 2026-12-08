package dna

import (
	"html"
	"net/url"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strconv"
	"strings"
)

type cssRule struct {
	selector string
	media    string
	decl     map[string]string
	file     string
}

var (
	reCSSComment = regexp.MustCompile(`(?s)/\*.*?\*/`)
	reVarRef     = regexp.MustCompile(`var\(\s*(--[A-Za-z0-9_-]+)\s*(?:,\s*([^)]+))?\)`)
	reHexLit     = regexp.MustCompile(`#[0-9A-Fa-f]{6}\b|#[0-9A-Fa-f]{3}\b`)
	reClamp      = regexp.MustCompile(`clamp\(\s*([0-9.]+)(px|rem)\s*,[^,]+,\s*([0-9.]+)(px|rem)\s*\)`)
	rePx         = regexp.MustCompile(`^([0-9.]+)(px|rem|em)$`)
	reTag        = regexp.MustCompile(`(?s)<[^>]+>`)
	reSpace      = regexp.MustCompile(`\s+`)
	reDrop       = regexp.MustCompile(`(?is)<(script|style|svg|canvas|noscript)\b.*?</(script|style|svg|canvas|noscript)>`)
	reGFont      = regexp.MustCompile(`family=([^&"']+)`)
	reJSString   = regexp.MustCompile("(?s)'((?:[^'\\\\\n]|\\\\.){28,})'|\"((?:[^\"\\\\\n]|\\\\.){28,})\"|`((?:[^`\\\\]|\\\\.){28,})`")
	rePriceFact  = regexp.MustCompile(`[^.<>\n]{0,60}(?:GH₵|GHS|£|\$|€)\s?[\d,]+(?:\.\d+)?[^.<>\n]{0,50}`)
)

// parseCSS returns the rules of a stylesheet, flattening one level of
// at-rule nesting (@media, @supports) and recording which at-rule held them.
func parseCSS(src, file string) []cssRule {
	src = reCSSComment.ReplaceAllString(src, "")
	var rules []cssRule
	var walk func(s, media string)
	walk = func(s, media string) {
		for len(s) > 0 {
			open := strings.IndexByte(s, '{')
			if open < 0 {
				return
			}
			// Statement at-rules (@import, @charset, @namespace) end in ';' and
			// have no block. Without this they glue themselves to the next
			// selector, and a sheet that opens with @import loses its :root.
			sel := s[:open]
			if i := strings.LastIndexByte(sel, ';'); i >= 0 {
				sel = sel[i+1:]
			}
			sel = strings.TrimSpace(sel)
			depth, end := 1, -1
			for i := open + 1; i < len(s); i++ {
				switch s[i] {
				case '{':
					depth++
				case '}':
					depth--
				}
				if depth == 0 {
					end = i
					break
				}
			}
			if end < 0 {
				return
			}
			bodyText := s[open+1 : end]
			s = s[end+1:]
			if strings.HasPrefix(sel, "@") {
				if strings.HasPrefix(sel, "@media") || strings.HasPrefix(sel, "@supports") || strings.HasPrefix(sel, "@layer") {
					walk(bodyText, sel)
				}
				continue
			}
			r := cssRule{selector: reSpace.ReplaceAllString(sel, " "), media: media, decl: map[string]string{}, file: file}
			for _, d := range splitDecls(bodyText) {
				if i := strings.IndexByte(d, ':'); i > 0 {
					r.decl[strings.ToLower(strings.TrimSpace(d[:i]))] = strings.TrimSpace(d[i+1:])
				}
			}
			rules = append(rules, r)
		}
	}
	walk(src, "")
	return rules
}

// splitDecls splits on semicolons that are not inside parentheses or quotes.
func splitDecls(s string) []string {
	var out []string
	depth, start := 0, 0
	var quote byte
	for i := 0; i < len(s); i++ {
		c := s[i]
		switch {
		case quote != 0:
			if c == quote {
				quote = 0
			}
		case c == '"' || c == '\'':
			quote = c
		case c == '(':
			depth++
		case c == ')':
			depth--
		case c == ';' && depth == 0:
			out = append(out, s[start:i])
			start = i + 1
		}
	}
	return append(out, s[start:])
}

func parseFontStack(v string) []string {
	var out []string
	for _, p := range strings.Split(v, ",") {
		p = strings.Trim(strings.TrimSpace(p), `"'`)
		if p != "" {
			out = append(out, p)
		}
	}
	return out
}

func looksLikeFontStack(v string) bool {
	low := strings.ToLower(v)
	if strings.ContainsAny(low, "()#") {
		return false
	}
	for _, g := range []string{"sans-serif", "serif", "monospace", "system-ui", "ui-monospace"} {
		if strings.Contains(low, g) {
			return true
		}
	}
	return strings.Contains(v, `"`) && strings.Contains(v, ",")
}

func px(v, unit string) float64 {
	f, _ := strconv.ParseFloat(v, 64)
	if unit == "rem" || unit == "em" {
		f *= 16
	}
	return f
}

func fontRoleOf(name string) string {
	low := strings.ToLower(name)
	switch {
	case strings.Contains(low, "mono") || strings.Contains(low, "code"):
		return "mono"
	case strings.Contains(low, "sans"):
		return "display"
	case strings.Contains(low, "serif"):
		return "serif"
	case strings.Contains(low, "display") || strings.Contains(low, "head") || strings.Contains(low, "title"):
		return "display"
	case strings.Contains(low, "body") || strings.Contains(low, "text") || strings.Contains(low, "base"):
		return "body"
	}
	return ""
}

// AuditWeb reads a web design system: CSS custom properties (resolved through
// var() chains and weighted by how often they are referenced), font stacks
// with their full fallback chains, the fluid type scale and the settings each
// step is used with, the brand mark, and the copy's voice.
func AuditWeb(files []string, exportDir string) (*WebAudit, []Diagnostic, error) {
	w := &WebAudit{Vars: map[string]string{}, FontStacks: map[string][]string{}, Weights: map[string][]int{}}
	var diags []Diagnostic
	var rules []cssRule
	var corpus strings.Builder // everything, for var() reference counting
	var copyText strings.Builder
	var htmlSrc string
	var headings []string
	for _, f := range files {
		raw, err := os.ReadFile(f)
		if err != nil {
			return nil, nil, err
		}
		src := string(raw)
		corpus.WriteString(src)
		w.Files = append(w.Files, displayName(f))
		switch strings.ToLower(filepath.Ext(f)) {
		case ".css", ".scss":
			rules = append(rules, parseCSS(src, displayName(f))...)
		case ".html", ".htm":
			htmlSrc += src
		case ".js", ".mjs", ".ts":
			for _, m := range reJSString.FindAllStringSubmatch(src, -1) {
				s := m[1] + m[2] + m[3]
				if strings.Count(s, " ") >= 4 && !strings.ContainsAny(s, "{}<>=;") {
					copyText.WriteString(strings.Trim(s, "“”") + "\n")
				}
			}
		}
	}
	all := corpus.String()

	// Custom properties. Root-level definitions are the brand; definitions
	// under another selector are variants (themes, seasons).
	varFile := map[string]string{}
	for _, r := range rules {
		for k, v := range r.decl {
			if !strings.HasPrefix(k, "--") {
				continue
			}
			seasonal := false
			for _, s := range []string{"xmas", "christmas", "season", "holiday", "halloween", "easter", "promo"} {
				if strings.Contains(k, s) {
					seasonal = true
				}
			}
			isRoot := r.selector == ":root" || r.selector == "html" || strings.HasPrefix(r.selector, ":root,")
			if seasonal {
				if !contains(w.Seasonal, k) {
					w.Seasonal = append(w.Seasonal, k)
				}
				continue
			}
			if isRoot || w.Vars[k] == "" {
				if _, set := w.Vars[k]; !set || isRoot {
					w.Vars[k] = v
					varFile[k] = r.file
				}
			}
		}
	}
	sort.Strings(w.Seasonal)
	resolveVar := func(v string) string {
		for i := 0; i < 6 && strings.Contains(v, "var("); i++ {
			v = reVarRef.ReplaceAllStringFunc(v, func(m string) string {
				sm := reVarRef.FindStringSubmatch(m)
				if val, ok := w.Vars[sm[1]]; ok {
					return val
				}
				return sm[2]
			})
		}
		return strings.TrimSpace(v)
	}
	use := counter{}
	for _, m := range reVarRef.FindAllStringSubmatch(all, -1) {
		use.add(m[1], 1)
	}
	w.VarUse = use.ranked(14)
	w.useAll = use
	lits := counter{}
	for _, r := range rules {
		for k, v := range r.decl {
			if strings.HasPrefix(k, "--") {
				continue
			}
			for _, m := range reHexLit.FindAllString(v, -1) {
				if c, ok := ParseHex(m); ok {
					lits.add(c.Hex(), 1)
				}
			}
		}
	}
	for _, m := range reHexLit.FindAllString(htmlSrc, -1) {
		if c, ok := ParseHex(m); ok {
			lits.add(c.Hex(), 1)
		}
	}
	w.Literals = lits.ranked(12)

	// Fonts.
	for k, v := range w.Vars {
		rv := resolveVar(v)
		if looksLikeFontStack(rv) {
			role := fontRoleOf(k)
			if role == "" {
				role = fontRoleOf(rv)
			}
			if role != "" && len(w.FontStacks[role]) == 0 {
				w.FontStacks[role] = parseFontStack(rv)
			}
		}
	}
	for _, m := range reGFont.FindAllStringSubmatch(htmlSrc, -1) {
		spec, _ := url.QueryUnescape(m[1])
		name, axes, _ := strings.Cut(spec, ":")
		name = strings.ReplaceAll(name, "+", " ")
		var weights []int
		if _, vals, ok := strings.Cut(axes, "@"); ok && strings.Contains(axes, "wght") {
			for _, part := range strings.Split(vals, ";") {
				fields := strings.Split(part, ",")
				if n, err := strconv.Atoi(fields[len(fields)-1]); err == nil && !containsInt(weights, n) {
					weights = append(weights, n)
				}
			}
		}
		sort.Ints(weights)
		w.Weights[name] = weights
	}

	// Type scale: named size tokens, then the rule each one is used in.
	ruleUsing := func(token string) *cssRule {
		// Several rules may use a size token; the one that says the most
		// about how the type is set is the one that defines the step.
		var best *cssRule
		bestN := -1
		for i := range rules {
			if !strings.Contains(rules[i].decl["font-size"], "var("+token+")") || strings.Contains(rules[i].selector, " ") {
				continue
			}
			n := 0
			for _, k := range []string{"font-weight", "line-height", "letter-spacing", "text-transform", "font-family", "max-width"} {
				if rules[i].decl[k] != "" {
					n++
				}
			}
			if n > bestN {
				best, bestN = &rules[i], n
			}
		}
		return best
	}
	settle := func(st *TypeStep, r *cssRule) {
		if r == nil {
			return
		}
		if v, err := strconv.Atoi(resolveVar(r.decl["font-weight"])); err == nil {
			st.Weight = v
		}
		if v, err := strconv.ParseFloat(resolveVar(r.decl["line-height"]), 64); err == nil {
			st.LineHeight = v
		}
		if ls := resolveVar(r.decl["letter-spacing"]); strings.HasSuffix(ls, "em") {
			st.TrackingEm, _ = strconv.ParseFloat(strings.TrimSuffix(ls, "em"), 64)
		}
		st.Transform = r.decl["text-transform"]
		st.Italic = r.decl["font-style"] == "italic"
		if ff := r.decl["font-family"]; ff != "" {
			if m := reVarRef.FindStringSubmatch(ff); m != nil {
				st.Family = fontRoleOf(m[1])
			} else {
				st.Family = fontRoleOf(ff)
			}
		}
		if mw := r.decl["max-width"]; strings.HasSuffix(mw, "ch") {
			st.MaxMeasure = mw
		}
		st.Source = r.file + " " + r.selector
	}
	sizeOf := func(v string) (float64, float64, bool) {
		v = resolveVar(v)
		if m := reClamp.FindStringSubmatch(v); m != nil {
			return px(m[1], m[2]), px(m[3], m[4]), true
		}
		if m := rePx.FindStringSubmatch(v); m != nil {
			p := px(m[1], m[2])
			return p, p, true
		}
		return 0, 0, false
	}
	var names []string
	for k := range w.Vars {
		names = append(names, k)
	}
	sort.Strings(names)
	for _, k := range names {
		low := strings.TrimPrefix(k, "--")
		if !(strings.HasPrefix(low, "fs-") || strings.HasPrefix(low, "font-size") || strings.HasPrefix(low, "text-") || strings.HasPrefix(low, "t-")) {
			continue
		}
		lo, hi, ok := sizeOf(w.Vars[k])
		if !ok {
			continue
		}
		st := TypeStep{Role: low[strings.IndexByte(low, '-')+1:], MinPx: lo, MaxPx: hi, Family: "display", Source: varFile[k] + " " + k}
		settle(&st, ruleUsing(k))
		if st.Family == "" {
			st.Family = "display"
		}
		w.Scale = append(w.Scale, st)
	}
	// Component-level sizes that carry their own character (a serif pull
	// quote, a price numeral) are part of the scale too.
	seen := map[string]bool{}
	for i := range rules {
		r := &rules[i]
		fs := r.decl["font-size"]
		if fs == "" || strings.Contains(fs, "var(") || strings.Contains(r.selector, " ") || r.media != "" || !strings.HasPrefix(r.selector, ".") {
			continue
		}
		lo, hi, ok := sizeOf(fs)
		if !ok || hi < 20 || seen[r.selector] {
			continue
		}
		seen[r.selector] = true
		st := TypeStep{Role: strings.TrimPrefix(r.selector, "."), MinPx: lo, MaxPx: hi}
		settle(&st, r)
		if st.Family == "" {
			st.Family = "display"
		}
		if st.Weight >= 700 || st.Family == "serif" {
			w.Scale = append(w.Scale, st)
		}
	}
	sort.SliceStable(w.Scale, func(i, j int) bool { return w.Scale[i].MaxPx > w.Scale[j].MaxPx })
	if len(w.Scale) > 0 {
		bodyPx := 16.0
		for _, st := range w.Scale {
			if st.Role == "body" {
				bodyPx = st.MaxPx
			}
		}
		for i := range w.Scale {
			st := &w.Scale[i]
			// A 1440 px design viewport maps onto a 960 pt (13.33 in) slide;
			// on paper the token's small end is the honest reading size.
			st.SlidePt = round(st.MaxPx*960/1440, 1)
			st.PagePt = round(st.MinPx*0.72, 1)
			st.ScaleFactor = round(st.MaxPx/bodyPx, 2)
		}
	}

	// Shape language.
	radii := counter{}
	for _, r := range rules {
		if v := r.decl["border-radius"]; v != "" {
			radii.add(resolveVar(v), 1)
		}
		if _, ok := r.decl["box-shadow"]; ok {
			w.Shadows++
		}
		for _, v := range r.decl {
			if strings.Contains(v, "gradient(") {
				w.Gradients++
			}
		}
	}
	w.Radii = radii.ranked(5)

	// The mark: a square tile class named like a logo, holding a few letters.
	for _, r := range rules {
		low := strings.ToLower(r.selector)
		if !(strings.Contains(low, "mark") || strings.Contains(low, "logo")) || strings.Contains(low, " ") || strings.Contains(low, ":") {
			continue
		}
		wd, _, ok1 := sizeOf(r.decl["width"])
		ht, _, ok2 := sizeOf(r.decl["height"])
		bg := reHexLit.FindString(resolveVar(r.decl["background"] + r.decl["background-color"]))
		if !ok1 || !ok2 || wd != ht || bg == "" {
			continue
		}
		class := strings.TrimPrefix(r.selector, ".")
		reEl := regexp.MustCompile(`(?s)class="[^"]*\b` + regexp.QuoteMeta(class) + `\b[^"]*"[^>]*>\s*([A-Za-z0-9]{1,4})\b`)
		m := reEl.FindStringSubmatch(htmlSrc)
		if m == nil {
			continue
		}
		mk := &Mark{Text: m[1], Fill: strings.ToUpper(bg), Ink: "#FFFFFF", Weight: 700}
		if c := reHexLit.FindString(resolveVar(r.decl["color"])); c != "" {
			if rgb, ok := ParseHex(c); ok {
				mk.Ink = rgb.Hex()
			}
		}
		if rgb, ok := ParseHex(bg); ok {
			mk.Fill = rgb.Hex()
		}
		if rad, _, ok := sizeOf(r.decl["border-radius"]); ok {
			mk.RadiusRatio = round(rad/wd, 3)
		}
		if fsz, _, ok := sizeOf(r.decl["font-size"]); ok {
			mk.TextRatio = round(fsz/wd, 3)
		}
		if v, err := strconv.Atoi(r.decl["font-weight"]); err == nil {
			mk.Weight = v
		}
		if ls := r.decl["letter-spacing"]; strings.HasSuffix(ls, "em") {
			mk.TrackingEm, _ = strconv.ParseFloat(strings.TrimSuffix(ls, "em"), 64)
		}
		w.Logos = append(w.Logos, Logo{Source: r.file, Media: r.selector, Format: "css-monogram", Score: 0.8,
			Why: "square tile class named as a mark, holding the letters \"" + mk.Text + "\" in the page header", Synth: mk,
			Placements: []string{"site header, " + strconv.FormatFloat(wd, 'f', -1, 64) + " px tile"}})
		break
	}

	// HTML: identity and copy.
	if htmlSrc != "" {
		grab := func(re string) []string {
			var out []string
			for _, m := range regexp.MustCompile(re).FindAllStringSubmatch(htmlSrc, -1) {
				t := strings.TrimSpace(reSpace.ReplaceAllString(html.UnescapeString(reTag.ReplaceAllString(m[1], " ")), " "))
				t = strings.ReplaceAll(strings.ReplaceAll(t, " .", "."), " ,", ",")
				if t != "" && !contains(out, t) {
					out = append(out, t)
				}
			}
			return out
		}
		if t := grab(`(?is)<title>(.*?)</title>`); len(t) > 0 {
			w.Title = t[0]
			for _, sep := range []string{" — ", " – ", " | ", " - ", ": "} {
				if name, _, ok := strings.Cut(w.Title, sep); ok {
					w.Brand = strings.TrimSpace(name)
					break
				}
			}
		}
		if dsc := regexp.MustCompile(`(?is)<meta\s+name="description"\s+content="([^"]*)"`).FindStringSubmatch(htmlSrc); dsc != nil {
			w.Described = html.UnescapeString(dsc[1])
		}
		w.SVGs = strings.Count(htmlSrc, "<svg")
		headings = append(grab(`(?is)<h1[^>]*>(.*?)</h1>`), grab(`(?is)<h2[^>]*>(.*?)</h2>`)...)
		w.Voice.Headlines = headings
		w.Voice.Kickers = grab(`(?is)class="eyebrow"[^>]*>(.*?)</div>`)
		w.Voice.CTAs = grab(`(?is)<a\s+class="btn[^"]*"[^>]*>(.*?)</a>`)
		visible := reDrop.ReplaceAllString(htmlSrc, " ")
		if i := strings.Index(strings.ToLower(visible), "<body"); i >= 0 {
			visible = visible[i:]
		}
		visible = regexp.MustCompile(`(?i)</(p|div|h[1-6]|li|section|span|button|a)>|<br\s*/?>`).ReplaceAllString(visible, "\n")
		visible = html.UnescapeString(reTag.ReplaceAllString(visible, " "))
		for _, line := range strings.Split(visible, "\n") {
			if l := strings.TrimSpace(reSpace.ReplaceAllString(line, " ")); l != "" {
				copyText.WriteString(l + "\n")
			}
		}
		facts := counter{}
		for _, m := range rePriceFact.FindAllString(visible, -1) {
			facts.add(strings.TrimSpace(reSpace.ReplaceAllString(m, " ")), 1)
		}
		for _, u := range facts.ranked(0) {
			if len(strings.Fields(u.Value)) >= 3 && len(w.Facts) < 10 {
				w.Facts = append(w.Facts, u.Value)
			}
		}
		for _, m := range regexp.MustCompile(`href="(https?://[^"?#]+)`).FindAllStringSubmatch(htmlSrc, -1) {
			if !contains(w.Links, m[1]) && !strings.Contains(m[1], "fonts.g") {
				w.Links = append(w.Links, m[1])
			}
		}
	}
	text := copyText.String()
	heads, kick, cta := w.Voice.Headlines, w.Voice.Kickers, w.Voice.CTAs
	w.Voice = measureVoice(text, headings)
	w.Voice.Headlines, w.Voice.Kickers, w.Voice.CTAs = heads, kick, cta
	// A tagline is a short sentence the brand repeats.
	short := counter{}
	for _, s := range reSentence.FindAllString(strings.ReplaceAll(text, "\n", ". "), -1) {
		s = strings.TrimSpace(strings.Trim(strings.TrimSpace(s), ".!"))
		if n := len(strings.Fields(s)); n >= 3 && n <= 6 {
			short.add(s+".", 1)
		}
	}
	for _, u := range short.ranked(3) {
		if u.Count >= 3 {
			w.Voice.Taglines = append(w.Voice.Taglines, u.Value)
		}
	}
	if w.Brand == "" && len(files) > 0 {
		diags = append(diags, Diagnostic{Level: "info", Code: "web.no-brand-name", Message: "no <title> found; the brand name must be supplied", Source: filepath.Base(files[0])})
	}
	if len(w.Seasonal) > 0 {
		diags = append(diags, Diagnostic{Level: "info", Code: "web.seasonal-tokens", Source: "css",
			Message: "seasonal tokens are excluded from the core brand: " + strings.Join(w.Seasonal, ", ")})
	}
	if len(w.FontStacks) == 0 {
		diags = append(diags, Diagnostic{Level: "warn", Code: "web.no-font-tokens", Message: "no font-family custom properties found", Source: "css"})
	}
	_ = exportDir
	return w, diags, nil
}

func containsInt(list []int, v int) bool {
	for _, x := range list {
		if x == v {
			return true
		}
	}
	return false
}

// webColors classifies the hex custom properties of a web audit into brand
// roles using their names where the name is decisive and colour science where
// it is not. Each candidate keeps its reference count as evidence.
type webColor struct {
	name string
	rgb  RGB
	uses int
	file string
}

func (w *WebAudit) hexVars() []webColor {
	use := w.useAll
	var out []webColor
	for k, v := range w.Vars {
		m := reHexLit.FindString(v)
		if m == "" || strings.TrimSpace(v) != m {
			continue
		}
		if c, ok := ParseHex(m); ok {
			out = append(out, webColor{name: strings.TrimPrefix(k, "--"), rgb: c, uses: use[k]})
		}
	}
	sort.Slice(out, func(i, j int) bool { return out[i].name < out[j].name })
	return out
}
