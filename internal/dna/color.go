package dna

import (
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"
)

// RGB is an sRGB colour.
type RGB struct{ R, G, B uint8 }

// ParseHex accepts "#RRGGBB", "RRGGBB", "#RGB" and 8-digit ARGB ("FF1E40AF").
func ParseHex(s string) (RGB, bool) {
	s = strings.TrimPrefix(strings.TrimSpace(s), "#")
	if len(s) == 3 {
		s = string([]byte{s[0], s[0], s[1], s[1], s[2], s[2]})
	}
	if len(s) == 8 {
		s = s[2:]
	}
	if len(s) != 6 {
		return RGB{}, false
	}
	v, err := strconv.ParseUint(s, 16, 32)
	if err != nil {
		return RGB{}, false
	}
	return RGB{uint8(v >> 16), uint8(v >> 8), uint8(v)}, true
}

// Hex renders "#RRGGBB".
func (c RGB) Hex() string { return fmt.Sprintf("#%02X%02X%02X", c.R, c.G, c.B) }

func lin(u uint8) float64 {
	v := float64(u) / 255
	if v <= 0.03928 {
		return v / 12.92
	}
	return math.Pow((v+0.055)/1.055, 2.4)
}

// Lum is WCAG relative luminance, 0 (black) to 1 (white).
func (c RGB) Lum() float64 { return 0.2126*lin(c.R) + 0.7152*lin(c.G) + 0.0722*lin(c.B) }

// Contrast is the WCAG contrast ratio between a and b (1 to 21).
func Contrast(a, b RGB) float64 {
	la, lb := a.Lum(), b.Lum()
	if la < lb {
		la, lb = lb, la
	}
	return (la + 0.05) / (lb + 0.05)
}

// HSL returns hue in degrees and saturation/lightness in 0..1.
func (c RGB) HSL() (h, s, l float64) {
	r, g, b := float64(c.R)/255, float64(c.G)/255, float64(c.B)/255
	mx, mn := math.Max(r, math.Max(g, b)), math.Min(r, math.Min(g, b))
	l = (mx + mn) / 2
	if mx == mn {
		return 0, 0, l
	}
	d := mx - mn
	if l > 0.5 {
		s = d / (2 - mx - mn)
	} else {
		s = d / (mx + mn)
	}
	switch mx {
	case r:
		h = (g - b) / d
		if g < b {
			h += 6
		}
	case g:
		h = (b-r)/d + 2
	default:
		h = (r-g)/d + 4
	}
	return h * 60, s, l
}

func fromHSL(h, s, l float64) RGB {
	h = math.Mod(h, 360) / 360
	if s == 0 {
		v := uint8(math.Round(l * 255))
		return RGB{v, v, v}
	}
	var q float64
	if l < 0.5 {
		q = l * (1 + s)
	} else {
		q = l + s - l*s
	}
	p := 2*l - q
	f := func(t float64) uint8 {
		if t < 0 {
			t++
		}
		if t > 1 {
			t--
		}
		var v float64
		switch {
		case t < 1.0/6:
			v = p + (q-p)*6*t
		case t < 0.5:
			v = q
		case t < 2.0/3:
			v = p + (q-p)*(2.0/3-t)*6
		default:
			v = p
		}
		return uint8(math.Round(math.Max(0, math.Min(1, v)) * 255))
	}
	return RGB{f(h + 1.0/3), f(h), f(h - 1.0/3)}
}

// Chroma is a cheap perceptual "how coloured is this" measure, 0..1.
func (c RGB) Chroma() float64 {
	mx := math.Max(float64(c.R), math.Max(float64(c.G), float64(c.B)))
	mn := math.Min(float64(c.R), math.Min(float64(c.G), float64(c.B)))
	return (mx - mn) / 255
}

// Mix blends c toward o by t (0 keeps c, 1 gives o).
func (c RGB) Mix(o RGB, t float64) RGB {
	f := func(a, b uint8) uint8 { return uint8(math.Round(float64(a) + (float64(b)-float64(a))*t)) }
	return RGB{f(c.R, o.R), f(c.G, o.G), f(c.B, o.B)}
}

// Dist is Euclidean distance in sRGB, enough to group near-identical colours.
func Dist(a, b RGB) float64 {
	dr, dg, db := float64(a.R)-float64(b.R), float64(a.G)-float64(b.G), float64(a.B)-float64(b.B)
	return math.Sqrt(dr*dr + dg*dg + db*db)
}

// HueName gives a coarse colour family used for semantic status inference.
func (c RGB) HueName() string {
	h, s, l := c.HSL()
	switch {
	case s < 0.12 || l < 0.06 || l > 0.97:
		return "neutral"
	case h < 18 || h >= 340:
		return "red"
	case h < 50:
		return "amber"
	case h < 70:
		return "yellow"
	case h < 170:
		return "green"
	case h < 200:
		return "teal"
	case h < 262:
		return "blue"
	case h < 300:
		return "violet"
	default:
		return "magenta"
	}
}

// Theme is a DrawingML theme: the twelve colour slots and the font scheme.
type Theme struct {
	Name      string            `json:"name,omitempty"`
	Colors    map[string]string `json:"colors,omitempty"` // dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink
	MajorFont string            `json:"majorFont,omitempty"`
	MinorFont string            `json:"minorFont,omitempty"`
	Part      string            `json:"part,omitempty"`
}

// ThemeSlots is the canonical order of a theme colour scheme.
var ThemeSlots = []string{"dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}

func parseTheme(n *Node, part string) Theme {
	t := Theme{Colors: map[string]string{}, Part: part}
	if n == nil {
		return t
	}
	t.Name = n.A("name")
	scheme := n.First("clrScheme")
	for _, slot := range ThemeSlots {
		s := scheme.Child(slot)
		if c := s.Child("srgbClr"); c != nil {
			t.Colors[slot] = "#" + strings.ToUpper(c.A("val"))
		} else if c := s.Child("sysClr"); c != nil {
			t.Colors[slot] = "#" + strings.ToUpper(c.A("lastClr"))
		}
	}
	fs := n.First("fontScheme")
	t.MajorFont = fs.Child("majorFont", "latin").A("typeface")
	t.MinorFont = fs.Child("minorFont", "latin").A("typeface")
	return t
}

// defaultClrMap is the mapping a master uses unless it overrides it.
var defaultClrMap = map[string]string{
	"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
	"accent1": "accent1", "accent2": "accent2", "accent3": "accent3", "accent4": "accent4",
	"accent5": "accent5", "accent6": "accent6", "hlink": "hlink", "folHlink": "folHlink",
}

// Font resolves "+mj-lt"/"+mn-lt" theme references to the real typeface.
func (t Theme) Font(face string) string {
	switch {
	case strings.HasPrefix(face, "+mj"):
		return t.MajorFont
	case strings.HasPrefix(face, "+mn"):
		return t.MinorFont
	}
	return face
}

// colorOf resolves the colour described by a DrawingML colour container (a
// solidFill, a:ln/solidFill, or any element holding srgbClr/schemeClr/sysClr),
// applying lumMod/lumOff/tint/shade. It returns "" when there is none.
func (t Theme) colorOf(n *Node, clrMap map[string]string) string {
	if n == nil {
		return ""
	}
	var base RGB
	var mods *Node
	switch {
	case n.Child("srgbClr") != nil:
		mods = n.Child("srgbClr")
		c, ok := ParseHex(mods.A("val"))
		if !ok {
			return ""
		}
		base = c
	case n.Child("sysClr") != nil:
		mods = n.Child("sysClr")
		c, ok := ParseHex(mods.A("lastClr"))
		if !ok {
			return ""
		}
		base = c
	case n.Child("schemeClr") != nil:
		mods = n.Child("schemeClr")
		slot := mods.A("val")
		if clrMap == nil {
			clrMap = defaultClrMap
		}
		if m, ok := clrMap[slot]; ok {
			slot = m
		} else if m, ok := defaultClrMap[slot]; ok {
			slot = m
		}
		c, ok := ParseHex(t.Colors[slot])
		if !ok {
			return ""
		}
		base = c
	default:
		return ""
	}
	return applyMods(base, mods).Hex()
}

func applyMods(c RGB, mods *Node) RGB {
	if mods == nil || len(mods.Kids) == 0 {
		return c
	}
	pct := func(n *Node) float64 {
		v, _ := strconv.ParseFloat(n.A("val"), 64)
		return v / 100000
	}
	h, s, l := c.HSL()
	changed := false
	for _, m := range mods.Kids {
		switch m.Name {
		case "lumMod":
			l *= pct(m)
			changed = true
		case "lumOff":
			l += pct(m)
			changed = true
		case "satMod":
			s *= pct(m)
			changed = true
		case "tint":
			c = fromHSL(h, s, l).Mix(RGB{255, 255, 255}, 1-pct(m))
			h, s, l = c.HSL()
		case "shade":
			c = fromHSL(h, s, l).Mix(RGB{0, 0, 0}, 1-pct(m))
			h, s, l = c.HSL()
		}
	}
	if !changed {
		return c
	}
	return fromHSL(h, math.Max(0, math.Min(1, s)), math.Max(0, math.Min(1, l)))
}

// Usage is one entry of a ranked histogram (colours, fonts, sizes, formats).
type Usage struct {
	Value string  `json:"value"`
	Count int     `json:"count"`
	Share float64 `json:"share"`
	Note  string  `json:"note,omitempty"`
}

type counter map[string]int

func (c counter) add(k string, n int) {
	if k != "" && n > 0 {
		c[k] += n
	}
}

func (c counter) ranked(limit int) []Usage {
	total := 0
	for _, n := range c {
		total += n
	}
	out := make([]Usage, 0, len(c))
	for k, n := range c {
		out = append(out, Usage{Value: k, Count: n, Share: round(float64(n)/float64(max(total, 1)), 4)})
	}
	sort.Slice(out, func(i, j int) bool {
		if out[i].Count != out[j].Count {
			return out[i].Count > out[j].Count
		}
		return out[i].Value < out[j].Value
	})
	if limit > 0 && len(out) > limit {
		out = out[:limit]
	}
	return out
}

func round(v float64, places int) float64 {
	p := math.Pow(10, float64(places))
	return math.Round(v*p) / p
}
