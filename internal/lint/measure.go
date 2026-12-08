package lint

import (
	"fmt"
	"os"
	"strings"
	"sync"
	"unicode"

	"golang.org/x/image/font"
	"golang.org/x/image/font/opentype"
	"golang.org/x/image/math/fixed"

	"office-mcp/internal/dna"
)

// word is a measured, unbreakable piece of a line. lead is the width of its
// leading space, which a renderer drops at the start of a line.
type word struct{ w, lead float64 }

var (
	faceMu sync.Mutex
	faces  = map[string]font.Face{}
)

const measurePx = 200.0

// faceFor returns the installed face, or nil when the family is unknown.
func faceFor(family string, bold, italic bool) font.Face {
	key := fmt.Sprintf("%s|%v|%v", strings.ToLower(family), bold, italic)
	faceMu.Lock()
	defer faceMu.Unlock()
	if f, ok := faces[key]; ok {
		return f
	}
	var face font.Face
	if ff, ok := dna.FontFile(family, bold, italic); ok {
		if data, err := os.ReadFile(ff.Path); err == nil {
			if coll, err := opentype.ParseCollection(data); err == nil {
				if f, err := coll.Font(ff.Index); err == nil {
					face, _ = opentype.NewFace(f, &opentype.FaceOptions{Size: measurePx, DPI: 72, Hinting: font.HintingNone})
				}
			}
		}
	}
	faces[key] = face
	return face
}

// width measures s in inches at sizePt, with tracking in points per glyph.
// Without the font file it falls back to average widths, erring wide.
func width(s, family string, sizePt float64, bold, italic bool, trackPt float64) float64 {
	n := 0
	for range s {
		n++
	}
	var em float64
	if face := faceFor(family, bold, italic); face != nil {
		var adv fixed.Int26_6
		for _, r := range s {
			a, ok := face.GlyphAdvance(r)
			if !ok {
				a, _ = face.GlyphAdvance('n')
			}
			adv += a
		}
		em = float64(adv) / 64 / measurePx
	} else {
		for _, r := range s {
			switch {
			case unicode.IsSpace(r):
				em += 0.28
			case unicode.IsUpper(r) || unicode.IsDigit(r):
				em += 0.64
			default:
				em += 0.54
			}
		}
		if bold {
			em *= 1.06
		}
	}
	return (em*sizePt + float64(n)*trackPt) / 72
}

// splitWords cuts a run into words that carry their leading space.
func splitWords(s, family string, sizePt float64, bold, italic bool, trackPt float64) []word {
	var out []word
	space := width(" ", family, sizePt, bold, italic, trackPt)
	lead := 0.0
	start := -1
	flush := func(end int) {
		if start >= 0 {
			out = append(out, word{w: lead + width(s[start:end], family, sizePt, bold, italic, trackPt), lead: lead})
			lead, start = 0, -1
		}
	}
	for i, r := range s {
		if r == ' ' || r == '\t' {
			flush(i)
			lead += space
			continue
		}
		if start < 0 {
			start = i
		}
	}
	flush(len(s))
	if lead > 0 && len(out) > 0 {
		out[len(out)-1].w += lead
	}
	return out
}
