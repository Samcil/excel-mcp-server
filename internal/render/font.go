package render

import (
	"math"
	"sync"

	"golang.org/x/image/font"
	"golang.org/x/image/font/gofont/gobold"
	"golang.org/x/image/font/gofont/gobolditalic"
	"golang.org/x/image/font/gofont/goitalic"
	"golang.org/x/image/font/gofont/goregular"
	"golang.org/x/image/font/opentype"
	"golang.org/x/image/math/fixed"
)

// variant selects one of the embedded Go fonts.
type variant uint8

const (
	regular variant = iota
	bold
	italic
	boldItalic
)

func variantOf(isBold, isItalic bool) variant {
	v := regular
	if isBold {
		v |= bold
	}
	if isItalic {
		v |= italic
	}
	return v
}

var (
	parseOnce sync.Once
	parsed    [4]*opentype.Font
)

// typefaces parses the embedded Go fonts once. A parsed font is immutable and
// safe to share; the faces made from it are not, so each render has its own.
func typefaces() [4]*opentype.Font {
	parseOnce.Do(func() {
		for i, ttf := range [4][]byte{goregular.TTF, gobold.TTF, goitalic.TTF, gobolditalic.TTF} {
			f, err := opentype.Parse(ttf)
			if err != nil {
				panic("render: embedded Go font does not parse: " + err.Error())
			}
			parsed[i] = f
		}
	})
	return parsed
}

type faceKey struct {
	v      variant
	size64 int // pixel size in 1/64 px
}

// faces caches font faces for one render. Not safe for concurrent use.
type faces map[faceKey]font.Face

// get returns the face of variant v at size pixels (em height).
func (fs faces) get(v variant, size float64) font.Face {
	k := faceKey{v, int(math.Round(size * 64))}
	if f, ok := fs[k]; ok {
		return f
	}
	f, err := opentype.NewFace(typefaces()[v], &opentype.FaceOptions{Size: size, DPI: 72, Hinting: font.HintingFull})
	if err != nil {
		panic("render: " + err.Error())
	}
	fs[k] = f
	return f
}

func textWidth(f font.Face, s string) int { return font.MeasureString(f, s).Ceil() }

// metrics returns a face's ascent and descent in whole pixels.
func metrics(f font.Face) (ascent, descent int) {
	m := f.Metrics()
	return m.Ascent.Ceil(), m.Descent.Ceil()
}

// fit returns the longest prefix of s that is at most w pixels wide.
func fit(f font.Face, s string, w int) string {
	limit := fixed.I(w)
	var adv fixed.Int26_6
	prev := rune(-1)
	for i, r := range s {
		if prev >= 0 {
			adv += f.Kern(prev, r)
		}
		a, ok := f.GlyphAdvance(r)
		if !ok {
			a, _ = f.GlyphAdvance('?')
		}
		adv += a
		if adv > limit {
			return s[:i]
		}
		prev = r
	}
	return s
}
