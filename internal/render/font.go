package render

import (
	"math"
	"os"
	"path/filepath"
	"runtime"
	"sync"

	"golang.org/x/image/font"
	"golang.org/x/image/font/gofont/gobold"
	"golang.org/x/image/font/gofont/gobolditalic"
	"golang.org/x/image/font/gofont/goitalic"
	"golang.org/x/image/font/gofont/goregular"
	"golang.org/x/image/font/opentype"
	"golang.org/x/image/math/fixed"
)

// variant selects one of the 4 standard style weights.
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

// loadSystemTTF tries candidate TTF files in Windows/macOS/Linux system font
// directories so currency glyphs like GH₵ (U+20B5), arrows, and typographic
// punctuation render crisply instead of falling back to '?'.
func loadSystemTTF(candidates ...string) *opentype.Font {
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
		dirs = append(dirs, "/System/Library/Fonts/Supplemental", "/Library/Fonts")
	} else {
		dirs = append(dirs, "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/TTF")
	}
	for _, d := range dirs {
		for _, name := range candidates {
			raw, err := os.ReadFile(filepath.Join(d, name))
			if err != nil {
				continue
			}
			if f, err := opentype.Parse(raw); err == nil {
				return f
			}
		}
	}
	return nil
}

// typefaces parses crisp system sans-serif fonts (Segoe UI / Calibri / DejaVu)
// once, falling back cleanly to the embedded Go fonts if unavailable.
func typefaces() [4]*opentype.Font {
	parseOnce.Do(func() {
		sysFiles := [4][]string{
			{"segoeui.ttf", "calibri.ttf", "arial.ttf", "DejaVuSans.ttf"},
			{"segoeuib.ttf", "calibrib.ttf", "arialbd.ttf", "DejaVuSans-Bold.ttf"},
			{"segoeuii.ttf", "calibrii.ttf", "ariali.ttf", "DejaVuSans-Oblique.ttf"},
			{"segoeuiz.ttf", "calibriz.ttf", "arialbi.ttf", "DejaVuSans-BoldOblique.ttf"},
		}
		goFallbacks := [4][]byte{goregular.TTF, gobold.TTF, goitalic.TTF, gobolditalic.TTF}
		for i := 0; i < 4; i++ {
			if sf := loadSystemTTF(sysFiles[i]...); sf != nil {
				parsed[i] = sf
				continue
			}
			f, err := opentype.Parse(goFallbacks[i])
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
