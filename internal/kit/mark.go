package kit

import (
	"bytes"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"math"
	"os"

	"golang.org/x/image/draw"
	"golang.org/x/image/font"
	"golang.org/x/image/font/gofont/gobold"
	"golang.org/x/image/font/opentype"
	"golang.org/x/image/math/fixed"

	"office-mcp/internal/dna"
)

// MarkArt is the brand mark rendered for Office: the tile alone and the tile
// with the wordmark, each for light and for dark grounds, plus SVG sources.
type MarkArt struct {
	Tile, TileReversed     []byte // square PNGs
	Lockup, LockupReversed []byte // tile + wordmark PNGs
	LockupW, LockupH       int    // pixel size of the lockups (for aspect ratio)
	SVG, SVGReversed       string
}

func rgba(hex string) color.RGBA {
	c, _ := dna.ParseHex(hex)
	return color.RGBA{c.R, c.G, c.B, 255}
}

// loadFace opens the bold face of family at the given pixel size, falling
// back to the embedded Go Bold so the kit builds on machines without it.
func loadFace(family string, px float64) font.Face {
	var data []byte
	idx := 0
	if ff, ok := dna.FontFile(family, true, false); ok {
		if b, err := os.ReadFile(ff.Path); err == nil {
			data, idx = b, ff.Index
		}
	}
	if data == nil {
		data = gobold.TTF
	}
	coll, err := opentype.ParseCollection(data)
	if err != nil {
		coll, _ = opentype.ParseCollection(gobold.TTF)
		idx = 0
	}
	f, err := coll.Font(idx)
	if err != nil {
		f, _ = coll.Font(0)
	}
	face, _ := opentype.NewFace(f, &opentype.FaceOptions{Size: px, DPI: 72, Hinting: font.HintingNone})
	return face
}

// textWidth measures s with per-glyph tracking (in pixels).
func textWidth(face font.Face, s string, tracking float64) float64 {
	w := 0.0
	prev := rune(-1)
	for i, r := range s {
		if i > 0 {
			w += float64(face.Kern(prev, r)) / 64
			w += tracking
		}
		adv, _ := face.GlyphAdvance(r)
		w += float64(adv) / 64
		prev = r
	}
	return w
}

func drawText(dst *image.RGBA, face font.Face, s string, x, baseline, tracking float64, c color.RGBA) {
	d := font.Drawer{Dst: dst, Src: image.NewUniform(c), Face: face}
	pen := x
	prev := rune(-1)
	for i, r := range s {
		if i > 0 {
			pen += float64(face.Kern(prev, r))/64 + tracking
		}
		d.Dot = fixed.Point26_6{X: fixed.Int26_6(pen * 64), Y: fixed.Int26_6(baseline * 64)}
		d.DrawString(string(r))
		adv, _ := face.GlyphAdvance(r)
		pen += float64(adv) / 64
		prev = r
	}
}

// roundRect fills an anti-aliased rounded rectangle by coverage sampling.
func roundRect(dst *image.RGBA, x0, y0, w, h, r float64, c color.RGBA) {
	inside := func(px, py float64) bool {
		dx := math.Max(math.Max(x0+r-px, px-(x0+w-r)), 0)
		dy := math.Max(math.Max(y0+r-py, py-(y0+h-r)), 0)
		if px < x0 || px > x0+w || py < y0 || py > y0+h {
			return false
		}
		return dx*dx+dy*dy <= r*r
	}
	for y := int(y0); y < int(math.Ceil(y0+h)); y++ {
		for x := int(x0); x < int(math.Ceil(x0+w)); x++ {
			if !(image.Point{x, y}.In(dst.Bounds())) {
				continue
			}
			hits := 0
			for sy := 0; sy < 4; sy++ {
				for sx := 0; sx < 4; sx++ {
					if inside(float64(x)+(float64(sx)+0.5)/4, float64(y)+(float64(sy)+0.5)/4) {
						hits++
					}
				}
			}
			if hits == 0 {
				continue
			}
			a := float64(hits) / 16
			o := dst.RGBAAt(x, y)
			mix := func(dc, sc uint8) uint8 { return uint8(float64(sc)*a + float64(dc)*(1-a)) }
			oa := a + float64(o.A)/255*(1-a)
			dst.SetRGBA(x, y, color.RGBA{mix(o.R, c.R), mix(o.G, c.G), mix(o.B, c.B), uint8(oa * 255)})
		}
	}
}

func encode(img image.Image, scaleTo int) []byte {
	b := img.Bounds()
	if scaleTo > 0 && b.Dy() != scaleTo {
		w := b.Dx() * scaleTo / b.Dy()
		small := image.NewRGBA(image.Rect(0, 0, w, scaleTo))
		draw.CatmullRom.Scale(small, small.Bounds(), img, b, draw.Over, nil)
		img = small
	}
	var buf bytes.Buffer
	_ = png.Encode(&buf, img)
	return buf.Bytes()
}

// RenderMark draws the mark from its description. A brand with no discovered
// mark gets a monogram made from its initials in the accent colour.
func RenderMark(t Tokens) MarkArt {
	m := dna.Mark{Text: initials(t.Name), Fill: "#" + t.Accent, Ink: "#FFFFFF", RadiusRatio: 0.25, Weight: 800, TrackingEm: -0.04, TextRatio: 0.43}
	if l := t.Spec.Logo; l != nil && l.Synth != nil {
		m = *l.Synth
	}
	if m.TextRatio == 0 {
		m.TextRatio = 0.43
	}
	const side = 1024.0 // drawn large, scaled down for crisp edges
	word := t.Name
	tile := func(fill, ink color.RGBA) *image.RGBA {
		img := image.NewRGBA(image.Rect(0, 0, int(side), int(side)))
		roundRect(img, 0, 0, side, side, side*m.RadiusRatio, fill)
		face := loadFace(t.Display, side*m.TextRatio*1.12)
		track := side * m.TextRatio * m.TrackingEm
		w := textWidth(face, m.Text, track)
		met := face.Metrics()
		capH := float64(met.CapHeight) / 64
		if capH <= 0 {
			capH = side * m.TextRatio * 0.72
		}
		drawText(img, face, m.Text, (side-w)/2, (side+capH)/2, track, ink)
		return img
	}
	lockup := func(tileImg *image.RGBA, ink color.RGBA) (*image.RGBA, int, int) {
		face := loadFace(t.Display, side*0.62)
		track := side * 0.62 * -0.025
		w := textWidth(face, word, track)
		gap := side * 0.3
		W := int(side + gap + w + side*0.04)
		img := image.NewRGBA(image.Rect(0, 0, W, int(side)))
		draw.Draw(img, tileImg.Bounds(), tileImg, image.Point{}, draw.Src)
		capH := float64(face.Metrics().CapHeight) / 64
		if capH <= 0 {
			capH = side * 0.62 * 0.72
		}
		drawText(img, face, word, side+gap, (side+capH)/2, track, ink)
		return img, W, int(side)
	}
	fill, ink := rgba(m.Fill), rgba(m.Ink)
	white, deep, inkText := color.RGBA{255, 255, 255, 255}, rgba("#"+t.AccentDeep), rgba("#"+t.Ink)
	tl, tr := tile(fill, ink), tile(white, deep)
	l1, w, h := lockup(tl, inkText)
	l2, _, _ := lockup(tr, white)
	const outH = 256
	art := MarkArt{Tile: encode(tl, outH), TileReversed: encode(tr, outH), Lockup: encode(l1, outH), LockupReversed: encode(l2, outH),
		LockupW: w * outH / h, LockupH: outH}
	svg := func(tileFill, tileInk, wordInk string) string {
		return fmt.Sprintf(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 %d 100" role="img" aria-label="%s">`+
			`<rect width="100" height="100" rx="%.1f" fill="%s"/>`+
			`<text x="50" y="50" text-anchor="middle" dominant-baseline="central" font-family="'%s','%s',sans-serif" font-weight="%d" font-size="%.1f" letter-spacing="%.2f" fill="%s">%s</text>`+
			`<text x="130" y="50" dominant-baseline="central" font-family="'%s','%s',sans-serif" font-weight="800" font-size="62" letter-spacing="-1.5" fill="%s">%s</text></svg>`,
			130+len(word)*36, esc(word), 100*m.RadiusRatio, tileFill,
			esc(t.Spec.Font("display").Brand), esc(t.Display), m.Weight, 100*m.TextRatio*1.12, 100*m.TextRatio*m.TrackingEm, tileInk, esc(m.Text),
			esc(t.Spec.Font("display").Brand), esc(t.Display), wordInk, esc(word))
	}
	art.SVG = svg(m.Fill, m.Ink, "#"+t.Ink)
	art.SVGReversed = svg("#FFFFFF", "#"+t.AccentDeep, "#FFFFFF")
	return art
}

func initials(name string) string {
	out := ""
	for i, r := range name {
		if i == 0 || (r >= 'A' && r <= 'Z') {
			out += string(r)
		}
		if len(out) == 2 {
			break
		}
	}
	return out
}
