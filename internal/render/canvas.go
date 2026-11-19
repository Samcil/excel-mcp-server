package render

import (
	"bytes"
	"image"
	"image/color"
	"image/png"
	"strconv"

	"golang.org/x/image/font"
	"golang.org/x/image/math/fixed"
)

// canvas is an RGBA image with the few primitives the renderers need. Fills
// write Pix directly: a layout of a large sheet paints hundreds of thousands
// of small rectangles, where draw.Draw's per-call overhead would dominate.
type canvas struct {
	img *image.RGBA
}

func newCanvas(w, h int, bg color.RGBA) *canvas {
	c := &canvas{img: image.NewRGBA(image.Rect(0, 0, max(1, w), max(1, h)))}
	c.fill(c.img.Rect, bg)
	return c
}

// fill paints r, clipped to the image.
func (c *canvas) fill(r image.Rectangle, col color.RGBA) {
	r = r.Intersect(c.img.Rect)
	if r.Empty() {
		return
	}
	pix, stride := c.img.Pix, c.img.Stride
	row := pix[r.Min.Y*stride+r.Min.X*4 : r.Min.Y*stride+r.Max.X*4]
	for i := 0; i < len(row); i += 4 {
		row[i], row[i+1], row[i+2], row[i+3] = col.R, col.G, col.B, col.A
	}
	for y := r.Min.Y + 1; y < r.Max.Y; y++ {
		copy(pix[y*stride+r.Min.X*4:], row)
	}
}

func (c *canvas) hline(x0, x1, y int, col color.RGBA) { c.fill(image.Rect(x0, y, x1, y+1), col) }
func (c *canvas) vline(x, y0, y1 int, col color.RGBA) { c.fill(image.Rect(x, y0, x+1, y1), col) }

// outline draws a rectangle border of width w inside r.
func (c *canvas) outline(r image.Rectangle, w int, col color.RGBA) {
	c.fill(image.Rect(r.Min.X, r.Min.Y, r.Max.X, r.Min.Y+w), col)
	c.fill(image.Rect(r.Min.X, r.Max.Y-w, r.Max.X, r.Max.Y), col)
	c.fill(image.Rect(r.Min.X, r.Min.Y, r.Min.X+w, r.Max.Y), col)
	c.fill(image.Rect(r.Max.X-w, r.Min.Y, r.Max.X, r.Max.Y), col)
}

// dashH and dashV draw a dashed line of thickness w: on pixels, off pixels.
func (c *canvas) dashH(x0, x1, y, w, on, off int, col color.RGBA) {
	for x := x0; x < x1; x += on + off {
		c.fill(image.Rect(x, y, min(x+on, x1), y+w), col)
	}
}

func (c *canvas) dashV(x, y0, y1, w, on, off int, col color.RGBA) {
	for y := y0; y < y1; y += on + off {
		c.fill(image.Rect(x, y, x+w, min(y+on, y1)), col)
	}
}

// text draws s with its baseline at (x, y), clipped to clip.
func (c *canvas) text(f font.Face, x, y int, s string, col color.RGBA, clip image.Rectangle) {
	clip = clip.Intersect(c.img.Rect)
	if clip.Empty() || s == "" {
		return
	}
	d := font.Drawer{
		Dst:  c.img.SubImage(clip).(*image.RGBA),
		Src:  image.NewUniform(col),
		Face: f,
		Dot:  fixed.P(x, y),
	}
	d.DrawString(s)
}

// EncodePNG encodes img as PNG at the fastest compression level: these images
// are mostly flat colour, which compresses well even at that level.
func EncodePNG(img image.Image) ([]byte, error) {
	var buf bytes.Buffer
	enc := png.Encoder{CompressionLevel: png.BestSpeed}
	if err := enc.Encode(&buf, img); err != nil {
		return nil, err
	}
	return buf.Bytes(), nil
}

// hexColor parses "#RRGGBB"; ok is false for "" or anything malformed.
func hexColor(s string) (color.RGBA, bool) {
	if len(s) != 7 || s[0] != '#' {
		return color.RGBA{}, false
	}
	v, err := strconv.ParseUint(s[1:], 16, 32)
	if err != nil {
		return color.RGBA{}, false
	}
	return color.RGBA{uint8(v >> 16), uint8(v >> 8), uint8(v), 0xFF}, true
}

func rgb(v uint32) color.RGBA { return color.RGBA{uint8(v >> 16), uint8(v >> 8), uint8(v), 0xFF} }

// mix returns a blended towards b by t in [0, 1].
func mix(a, b color.RGBA, t float64) color.RGBA {
	l := func(x, y uint8) uint8 { return uint8(float64(x) + (float64(y)-float64(x))*t + 0.5) }
	return color.RGBA{l(a.R, b.R), l(a.G, b.G), l(a.B, b.B), 0xFF}
}

// inkOn picks black or white text for legibility on bg.
func inkOn(bg color.RGBA) color.RGBA {
	if 0.299*float64(bg.R)+0.587*float64(bg.G)+0.114*float64(bg.B) < 140 {
		return rgb(0xFFFFFF)
	}
	return rgb(0x111111)
}
