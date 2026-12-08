package pptx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"image"
	"image/color"
	_ "image/gif"
	_ "image/jpeg"
	"image/png"
	"math"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"sync"

	xdraw "golang.org/x/image/draw"
	"golang.org/x/image/font"
	"golang.org/x/image/font/gofont/gobold"
	"golang.org/x/image/font/gofont/gobolditalic"
	"golang.org/x/image/font/gofont/goitalic"
	"golang.org/x/image/font/gofont/goregular"
	"golang.org/x/image/font/opentype"
	"golang.org/x/image/math/fixed"

	"office-mcp/internal/brand"
)

type fontRole int

const (
	roleSans fontRole = iota
	roleSerif
	roleMono
)

var (
	ooxmlFontOnce sync.Once
	ooxmlFonts    [3][4]*opentype.Font // [role][regular, bold, italic, boldItalic]
)

func loadOOXMLSystemFont(candidates ...string) *opentype.Font {
	var dirs []string
	if runtime.GOOS == "windows" {
		win := os.Getenv("WINDIR")
		if win == "" {
			win = `C:\Windows`
		}
		dirs = append(dirs, filepath.Join(win, "Fonts"))
		if local := os.Getenv("LOCALAPPDATA"); local != "" {
			dirs = append(dirs, filepath.Join(local, "Microsoft", "Windows", "Fonts"))
		}
	} else if runtime.GOOS == "darwin" {
		dirs = append(dirs, "/System/Library/Fonts/Supplemental", "/Library/Fonts")
	} else {
		dirs = append(dirs, "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/TTF")
	}
	for _, d := range dirs {
		for _, c := range candidates {
			raw, err := os.ReadFile(filepath.Join(d, c))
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

func initOOXMLFonts() {
	ooxmlFontOnce.Do(func() {
		goBytes := [4][]byte{goregular.TTF, gobold.TTF, goitalic.TTF, gobolditalic.TTF}
		var goFallback [4]*opentype.Font
		for i := 0; i < 4; i++ {
			goFallback[i], _ = opentype.Parse(goBytes[i])
		}

		specs := [3][4][]string{
			// Sans (Plus Jakarta Sans / Segoe UI / Aptos / Calibri)
			{
				{"segoeui.ttf", "ArialNova.ttf", "calibri.ttf", "arial.ttf"},
				{"segoeuib.ttf", "ArialNova-Bold.ttf", "calibrib.ttf", "arialbd.ttf"},
				{"segoeuii.ttf", "ArialNova-Italic.ttf", "calibrii.ttf", "ariali.ttf"},
				{"segoeuiz.ttf", "ArialNova-BoldItalic.ttf", "calibriz.ttf", "arialbi.ttf"},
			},
			// Serif (Instrument Serif / Georgia Pro / Georgia / Cambria)
			{
				{"GeorgiaPro-Regular.ttf", "georgia.ttf", "times.ttf"},
				{"GeorgiaPro-Bold.ttf", "georgiab.ttf", "cambriab.ttf", "timesbd.ttf"},
				{"GeorgiaPro-Italic.ttf", "georgiai.ttf", "cambriai.ttf", "timesi.ttf"},
				{"GeorgiaPro-BoldItalic.ttf", "georgiaz.ttf", "cambriaz.ttf", "timesbi.ttf"},
			},
			// Mono (JetBrains Mono / Cascadia Mono / Consolas)
			{
				{"CascadiaMono.ttf", "consola.ttf", "cour.ttf"},
				{"CascadiaMonoBold.ttf", "consolab.ttf", "courbd.ttf"},
				{"CascadiaMonoItalic.ttf", "consolai.ttf", "couri.ttf"},
				{"consolaz.ttf", "courbi.ttf"},
			},
		}

		for r := 0; r < 3; r++ {
			for v := 0; v < 4; v++ {
				f := loadOOXMLSystemFont(specs[r][v]...)
				if f == nil && r > 0 {
					f = ooxmlFonts[0][v]
				}
				if f == nil {
					f = goFallback[v]
				}
				ooxmlFonts[r][v] = f
			}
		}
	})
}

func classifyFontRole(typeface string) fontRole {
	low := strings.ToLower(strings.TrimSpace(typeface))
	switch {
	case strings.Contains(low, "mono") || strings.Contains(low, "consol") || strings.Contains(low, "cascadia") || strings.Contains(low, "courier") || strings.Contains(low, "menlo"):
		return roleMono
	case strings.Contains(low, "serif") || strings.Contains(low, "georgia") || strings.Contains(low, "cambria") || strings.Contains(low, "garamond") || strings.Contains(low, "times"):
		return roleSerif
	default:
		return roleSans
	}
}

type faceCacheKey struct {
	role   fontRole
	style  int
	size64 int
}

type slideCanvas struct {
	img      *image.NRGBA
	scale    float64 // pixels per EMU
	ptToPx   float64 // pixels per point (1 pt = 12700 EMU)
	faces    map[faceCacheKey]font.Face
	fallback font.Face
}

func newSlideCanvas(wPx, hPx int, cxEMU float64) *slideCanvas {
	initOOXMLFonts()
	sc := float64(wPx) / cxEMU
	return &slideCanvas{
		img:    image.NewNRGBA(image.Rect(0, 0, wPx, hPx)),
		scale:  sc,
		ptToPx: sc * 12700.0,
		faces:  map[faceCacheKey]font.Face{},
	}
}

func (c *slideCanvas) close() {
	for _, f := range c.faces {
		_ = f.Close()
	}
}

func (c *slideCanvas) face(typeface string, bold, italic bool, sizePt float64) font.Face {
	role := classifyFontRole(typeface)
	st := 0
	if bold {
		st |= 1
	}
	if italic {
		st |= 2
	}
	pxSize := math.Max(7.0, sizePt*c.ptToPx)
	k := faceCacheKey{role: role, style: st, size64: int(math.Round(pxSize * 64))}
	if f, ok := c.faces[k]; ok {
		return f
	}
	fnt := ooxmlFonts[role][st]
	face, err := opentype.NewFace(fnt, &opentype.FaceOptions{Size: pxSize, DPI: 72, Hinting: font.HintingFull})
	if err != nil {
		face, _ = opentype.NewFace(ooxmlFonts[0][0], &opentype.FaceOptions{Size: pxSize, DPI: 72})
	}
	c.faces[k] = face
	return face
}

// fallbackSansFace provides glyphs like U+20B5 (₵) or ● when Georgia/Consolas lacks them.
func (c *slideCanvas) glyphFace(primary font.Face, bold, italic bool, sizePt float64, r rune) font.Face {
	if _, ok := primary.GlyphAdvance(r); ok {
		return primary
	}
	return c.face("Segoe UI", bold, italic, sizePt)
}

func (c *slideCanvas) emuX(v float64) int { return int(math.Round(v * c.scale)) }
func (c *slideCanvas) emuY(v float64) int { return int(math.Round(v * c.scale)) }

func parseColorHex(hex string, def color.NRGBA) color.NRGBA {
	h := brand.HexBare(hex)
	if len(h) != 6 {
		return def
	}
	r, g, b := brand.ParseHexRGB(h)
	return color.NRGBA{R: r, G: g, B: b, A: 255}
}

func (c *slideCanvas) fillRect(x0, y0, x1, y1 int, col color.NRGBA) {
	b := c.img.Bounds()
	if x0 < b.Min.X {
		x0 = b.Min.X
	}
	if y0 < b.Min.Y {
		y0 = b.Min.Y
	}
	if x1 > b.Max.X {
		x1 = b.Max.X
	}
	if y1 > b.Max.Y {
		y1 = b.Max.Y
	}
	if x1 <= x0 || y1 <= y0 || col.A == 0 {
		return
	}
	for y := y0; y < y1; y++ {
		for x := x0; x < x1; x++ {
			c.blendPixel(x, y, col)
		}
	}
}

func (c *slideCanvas) fillRoundRect(x0, y0, x1, y1, radius int, fill color.NRGBA, stroke *color.NRGBA, strokeW int) {
	if radius <= 1 {
		c.fillRect(x0, y0, x1, y1, fill)
		if stroke != nil && strokeW > 0 {
			c.strokeRect(x0, y0, x1, y1, strokeW, *stroke)
		}
		return
	}
	b := c.img.Bounds()
	ix0, iy0 := max(b.Min.X, x0), max(b.Min.Y, y0)
	ix1, iy1 := min(b.Max.X, x1), min(b.Max.Y, y1)
	cx, cy := float64(x0+x1)*0.5, float64(y0+y1)*0.5
	rad := math.Min(float64(radius), math.Min(float64(x1-x0)*0.5, float64(y1-y0)*0.5))
	hx, hy := float64(x1-x0)*0.5-rad, float64(y1-y0)*0.5-rad
	sw := float64(strokeW)

	for y := iy0; y < iy1; y++ {
		for x := ix0; x < ix1; x++ {
			dx := math.Abs(float64(x)+0.5-cx) - hx
			dy := math.Abs(float64(y)+0.5-cy) - hy
			dist := math.Hypot(math.Max(dx, 0), math.Max(dy, 0)) + math.Min(math.Max(dx, dy), 0) - rad
			if dist <= 0.5 {
				cov := math.Max(0, math.Min(1, 0.5-dist))
				col := fill
				if stroke != nil && sw > 0 && dist >= -sw {
					col = *stroke
				}
				col.A = uint8(math.Round(float64(col.A) * cov))
				c.blendPixel(x, y, col)
			}
		}
	}
}

func (c *slideCanvas) strokeRect(x0, y0, x1, y1, w int, col color.NRGBA) {
	if w < 1 {
		w = 1
	}
	c.fillRect(x0, y0, x1, y0+w, col)
	c.fillRect(x0, y1-w, x1, y1, col)
	c.fillRect(x0, y0, x0+w, y1, col)
	c.fillRect(x1-w, y0, x1, y1, col)
}

func (c *slideCanvas) drawLine(x0, y0, x1, y1 float64, width float64, col color.NRGBA, dashed bool) {
	dx, dy := x1-x0, y1-y0
	length := math.Hypot(dx, dy)
	if length < 0.5 {
		return
	}
	steps := int(math.Ceil(length * 2))
	half := math.Max(0.6, width*0.5)
	for i := 0; i <= steps; i++ {
		t := float64(i) / float64(steps)
		dist := t * length
		if dashed && int(dist/6)%2 == 1 {
			continue
		}
		px, py := x0+dx*t, y0+dy*t
		minX, maxX := int(math.Floor(px-half-1)), int(math.Ceil(px+half+1))
		minY, maxY := int(math.Floor(py-half-1)), int(math.Ceil(py+half+1))
		for y := minY; y <= maxY; y++ {
			for x := minX; x <= maxX; x++ {
				if x < 0 || y < 0 || x >= c.img.Bounds().Dx() || y >= c.img.Bounds().Dy() {
					continue
				}
				d := math.Hypot(float64(x)+0.5-px, float64(y)+0.5-py)
				if d <= half+0.5 {
					cov := math.Max(0, math.Min(1, half+0.5-d))
					cc := col
					cc.A = uint8(math.Round(float64(col.A) * cov * 0.65))
					c.blendPixel(x, y, cc)
				}
			}
		}
	}
}

func (c *slideCanvas) fillCircle(cx, cy, r float64, col color.NRGBA) {
	minX, maxX := int(math.Floor(cx-r-1)), int(math.Ceil(cx+r+1))
	minY, maxY := int(math.Floor(cy-r-1)), int(math.Ceil(cy+r+1))
	b := c.img.Bounds()
	for y := max(b.Min.Y, minY); y <= min(b.Max.Y-1, maxY); y++ {
		for x := max(b.Min.X, minX); x <= min(b.Max.X-1, maxX); x++ {
			d := math.Hypot(float64(x)+0.5-cx, float64(y)+0.5-cy)
			if d <= r+0.5 {
				cov := math.Max(0, math.Min(1, r+0.5-d))
				cc := col
				cc.A = uint8(math.Round(float64(col.A) * cov))
				c.blendPixel(x, y, cc)
			}
		}
	}
}

func (c *slideCanvas) blendPixel(x, y int, src color.NRGBA) {
	if src.A == 255 {
		c.img.SetNRGBA(x, y, src)
		return
	}
	if src.A == 0 {
		return
	}
	dst := c.img.NRGBAAt(x, y)
	sa := float64(src.A) / 255.0
	da := float64(dst.A) / 255.0
	outA := sa + da*(1-sa)
	if outA <= 0 {
		return
	}
	r := (float64(src.R)*sa + float64(dst.R)*da*(1-sa)) / outA
	g := (float64(src.G)*sa + float64(dst.G)*da*(1-sa)) / outA
	b := (float64(src.B)*sa + float64(dst.B)*da*(1-sa)) / outA
	c.img.SetNRGBA(x, y, color.NRGBA{
		R: uint8(math.Round(r)), G: uint8(math.Round(g)), B: uint8(math.Round(b)), A: uint8(math.Round(outA * 255)),
	})
}

type styledSpan struct {
	text     string
	typeface string
	sizePt   float64
	bold     bool
	italic   bool
	col      color.NRGBA
	trackPx  float64
}

type wrappedToken struct {
	text    string
	span    styledSpan
	widthPx float64
}

type wrappedLine struct {
	tokens    []wrappedToken
	widthPx   float64
	ascentPx  float64
	descentPx float64
	lineH     float64
	algn      string
	spcBefore float64
	spcAfter  float64
}

func (c *slideCanvas) measureString(s string, sp styledSpan) float64 {
	primary := c.face(sp.typeface, sp.bold, sp.italic, sp.sizePt)
	var total float64
	runes := []rune(s)
	for i, r := range runes {
		fc := c.glyphFace(primary, sp.bold, sp.italic, sp.sizePt, r)
		adv, ok := fc.GlyphAdvance(r)
		if !ok {
			adv, _ = fc.GlyphAdvance(' ')
		}
		total += float64(adv) / 64.0
		if i+1 < len(runes) {
			total += sp.trackPx
		}
	}
	return total
}

func (c *slideCanvas) drawSpanString(s string, xPx, baselineY float64, sp styledSpan, clip image.Rectangle) float64 {
	primary := c.face(sp.typeface, sp.bold, sp.italic, sp.sizePt)
	src := image.NewUniform(sp.col)
	curX := xPx
	for _, r := range s {
		fc := c.glyphFace(primary, sp.bold, sp.italic, sp.sizePt, r)
		adv, ok := fc.GlyphAdvance(r)
		if !ok {
			adv, _ = fc.GlyphAdvance(' ')
		}
		if int(curX) >= clip.Min.X-40 && int(curX) <= clip.Max.X+20 && int(baselineY) >= clip.Min.Y-20 && int(baselineY) <= clip.Max.Y+40 {
			d := &font.Drawer{
				Dst:  c.img,
				Src:  src,
				Face: fc,
				Dot:  fixed.Point26_6{X: fixed.Int26_6(math.Round(curX * 64)), Y: fixed.Int26_6(math.Round(baselineY * 64))},
			}
			d.DrawString(string(r))
		}
		curX += float64(adv)/64.0 + sp.trackPx
	}
	return curX
}

// RenderSlideOOXML renders a 1-based slide from a .pptx/.potx file in pure Go
// (zero PowerPoint COM required) and returns a crisp PNG byte slice.
func RenderSlideOOXML(deckPath string, slideNum, widthPx int) ([]byte, error) {
	if widthPx < 200 {
		widthPx = 1600
	}
	raw, err := os.ReadFile(deckPath)
	if err != nil {
		return nil, err
	}
	pkg, err := openOPC(raw)
	if err != nil {
		return nil, err
	}

	presPart := "ppt/presentation.xml"
	if r, ok := pkg.relOfType("", relOfficeDocument); ok {
		presPart = r.Target
	}
	presDoc, err := pkg.xml(presPart)
	if err != nil {
		return nil, err
	}
	cxEMU, cyEMU := 12192000.0, 6858000.0
	if sz := presDoc.child("sldSz"); sz != nil {
		if v, err := strconv.ParseFloat(sz.attr("cx"), 64); err == nil && v > 0 {
			cxEMU = v
		}
		if v, err := strconv.ParseFloat(sz.attr("cy"), 64); err == nil && v > 0 {
			cyEMU = v
		}
	}

	presRels, err := pkg.relsOf(presPart)
	if err != nil {
		return nil, err
	}
	var slideParts []string
	if lst := presDoc.child("sldIdLst"); lst != nil {
		for _, id := range lst.children("sldId") {
			for _, at := range id.Attr {
				if at.Name.Local == "id" && at.Name.Space != "" {
					if r, ok := presRels[at.Value]; ok {
						slideParts = append(slideParts, r.Target)
					}
				}
			}
		}
	}
	if slideNum < 1 || slideNum > len(slideParts) {
		return nil, fmt.Errorf("slide %d out of range (1..%d)", slideNum, len(slideParts))
	}
	slidePart := slideParts[slideNum-1]
	sldDoc, err := pkg.xml(slidePart)
	if err != nil {
		return nil, err
	}
	sldRels, _ := pkg.relsOf(slidePart)

	heightPx := max(100, int(math.Round(float64(widthPx)*(cyEMU/cxEMU))))
	cv := newSlideCanvas(widthPx, heightPx, cxEMU)
	defer cv.close()

	// 1. Background fill (slide <p:bg>, fallback to layout <p:bg>, fallback to white).
	bgCol := color.NRGBA{R: 255, G: 255, B: 255, A: 255}
	if hex := extractBgHex(sldDoc); hex != "" {
		bgCol = parseColorHex(hex, bgCol)
	} else if lr, ok := pkg.relOfType(slidePart, relSlideLayout); ok && !lr.External {
		if lDoc, err := pkg.xml(lr.Target); err == nil {
			if hex := extractBgHex(lDoc); hex != "" {
				bgCol = parseColorHex(hex, bgCol)
			}
		}
	}
	cv.fillRect(0, 0, widthPx, heightPx, bgCol)

	defaultInk := color.NRGBA{R: 15, G: 23, B: 42, A: 255}
	if (int(bgCol.R)+int(bgCol.G)+int(bgCol.B))/3 < 85 {
		defaultInk = color.NRGBA{R: 255, G: 255, B: 255, A: 255}
	}

	// 2. Render shapes in exact document z-order.
	tree := sldDoc.child("cSld").child("spTree")
	if tree != nil {
		cv.renderShapeList(pkg, slidePart, sldRels, tree.Kids, defaultInk)
	}

	var out bytes.Buffer
	if err := png.Encode(&out, cv.img); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

func extractBgHex(doc *node) string {
	bg := doc.child("cSld").child("bg")
	if bg == nil {
		return ""
	}
	if clr := bg.find("srgbClr"); clr != nil {
		return clr.attr("val")
	}
	return ""
}

func parseNodeXfrm(spPr *node) (x, y, cx, cy float64, ok bool) {
	xf := spPr.child("xfrm")
	if xf == nil {
		return 0, 0, 0, 0, false
	}
	off, ext := xf.child("off"), xf.child("ext")
	if off == nil || ext == nil {
		return 0, 0, 0, 0, false
	}
	x, _ = strconv.ParseFloat(off.attr("x"), 64)
	y, _ = strconv.ParseFloat(off.attr("y"), 64)
	cx, _ = strconv.ParseFloat(ext.attr("cx"), 64)
	cy, _ = strconv.ParseFloat(ext.attr("cy"), 64)
	return x, y, cx, cy, cx > 0 && cy > 0
}

func extractSolidHex(n *node) (string, bool) {
	if n == nil || n.child("noFill") != nil {
		return "", false
	}
	if sf := n.child("solidFill"); sf != nil {
		if c := sf.child("srgbClr"); c != nil {
			return c.attr("val"), true
		}
	}
	return "", false
}

func (c *slideCanvas) renderShapeList(pkg *opc, slidePart string, rels map[string]rel, kids []*node, defInk color.NRGBA) {
	for _, k := range kids {
		switch k.Local {
		case "sp":
			c.renderSp(k, defInk)
		case "pic":
			c.renderPic(pkg, rels, k)
		case "graphicFrame":
			c.renderGraphicFrame(pkg, rels, k, defInk)
		case "grpSp":
			c.renderShapeList(pkg, slidePart, rels, k.Kids, defInk)
		}
	}
}

func (c *slideCanvas) renderSp(sp *node, defInk color.NRGBA) {
	spPr := sp.child("spPr")
	x, y, cx, cy, ok := parseNodeXfrm(spPr)
	if !ok {
		return
	}
	x0, y0 := c.emuX(x), c.emuY(y)
	x1, y1 := c.emuX(x+cx), c.emuY(y+cy)

	prst := spPr.child("prstGeom").attr("prst")
	radius := 0
	if prst == "roundRect" {
		radius = max(4, int(float64(min(x1-x0, y1-y0))*0.08))
	}

	var strokeCol *color.NRGBA
	strokeW := 0
	if ln := spPr.child("ln"); ln != nil {
		if hx, has := extractSolidHex(ln); has {
			sc := parseColorHex(hx, defInk)
			strokeCol = &sc
			wEMU, _ := strconv.ParseFloat(ln.attr("w"), 64)
			if wEMU <= 0 {
				wEMU = 12700
			}
			strokeW = max(1, c.emuX(wEMU))
		}
	}

	if hx, has := extractSolidHex(spPr); has {
		fill := parseColorHex(hx, color.NRGBA{})
		c.fillRoundRect(x0, y0, x1, y1, radius, fill, strokeCol, strokeW)
	} else if strokeCol != nil && strokeW > 0 {
		c.strokeRect(x0, y0, x1, y1, strokeW, *strokeCol)
	}

	if txBody := sp.child("txBody"); txBody != nil {
		c.renderTxBody(txBody, x, y, cx, cy, defInk)
	}
}

func (c *slideCanvas) renderPic(pkg *opc, rels map[string]rel, pic *node) {
	spPr := pic.child("spPr")
	x, y, cx, cy, ok := parseNodeXfrm(spPr)
	if !ok {
		return
	}
	embed := ""
	if blip := pic.child("blipFill").child("blip"); blip != nil {
		for _, a := range blip.Attr {
			if a.Name.Local == "embed" {
				embed = a.Value
				break
			}
		}
	}
	r, ok := rels[embed]
	if !ok || r.External {
		return
	}
	imgBytes, err := pkg.read(r.Target)
	if err != nil {
		return
	}
	srcImg, _, err := image.Decode(bytes.NewReader(imgBytes))
	if err != nil {
		return
	}
	dstRect := image.Rect(c.emuX(x), c.emuY(y), c.emuX(x+cx), c.emuY(y+cy))
	if dstRect.Dx() <= 0 || dstRect.Dy() <= 0 {
		return
	}
	xdraw.CatmullRom.Scale(c.img, dstRect, srcImg, srcImg.Bounds(), xdraw.Over, nil)

	if ln := spPr.child("ln"); ln != nil {
		if hx, has := extractSolidHex(ln); has {
			sc := parseColorHex(hx, color.NRGBA{})
			wEMU, _ := strconv.ParseFloat(ln.attr("w"), 64)
			c.strokeRect(dstRect.Min.X, dstRect.Min.Y, dstRect.Max.X, dstRect.Max.Y, max(1, c.emuX(wEMU)), sc)
		}
	}
}

func (c *slideCanvas) renderTxBody(txBody *node, xEMU, yEMU, cxEMU, cyEMU float64, defInk color.NRGBA) {
	bodyPr := txBody.child("bodyPr")
	lIns, tIns, rIns, bIns := 91440.0, 45720.0, 91440.0, 45720.0
	anchor := "t"
	if bodyPr != nil {
		if v, err := strconv.ParseFloat(bodyPr.attr("lIns"), 64); err == nil {
			lIns = v
		}
		if v, err := strconv.ParseFloat(bodyPr.attr("tIns"), 64); err == nil {
			tIns = v
		}
		if v, err := strconv.ParseFloat(bodyPr.attr("rIns"), 64); err == nil {
			rIns = v
		}
		if v, err := strconv.ParseFloat(bodyPr.attr("bIns"), 64); err == nil {
			bIns = v
		}
		if a := bodyPr.attr("anchor"); a != "" {
			anchor = a
		}
	}

	boxX0 := float64(c.emuX(xEMU + lIns))
	boxY0 := float64(c.emuY(yEMU + tIns))
	boxX1 := float64(c.emuX(xEMU + cxEMU - rIns))
	boxY1 := float64(c.emuY(yEMU + cyEMU - bIns))
	maxW := math.Max(16, boxX1-boxX0)

	var lines []wrappedLine
	for _, p := range txBody.children("p") {
		pPr := p.child("pPr")
		algn := "l"
		spcBeforePx, spcAfterPx := 0.0, 0.0
		lnSpcMult := 1.18
		if pPr != nil {
			if a := pPr.attr("algn"); a != "" {
				algn = a
			}
			if v, err := strconv.ParseFloat(pPr.attr("spcBefore"), 64); err == nil {
				spcBeforePx = (v / 100.0) * c.ptToPx
			} else if pts := pPr.path("spcBef", "spcPts"); pts != nil {
				if v, err := strconv.ParseFloat(pts.attr("val"), 64); err == nil {
					spcBeforePx = (v / 100.0) * c.ptToPx
				}
			}
			if v, err := strconv.ParseFloat(pPr.attr("spcAfter"), 64); err == nil {
				spcAfterPx = (v / 100.0) * c.ptToPx
			} else if pts := pPr.path("spcAft", "spcPts"); pts != nil {
				if v, err := strconv.ParseFloat(pts.attr("val"), 64); err == nil {
					spcAfterPx = (v / 100.0) * c.ptToPx
				}
			}
			if v, err := strconv.ParseFloat(pPr.attr("lnSpc"), 64); err == nil && v > 50000 {
				lnSpcMult = v / 100000.0
			} else if pct := pPr.path("lnSpc", "spcPct"); pct != nil {
				if v, err := strconv.ParseFloat(pct.attr("val"), 64); err == nil && v > 50000 {
					lnSpcMult = v / 100000.0
				}
			}
		}

		var spans []styledSpan
		for _, k := range p.Kids {
			switch k.Local {
			case "r", "fld":
				txt := k.child("t").text()
				if txt == "" {
					continue
				}
				rPr := k.child("rPr")
				szPt := 13.0
				bold, italic := false, false
				tf := "Segoe UI"
				col := defInk
				trackPx := 0.0
				if rPr != nil {
					if v, err := strconv.ParseFloat(rPr.attr("sz"), 64); err == nil && v > 0 {
						szPt = v / 100.0
					}
					bold = rPr.attr("b") == "1" || rPr.attr("b") == "true"
					italic = rPr.attr("i") == "1" || rPr.attr("i") == "true"
					if lat := rPr.child("latin"); lat != nil && lat.attr("typeface") != "" {
						tf = lat.attr("typeface")
					}
					if hx, has := extractSolidHex(rPr); has {
						col = parseColorHex(hx, defInk)
					}
					if v, err := strconv.ParseFloat(rPr.attr("spc"), 64); err == nil && v != 0 {
						trackPx = (v / 100.0) * c.ptToPx
					}
				}
				spans = append(spans, styledSpan{text: txt, typeface: tf, sizePt: szPt, bold: bold, italic: italic, col: col, trackPx: trackPx})
			case "br":
				spans = append(spans, styledSpan{text: "\n", typeface: "Segoe UI", sizePt: 12, col: defInk})
			}
		}
		if len(spans) == 0 {
			continue
		}

		pLines := c.wrapParagraphSpans(spans, maxW, algn, lnSpcMult)
		if len(pLines) > 0 {
			pLines[0].spcBefore = spcBeforePx
			pLines[len(pLines)-1].spcAfter = spcAfterPx
			lines = append(lines, pLines...)
		}
	}

	if len(lines) == 0 {
		return
	}

	totalH := 0.0
	for i, ln := range lines {
		totalH += ln.spcBefore + ln.lineH
		if i+1 < len(lines) {
			totalH += ln.spcAfter
		}
	}

	curY := boxY0
	availH := boxY1 - boxY0
	switch anchor {
	case "ctr":
		if totalH < availH {
			curY = boxY0 + (availH-totalH)*0.5
		}
	case "b":
		if totalH < availH {
			curY = boxY1 - totalH
		}
	}

	clip := image.Rect(c.emuX(xEMU)-4, c.emuY(yEMU)-4, c.emuX(xEMU+cxEMU)+8, c.emuY(yEMU+cyEMU)+8)
	for _, ln := range lines {
		curY += ln.spcBefore
		startX := boxX0
		switch ln.algn {
		case "ctr":
			startX = boxX0 + (maxW-ln.widthPx)*0.5
		case "r":
			startX = boxX1 - ln.widthPx
		}
		baseY := curY + ln.ascentPx
		xCursor := startX
		for _, tok := range ln.tokens {
			xCursor = c.drawSpanString(tok.text, xCursor, baseY, tok.span, clip)
		}
		curY += ln.lineH + ln.spcAfter
	}
}

func (c *slideCanvas) wrapParagraphSpans(spans []styledSpan, maxW float64, algn string, lnSpcMult float64) []wrappedLine {
	var rawTokens []wrappedToken
	for _, sp := range spans {
		if sp.text == "\n" {
			rawTokens = append(rawTokens, wrappedToken{text: "\n", span: sp})
			continue
		}
		// Tokenize preserving whitespace chunks so multi-space receipt padding & words stay intact.
		s := sp.text
		i := 0
		for i < len(s) {
			isSpace := s[i] == ' ' || s[i] == '\t'
			j := i + 1
			for j < len(s) && ((s[j] == ' ' || s[j] == '\t') == isSpace) {
				j++
			}
			chunk := s[i:j]
			rawTokens = append(rawTokens, wrappedToken{text: chunk, span: sp, widthPx: c.measureString(chunk, sp)})
			i = j
		}
	}

	var out []wrappedLine
	var cur []wrappedToken
	curW := 0.0

	flush := func() {
		if len(cur) == 0 {
			return
		}
		// Trim trailing pure-space token if line wrapped.
		for len(cur) > 1 && strings.TrimSpace(cur[len(cur)-1].text) == "" {
			curW -= cur[len(cur)-1].widthPx
			cur = cur[:len(cur)-1]
		}
		maxAsc, maxDesc, maxPt := 8.0, 3.0, 10.0
		for _, t := range cur {
			fc := c.face(t.span.typeface, t.span.bold, t.span.italic, t.span.sizePt)
			m := fc.Metrics()
			asc := float64(m.Ascent) / 64.0
			desc := float64(m.Descent) / 64.0
			if asc > maxAsc {
				maxAsc = asc
			}
			if desc > maxDesc {
				maxDesc = desc
			}
			if t.span.sizePt > maxPt {
				maxPt = t.span.sizePt
			}
		}
		lh := math.Max(maxAsc+maxDesc, maxPt*c.ptToPx*lnSpcMult)
		out = append(out, wrappedLine{
			tokens: cur, widthPx: curW, ascentPx: maxAsc, descentPx: maxDesc, lineH: lh, algn: algn,
		})
		cur = nil
		curW = 0
	}

	for _, tok := range rawTokens {
		if tok.text == "\n" {
			flush()
			continue
		}
		isSpace := strings.TrimSpace(tok.text) == ""
		if len(cur) == 0 && isSpace && len(out) > 0 {
			continue
		}
		if len(cur) > 0 && !isSpace && curW+tok.widthPx > maxW+1.5 {
			flush()
		}
		cur = append(cur, tok)
		curW += tok.widthPx
	}
	flush()
	return out
}

func (c *slideCanvas) renderGraphicFrame(pkg *opc, rels map[string]rel, gf *node, defInk color.NRGBA) {
	x, y, cx, cy, ok := parseNodeXfrm(gf)
	if !ok {
		return
	}
	if tbl := gf.find("tbl"); tbl != nil {
		c.renderTableNode(tbl, x, y, cx, cy, defInk)
		return
	}
	if chRef := gf.find("chart"); chRef != nil {
		rid := ""
		for _, a := range chRef.Attr {
			if a.Name.Local == "id" {
				rid = a.Value
				break
			}
		}
		if r, exists := rels[rid]; exists && !r.External {
			if chDoc, err := pkg.xml(r.Target); err == nil {
				c.renderChartNode(chDoc, x, y, cx, cy, defInk)
			}
		}
	}
}

func (c *slideCanvas) renderTableNode(tbl *node, xEMU, yEMU, cxEMU, cyEMU float64, defInk color.NRGBA) {
	var colWidths []float64
	sumW := 0.0
	for _, gc := range tbl.child("tblGrid").children("gridCol") {
		w, _ := strconv.ParseFloat(gc.attr("w"), 64)
		colWidths = append(colWidths, w)
		sumW += w
	}
	rows := tbl.children("tr")
	if len(rows) == 0 || len(colWidths) == 0 {
		return
	}
	if sumW > 0 {
		scale := cxEMU / sumW
		for i := range colWidths {
			colWidths[i] *= scale
		}
	}

	curY := yEMU
	for _, tr := range rows {
		rh, _ := strconv.ParseFloat(tr.attr("h"), 64)
		if rh <= 0 {
			rh = cyEMU / float64(len(rows))
		}
		curX := xEMU
		cells := tr.children("tc")
		for ci := 0; ci < min(len(cells), len(colWidths)); ci++ {
			tc := cells[ci]
			cw := colWidths[ci]
			tcPr := tc.child("tcPr")

			x0, y0 := c.emuX(curX), c.emuY(curY)
			x1, y1 := c.emuX(curX+cw), c.emuY(curY+rh)

			if hx, has := extractSolidHex(tcPr); has {
				c.fillRect(x0, y0, x1, y1, parseColorHex(hx, color.NRGBA{}))
			}
			if lnT := tcPr.child("lnT"); lnT != nil {
				if hx, has := extractSolidHex(lnT); has {
					wE, _ := strconv.ParseFloat(lnT.attr("w"), 64)
					c.fillRect(x0, y0, x1, y0+max(1, c.emuY(wE)), parseColorHex(hx, defInk))
				}
			}
			if lnB := tcPr.child("lnB"); lnB != nil {
				if hx, has := extractSolidHex(lnB); has {
					wE, _ := strconv.ParseFloat(lnB.attr("w"), 64)
					bh := max(1, c.emuY(wE))
					c.fillRect(x0, y1-bh, x1, y1, parseColorHex(hx, defInk))
				}
			}
			if tx := tc.child("txBody"); tx != nil {
				marL, marR, marT, marB := 95250.0, 95250.0, 38100.0, 38100.0
				if tcPr != nil {
					if v, err := strconv.ParseFloat(tcPr.attr("marL"), 64); err == nil {
						marL = v
					}
					if v, err := strconv.ParseFloat(tcPr.attr("marR"), 64); err == nil {
						marR = v
					}
					if v, err := strconv.ParseFloat(tcPr.attr("marT"), 64); err == nil {
						marT = v
					}
					if v, err := strconv.ParseFloat(tcPr.attr("marB"), 64); err == nil {
						marB = v
					}
				}
				// Override bodyPr insets with tcPr cell margins.
				bp := tx.child("bodyPr")
				if bp == nil {
					tx.Kids = append([]*node{{Local: "bodyPr"}}, tx.Kids...)
					bp = tx.Kids[0]
				}
				bp.Attr = []xml.Attr{
					makeXMLAttr("lIns", fmt.Sprintf("%.0f", marL)),
					makeXMLAttr("rIns", fmt.Sprintf("%.0f", marR)),
					makeXMLAttr("tIns", fmt.Sprintf("%.0f", marT)),
					makeXMLAttr("bIns", fmt.Sprintf("%.0f", marB)),
					makeXMLAttr("anchor", "ctr"),
				}
				c.renderTxBody(tx, curX, curY, cw, rh, defInk)
			}
			curX += cw
		}
		curY += rh
	}
}

func makeXMLAttr(local, val string) xml.Attr {
	return xml.Attr{Name: xml.Name{Local: local}, Value: val}
}

func (c *slideCanvas) renderChartNode(chDoc *node, xEMU, yEMU, cxEMU, cyEMU float64, defInk color.NRGBA) {
	parsed := parseChart(chDoc)
	if parsed == nil || len(parsed.Series) == 0 {
		return
	}

	x0 := float64(c.emuX(xEMU))
	y0 := float64(c.emuY(yEMU))
	w := float64(c.emuX(cxEMU))
	h := float64(c.emuY(cyEMU))
	clip := image.Rect(int(x0)-4, int(y0)-4, int(x0+w)+8, int(y0+h)+8)

	isDark := (int(defInk.R)+int(defInk.G)+int(defInk.B))/3 > 180
	panelBg := color.NRGBA{R: 255, G: 255, B: 255, A: 255}
	borderCol := color.NRGBA{R: 220, G: 230, B: 248, A: 255}
	mutedCol := color.NRGBA{R: 71, G: 85, B: 105, A: 255}
	gridCol := color.NRGBA{R: 226, G: 234, B: 248, A: 255}
	if isDark {
		panelBg = color.NRGBA{R: 15, G: 32, B: 88, A: 255}
		borderCol = color.NRGBA{R: 38, G: 62, B: 128, A: 255}
		mutedCol = color.NRGBA{R: 186, G: 208, B: 245, A: 255}
		gridCol = color.NRGBA{R: 36, G: 59, B: 122, A: 255}
	}
	c.fillRoundRect(int(x0), int(y0), int(x0+w), int(y0+h), max(4, int(10*c.ptToPx)), panelBg, &borderCol, 1)

	// Extract actual series srgbClr fills and formatCode from chart XML.
	var serColors []color.NRGBA
	defaultCols := []string{"1E40AF", "0D1F59", "60A5FA", "16A34A", "D97706"}
	if isDark {
		defaultCols = []string{"93C5FD", "3B82F6", "5EF2A8", "F0B93A", "FFFFFF"}
	}
	valFormat := ""
	plot := chDoc.child("chart").child("plotArea")
	sIdx := 0
	if plot != nil {
		for _, pk := range plot.Kids {
			if !strings.HasSuffix(pk.Local, "Chart") {
				continue
			}
			for _, ser := range pk.children("ser") {
				hx := defaultCols[sIdx%len(defaultCols)]
				if clr := ser.child("spPr").find("srgbClr"); clr != nil && clr.attr("val") != "" {
					hx = clr.attr("val")
				}
				serColors = append(serColors, parseColorHex(hx, defInk))
				if valFormat == "" {
					if fc := ser.find("formatCode"); fc != nil {
						valFormat = strings.TrimSpace(fc.text())
					}
				}
				sIdx++
			}
		}
	}

	pad := 16.0 * c.ptToPx
	topY := y0 + pad
	if parsed.Title != "" {
		sp := styledSpan{text: parsed.Title, typeface: "Segoe UI", sizePt: 11.5, bold: true, col: defInk}
		c.drawSpanString(parsed.Title, x0+pad, topY+11.5*c.ptToPx, sp, clip)
		topY += 20.0 * c.ptToPx
	}

	// Series legend row
	if len(parsed.Series) > 1 {
		lx := x0 + pad
		swSz := int(8 * c.ptToPx)
		for i, sr := range parsed.Series {
			col := serColors[i%len(serColors)]
			c.fillRect(int(lx), int(topY+2*c.ptToPx), int(lx)+swSz, int(topY+2*c.ptToPx)+swSz, col)
			lx += float64(swSz) + 5*c.ptToPx
			sp := styledSpan{text: sr.Name, typeface: "Segoe UI", sizePt: 8.8, col: mutedCol}
			lx = c.drawSpanString(sr.Name, lx, topY+9.5*c.ptToPx, sp, clip) + 14*c.ptToPx
		}
		topY += 18.0 * c.ptToPx
	}

	cats := parsed.Series[0].Categories
	nCats := len(cats)
	if nCats == 0 {
		nCats = len(parsed.Series[0].Values)
	}
	if nCats == 0 {
		return
	}

	vals := make([][]float64, len(parsed.Series))
	maxVal := 0.0
	isStacked := strings.Contains(parsed.Type, "stacked")
	for si, sr := range parsed.Series {
		vals[si] = make([]float64, nCats)
		for ci := 0; ci < min(nCats, len(sr.Values)); ci++ {
			v, _ := strconv.ParseFloat(strings.TrimSpace(sr.Values[ci]), 64)
			vals[si][ci] = v
			if !isStacked && v > maxVal {
				maxVal = v
			}
		}
	}
	if isStacked {
		for ci := 0; ci < nCats; ci++ {
			sum := 0.0
			for si := range vals {
				sum += math.Max(0, vals[si][ci])
			}
			if sum > maxVal {
				maxVal = sum
			}
		}
	}
	if maxVal <= 0 {
		maxVal = 1.0
	}
	niceMax := niceAxisCeiling(maxVal * 1.14)

	isHorizBar := parsed.Type == "bar"
	leftAxisW := 44.0 * c.ptToPx
	if isHorizBar {
		maxCatW := 50.0 * c.ptToPx
		lblSpan := styledSpan{typeface: "Segoe UI", sizePt: 8.8, bold: true, col: mutedCol}
		for _, ct := range cats {
			if cw := c.measureString(ct, lblSpan); cw+12*c.ptToPx > maxCatW {
				maxCatW = cw + 12*c.ptToPx
			}
		}
		leftAxisW = math.Min(w*0.36, maxCatW)
	}

	plotX0 := x0 + pad + leftAxisW
	plotX1 := x0 + w - pad - 12*c.ptToPx
	plotY0 := topY + 8*c.ptToPx
	plotY1 := y0 + h - pad - 20*c.ptToPx
	plotW := math.Max(40, plotX1-plotX0)
	plotH := math.Max(40, plotY1-plotY0)

	if isHorizBar {
		// Vertical gridlines + horizontal bars
		ticks := 4
		for t := 0; t <= ticks; t++ {
			tv := niceMax * float64(t) / float64(ticks)
			gx := plotX0 + plotW*(float64(t)/float64(ticks))
			c.drawLine(gx, plotY0, gx, plotY1, 1.0, gridCol, t > 0)
			lbl := formatChartTick(tv, valFormat)
			sp := styledSpan{text: lbl, typeface: "Consolas", sizePt: 8.0, col: mutedCol}
			lw := c.measureString(lbl, sp)
			c.drawSpanString(lbl, gx-lw*0.5, plotY1+13*c.ptToPx, sp, clip)
		}

		bandH := plotH / float64(nCats)
		nSer := len(vals)
		barGroupH := bandH * 0.62
		eachH := barGroupH / float64(nSer)
		for ci := 0; ci < nCats; ci++ {
			cyCenter := plotY0 + (float64(ci)+0.5)*bandH
			if ci < len(cats) {
				sp := styledSpan{text: cats[ci], typeface: "Segoe UI", sizePt: 8.8, bold: true, col: defInk}
				lw := c.measureString(cats[ci], sp)
				c.drawSpanString(cats[ci], plotX0-8*c.ptToPx-lw, cyCenter+3.2*c.ptToPx, sp, clip)
			}
			for si := 0; si < nSer; si++ {
				v := math.Max(0, vals[si][ci])
				bw := (v / niceMax) * plotW
				by0 := cyCenter - barGroupH*0.5 + float64(si)*eachH
				by1 := by0 + eachH - 1.5
				c.fillRect(int(plotX0), int(by0), int(plotX0+bw), int(math.Max(by0+2, by1)), serColors[si%len(serColors)])
				if nSer == 1 {
					vLbl := formatChartTick(v, valFormat)
					sp := styledSpan{text: vLbl, typeface: "Consolas", sizePt: 8.2, bold: true, col: defInk}
					c.drawSpanString(vLbl, plotX0+bw+5*c.ptToPx, by0+eachH*0.72, sp, clip)
				}
			}
		}
		return
	}

	// Horizontal gridlines + Y-axis labels for column, stacked_column, and line charts
	ticks := 4
	for t := 0; t <= ticks; t++ {
		tv := niceMax * float64(t) / float64(ticks)
		gy := plotY1 - plotH*(float64(t)/float64(ticks))
		c.drawLine(plotX0, gy, plotX1, gy, 1.0, gridCol, t > 0)
		lbl := formatChartTick(tv, valFormat)
		sp := styledSpan{text: lbl, typeface: "Consolas", sizePt: 8.0, col: mutedCol}
		lw := c.measureString(lbl, sp)
		c.drawSpanString(lbl, plotX0-7*c.ptToPx-lw, gy+3*c.ptToPx, sp, clip)
	}

	bandW := plotW / float64(nCats)
	for ci := 0; ci < nCats && ci < len(cats); ci++ {
		cxCenter := plotX0 + (float64(ci)+0.5)*bandW
		sp := styledSpan{text: cats[ci], typeface: "Segoe UI", sizePt: 8.8, bold: true, col: defInk}
		lw := c.measureString(cats[ci], sp)
		c.drawSpanString(cats[ci], cxCenter-lw*0.5, plotY1+14*c.ptToPx, sp, clip)
	}

	if strings.Contains(parsed.Type, "line") {
		for si := range vals {
			col := serColors[si%len(serColors)]
			var pts [][2]float64
			for ci := 0; ci < nCats; ci++ {
				px := plotX0 + (float64(ci)+0.5)*bandW
				py := plotY1 - (math.Max(0, vals[si][ci])/niceMax)*plotH
				pts = append(pts, [2]float64{px, py})
			}
			for i := 0; i+1 < len(pts); i++ {
				c.drawLine(pts[i][0], pts[i][1], pts[i+1][0], pts[i+1][1], 2.4*c.ptToPx, col, false)
			}
			for i, pt := range pts {
				c.fillCircle(pt[0], pt[1], 4.2*c.ptToPx, color.NRGBA{R: 255, G: 255, B: 255, A: 255})
				c.fillCircle(pt[0], pt[1], 3.0*c.ptToPx, col)
				if len(vals) <= 2 {
					vLbl := formatChartTick(vals[si][i], valFormat)
					sp := styledSpan{text: vLbl, typeface: "Consolas", sizePt: 8.0, bold: true, col: defInk}
					lw := c.measureString(vLbl, sp)
					c.drawSpanString(vLbl, pt[0]-lw*0.5, pt[1]-7*c.ptToPx, sp, clip)
				}
			}
		}
		return
	}

	if isStacked {
		barW := bandW * 0.52
		for ci := 0; ci < nCats; ci++ {
			cxCenter := plotX0 + (float64(ci)+0.5)*bandW
			bx0, bx1 := int(cxCenter-barW*0.5), int(cxCenter+barW*0.5)
			curBottom := plotY1
			sum := 0.0
			for si := range vals {
				v := math.Max(0, vals[si][ci])
				sum += v
				sh := (v / niceMax) * plotH
				top := curBottom - sh
				if sh >= 1 {
					c.fillRect(bx0, int(top), bx1, int(curBottom), serColors[si%len(serColors)])
				}
				curBottom = top
			}
			vLbl := formatChartTick(sum, valFormat)
			sp := styledSpan{text: vLbl, typeface: "Consolas", sizePt: 8.4, bold: true, col: defInk}
			lw := c.measureString(vLbl, sp)
			c.drawSpanString(vLbl, cxCenter-lw*0.5, curBottom-5*c.ptToPx, sp, clip)
		}
		return
	}

	// Clustered column chart
	nSer := len(vals)
	groupW := bandW * 0.62
	eachW := groupW / float64(nSer)
	for ci := 0; ci < nCats; ci++ {
		cxCenter := plotX0 + (float64(ci)+0.5)*bandW
		for si := 0; si < nSer; si++ {
			v := math.Max(0, vals[si][ci])
			bh := (v / niceMax) * plotH
			bx0 := cxCenter - groupW*0.5 + float64(si)*eachW + 1
			bx1 := bx0 + eachW - 2
			top := plotY1 - bh
			c.fillRect(int(bx0), int(top), int(math.Max(bx0+2, bx1)), int(plotY1), serColors[si%len(serColors)])
			if nSer <= 2 {
				vLbl := formatChartTick(v, valFormat)
				sp := styledSpan{text: vLbl, typeface: "Consolas", sizePt: 7.8, bold: true, col: defInk}
				lw := c.measureString(vLbl, sp)
				c.drawSpanString(vLbl, (bx0+bx1)*0.5-lw*0.5, top-4.5*c.ptToPx, sp, clip)
			}
		}
	}
}

func niceAxisCeiling(v float64) float64 {
	if v <= 0 {
		return 1
	}
	exp := math.Floor(math.Log10(v))
	base := math.Pow(10, exp)
	f := v / base
	switch {
	case f <= 1.2:
		return 1.2 * base
	case f <= 1.5:
		return 1.5 * base
	case f <= 2.0:
		return 2.0 * base
	case f <= 2.5:
		return 2.5 * base
	case f <= 3.0:
		return 3.0 * base
	case f <= 4.0:
		return 4.0 * base
	case f <= 5.0:
		return 5.0 * base
	case f <= 6.0:
		return 6.0 * base
	case f <= 8.0:
		return 8.0 * base
	default:
		return 10.0 * base
	}
}

func formatChartTick(v float64, fmtCode string) string {
	f := strings.ReplaceAll(fmtCode, `"`, "")
	switch {
	case strings.Contains(f, "%"):
		return fmt.Sprintf("%.1f%%", v*100)
	case strings.Contains(f, "GH₵") && strings.Contains(f, "M"):
		return fmt.Sprintf("GH₵%.1fM", v)
	case strings.Contains(f, "GH₵"):
		if math.Abs(v) >= 100 {
			return fmt.Sprintf("GH₵%.0f", v)
		}
		return fmt.Sprintf("GH₵%.1f", v)
	case strings.Contains(f, "£"):
		return fmt.Sprintf("£%.1f", v)
	case strings.Contains(f, "$"):
		return fmt.Sprintf("$%.1f", v)
	case strings.Contains(f, "x"):
		return fmt.Sprintf("%.1fx", v)
	default:
		if math.Abs(v) >= 100 {
			return fmt.Sprintf("%.0f", v)
		}
		return fmt.Sprintf("%.1f", v)
	}
}
