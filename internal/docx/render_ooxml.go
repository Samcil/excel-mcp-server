package docx

import (
	"bytes"
	"fmt"
	"image"
	"image/color"
	_ "image/gif"
	_ "image/jpeg"
	"image/png"
	"math"
	"os"
	"path"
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

var (
	docFontOnce sync.Once
	docFonts    [3][4]*opentype.Font
)

func initDocFonts() {
	docFontOnce.Do(func() {
		goBytes := [4][]byte{goregular.TTF, gobold.TTF, goitalic.TTF, gobolditalic.TTF}
		var goFallback [4]*opentype.Font
		for i := 0; i < 4; i++ {
			goFallback[i], _ = opentype.Parse(goBytes[i])
		}
		loadSys := func(candidates ...string) *opentype.Font {
			var dirs []string
			if runtime.GOOS == "windows" {
				win := os.Getenv("WINDIR")
				if win == "" {
					win = `C:\Windows`
				}
				dirs = append(dirs, filepath.Join(win, "Fonts"))
			} else if runtime.GOOS == "darwin" {
				dirs = append(dirs, "/System/Library/Fonts/Supplemental", "/Library/Fonts")
			} else {
				dirs = append(dirs, "/usr/share/fonts/truetype/dejavu")
			}
			for _, d := range dirs {
				for _, c := range candidates {
					if raw, err := os.ReadFile(filepath.Join(d, c)); err == nil {
						if f, err := opentype.Parse(raw); err == nil {
							return f
						}
					}
				}
			}
			return nil
		}
		specs := [3][4][]string{
			{
				{"segoeui.ttf", "calibri.ttf", "arial.ttf"},
				{"segoeuib.ttf", "calibrib.ttf", "arialbd.ttf"},
				{"segoeuii.ttf", "calibrii.ttf", "ariali.ttf"},
				{"segoeuiz.ttf", "calibriz.ttf", "arialbi.ttf"},
			},
			{
				{"GeorgiaPro-Regular.ttf", "georgia.ttf", "times.ttf"},
				{"GeorgiaPro-Bold.ttf", "georgiab.ttf", "timesbd.ttf"},
				{"GeorgiaPro-Italic.ttf", "georgiai.ttf", "timesi.ttf"},
				{"GeorgiaPro-BoldItalic.ttf", "georgiaz.ttf", "timesbi.ttf"},
			},
			{
				{"CascadiaMono.ttf", "consola.ttf"},
				{"CascadiaMonoBold.ttf", "consolab.ttf"},
				{"CascadiaMonoItalic.ttf", "consolai.ttf"},
				{"consolaz.ttf"},
			},
		}
		for r := 0; r < 3; r++ {
			for v := 0; v < 4; v++ {
				f := loadSys(specs[r][v]...)
				if f == nil && r > 0 {
					f = docFonts[0][v]
				}
				if f == nil {
					f = goFallback[v]
				}
				docFonts[r][v] = f
			}
		}
	})
}

func docRole(tf string) int {
	low := strings.ToLower(strings.TrimSpace(tf))
	switch {
	case strings.Contains(low, "mono") || strings.Contains(low, "consol") || strings.Contains(low, "cascadia"):
		return 2
	case strings.Contains(low, "serif") || strings.Contains(low, "georgia") || strings.Contains(low, "cambria") || strings.Contains(low, "times"):
		return 1
	default:
		return 0
	}
}

type docStyleDef struct {
	font        string
	sizePt      float64
	bold        bool
	italic      bool
	colorHex    string
	spaceBefore float64 // pt
	spaceAfter  float64 // pt
	bottomColor string
}

type docRenderer struct {
	parts   map[string][]byte
	rels    map[string]string // rId -> word/...
	styles  map[string]docStyleDef
	wPx     int
	hPx     int
	ptToPx  float64 // pixels per point (1 pt = 20 dxa)
	dxaToPx float64
	marL    float64
	marR    float64
	marT    float64
	marB    float64
	pages   []*image.NRGBA
	curY    float64
	faces   map[[3]int]font.Face
}

func (dr *docRenderer) close() {
	for _, f := range dr.faces {
		_ = f.Close()
	}
}

func (dr *docRenderer) face(tf string, bold, italic bool, sizePt float64) font.Face {
	r := docRole(tf)
	st := 0
	if bold {
		st |= 1
	}
	if italic {
		st |= 2
	}
	px := math.Max(6.5, sizePt*dr.ptToPx)
	k := [3]int{r, st, int(math.Round(px * 64))}
	if f, ok := dr.faces[k]; ok {
		return f
	}
	fc, err := opentype.NewFace(docFonts[r][st], &opentype.FaceOptions{Size: px, DPI: 72, Hinting: font.HintingFull})
	if err != nil {
		fc, _ = opentype.NewFace(docFonts[0][0], &opentype.FaceOptions{Size: px, DPI: 72})
	}
	dr.faces[k] = fc
	return fc
}

func (dr *docRenderer) glyphFace(primary font.Face, bold, italic bool, sizePt float64, ch rune) font.Face {
	if _, ok := primary.GlyphAdvance(ch); ok {
		return primary
	}
	return dr.face("Segoe UI", bold, italic, sizePt)
}

func (dr *docRenderer) newPage() *image.NRGBA {
	pg := image.NewNRGBA(image.Rect(0, 0, dr.wPx, dr.hPx))
	white := color.NRGBA{R: 255, G: 255, B: 255, A: 255}
	for y := 0; y < dr.hPx; y++ {
		for x := 0; x < dr.wPx; x++ {
			pg.SetNRGBA(x, y, white)
		}
	}
	dr.pages = append(dr.pages, pg)
	dr.curY = dr.marT
	return pg
}

func (dr *docRenderer) page() *image.NRGBA {
	if len(dr.pages) == 0 {
		return dr.newPage()
	}
	return dr.pages[len(dr.pages)-1]
}

func (dr *docRenderer) ensureSpace(needPx float64) {
	maxY := float64(dr.hPx) - dr.marB
	if dr.curY+needPx > maxY && dr.curY > dr.marT+24*dr.ptToPx {
		dr.newPage()
	}
}

func docColor(hex string, def color.NRGBA) color.NRGBA {
	h := brand.HexBare(hex)
	if len(h) != 6 {
		return def
	}
	r, g, b := brand.ParseHexRGB(h)
	return color.NRGBA{R: r, G: g, B: b, A: 255}
}

func fillImgRect(img *image.NRGBA, x0, y0, x1, y1 int, col color.NRGBA) {
	b := img.Bounds()
	x0, y0 = max(b.Min.X, x0), max(b.Min.Y, y0)
	x1, y1 = min(b.Max.X, x1), min(b.Max.Y, y1)
	for y := y0; y < y1; y++ {
		for x := x0; x < x1; x++ {
			img.SetNRGBA(x, y, col)
		}
	}
}

type docRun struct {
	text   string
	font   string
	sizePt float64
	bold   bool
	italic bool
	col    color.NRGBA
	img    image.Image
	imgW   int
	imgH   int
}

type docToken struct {
	text  string
	run   docRun
	width float64
}

type docLine struct {
	tokens  []docToken
	width   float64
	ascent  float64
	descent float64
	height  float64
}

func (dr *docRenderer) measure(s string, r docRun) float64 {
	pf := dr.face(r.font, r.bold, r.italic, r.sizePt)
	var w float64
	for _, ch := range s {
		fc := dr.glyphFace(pf, r.bold, r.italic, r.sizePt, ch)
		adv, ok := fc.GlyphAdvance(ch)
		if !ok {
			adv, _ = fc.GlyphAdvance(' ')
		}
		w += float64(adv) / 64.0
	}
	return w
}

func (dr *docRenderer) drawText(pg *image.NRGBA, s string, x, baseY float64, r docRun) float64 {
	pf := dr.face(r.font, r.bold, r.italic, r.sizePt)
	src := image.NewUniform(r.col)
	cx := x
	for _, ch := range s {
		fc := dr.glyphFace(pf, r.bold, r.italic, r.sizePt, ch)
		adv, ok := fc.GlyphAdvance(ch)
		if !ok {
			adv, _ = fc.GlyphAdvance(' ')
		}
		d := &font.Drawer{
			Dst: pg, Src: src, Face: fc,
			Dot: fixed.Point26_6{X: fixed.Int26_6(math.Round(cx * 64)), Y: fixed.Int26_6(math.Round(baseY * 64))},
		}
		d.DrawString(string(ch))
		cx += float64(adv) / 64.0
	}
	return cx
}

// RenderPagesOOXML renders a .docx/.dotx document to paginated PNG byte slices in pure Go.
func RenderPagesOOXML(docPath string, widthPx int) ([][]byte, error) {
	initDocFonts()
	if widthPx < 300 {
		widthPx = 1240
	}
	parts, err := loadZip(docPath)
	if err != nil {
		return nil, err
	}
	docBytes, ok := parts["word/document.xml"]
	if !ok {
		return nil, fmt.Errorf("%s is missing word/document.xml", filepath.Base(docPath))
	}
	docRoot, err := parseTree(docBytes)
	if err != nil {
		return nil, err
	}
	body := docRoot.child("body")
	if body == nil {
		return nil, fmt.Errorf("missing w:body")
	}

	pgW, pgH := 12240.0, 15840.0
	marT, marB, marL, marR := 1080.0, 1080.0, 1152.0, 1152.0
	if sect := body.child("sectPr"); sect != nil {
		if ps := sect.child("pgSz"); ps != nil {
			if v, err := strconv.ParseFloat(ps.attr("w"), 64); err == nil && v > 0 {
				pgW = v
			}
			if v, err := strconv.ParseFloat(ps.attr("h"), 64); err == nil && v > 0 {
				pgH = v
			}
		}
		if pm := sect.child("pgMar"); pm != nil {
			if v, err := strconv.ParseFloat(pm.attr("top"), 64); err == nil && v > 0 {
				marT = v
			}
			if v, err := strconv.ParseFloat(pm.attr("bottom"), 64); err == nil && v > 0 {
				marB = v
			}
			if v, err := strconv.ParseFloat(pm.attr("left"), 64); err == nil && v > 0 {
				marL = v
			}
			if v, err := strconv.ParseFloat(pm.attr("right"), 64); err == nil && v > 0 {
				marR = v
			}
		}
	}

	dxaToPx := float64(widthPx) / pgW
	heightPx := int(math.Round(pgH * dxaToPx))

	dr := &docRenderer{
		parts:   parts,
		rels:    parseDocRels(parts["word/_rels/document.xml.rels"]),
		styles:  parseDocStyles(parts["word/styles.xml"]),
		wPx:     widthPx,
		hPx:     heightPx,
		dxaToPx: dxaToPx,
		ptToPx:  dxaToPx * 20.0,
		marL:    marL * dxaToPx,
		marR:    marR * dxaToPx,
		marT:    marT * dxaToPx,
		marB:    marB * dxaToPx,
		faces:   map[[3]int]font.Face{},
	}
	defer dr.close()
	dr.newPage()

	contentW := float64(widthPx) - dr.marL - dr.marR
	for _, k := range body.Kids {
		switch k.Local {
		case "p":
			if hasPageBreak(k) {
				dr.newPage()
				continue
			}
			dr.renderParagraph(k, dr.marL, contentW, true)
		case "tbl":
			dr.renderTable(k, dr.marL, contentW)
		}
	}

	// Stamp running header (on pages 2..N, or all pages if short) and footer on every page.
	hdrText := ""
	if hb, ok := parts["word/header1.xml"]; ok {
		hdrText = strings.TrimSpace(extractPlainText(hb))
	}
	ftrLead := ""
	if fb, ok := parts["word/footer1.xml"]; ok {
		rawF := strings.TrimSpace(extractPlainText(fb))
		if idx := strings.Index(rawF, "|"); idx > 0 {
			ftrLead = strings.TrimSpace(rawF[:idx])
		} else {
			ftrLead = rawF
		}
	}
	totalPages := len(dr.pages)
	ruleCol := color.NRGBA{R: 220, G: 230, B: 248, A: 255}
	mutedCol := color.NRGBA{R: 71, G: 85, B: 105, A: 255}
	for idx, pg := range dr.pages {
		if hdrText != "" && (idx > 0 || totalPages == 1) {
			hy := int(dr.marT * 0.56)
			r := docRun{font: "Consolas", sizePt: 7.5, col: mutedCol}
			tw := dr.measure(hdrText, r)
			dr.drawText(pg, hdrText, float64(dr.wPx)-dr.marR-tw, float64(hy), r)
			fillImgRect(pg, int(dr.marL), hy+int(4*dr.ptToPx), int(float64(dr.wPx)-dr.marR), hy+int(4*dr.ptToPx)+1, ruleCol)
		}
		fy := dr.hPx - int(dr.marB*0.52)
		fillImgRect(pg, int(dr.marL), fy-int(11*dr.ptToPx), int(float64(dr.wPx)-dr.marR), fy-int(11*dr.ptToPx)+1, ruleCol)
		fStr := fmt.Sprintf("%s   |   Page %d of %d", ftrLead, idx+1, totalPages)
		if ftrLead == "" {
			fStr = fmt.Sprintf("Page %d of %d", idx+1, totalPages)
		}
		r := docRun{font: "Consolas", sizePt: 7.5, col: mutedCol}
		tw := dr.measure(fStr, r)
		dr.drawText(pg, fStr, float64(dr.wPx)-dr.marR-tw, float64(fy), r)
	}

	out := make([][]byte, 0, len(dr.pages))
	for _, pg := range dr.pages {
		var buf bytes.Buffer
		if err := png.Encode(&buf, pg); err != nil {
			return nil, err
		}
		out = append(out, buf.Bytes())
	}
	return out, nil
}

func parseDocRels(data []byte) map[string]string {
	m := map[string]string{}
	if len(data) == 0 {
		return m
	}
	root, err := parseTree(data)
	if err != nil {
		return m
	}
	for _, k := range root.Kids {
		if k.Local == "Relationship" {
			id, tgt := k.attr("Id"), k.attr("Target")
			if id != "" && tgt != "" && !strings.HasPrefix(tgt, "http") {
				m[id] = path.Clean("word/" + strings.TrimPrefix(tgt, "/"))
			}
		}
	}
	return m
}

func parseDocStyles(data []byte) map[string]docStyleDef {
	m := map[string]docStyleDef{
		"Normal": {font: "Segoe UI", sizePt: 10.5, colorHex: "0F172A", spaceAfter: 7.0},
	}
	if len(data) == 0 {
		return m
	}
	root, err := parseTree(data)
	if err != nil {
		return m
	}
	for _, k := range root.Kids {
		if k.Local != "style" {
			continue
		}
		id := k.attr("styleId")
		if id == "" {
			continue
		}
		st := m["Normal"]
		if pPr := k.child("pPr"); pPr != nil {
			if sp := pPr.child("spacing"); sp != nil {
				if v, err := strconv.ParseFloat(sp.attr("before"), 64); err == nil {
					st.spaceBefore = v / 20.0
				}
				if v, err := strconv.ParseFloat(sp.attr("after"), 64); err == nil {
					st.spaceAfter = v / 20.0
				}
			}
			if bdr := pPr.child("pBdr"); bdr != nil {
				if bot := bdr.child("bottom"); bot != nil && bot.attr("val") != "none" {
					st.bottomColor = bot.attr("color")
				}
			}
		}
		if rPr := k.child("rPr"); rPr != nil {
			if rf := rPr.child("rFonts"); rf != nil && rf.attr("ascii") != "" {
				st.font = rf.attr("ascii")
			}
			if sz := rPr.child("sz"); sz != nil {
				if v, err := strconv.ParseFloat(sz.attr("val"), 64); err == nil {
					st.sizePt = v / 2.0
				}
			}
			if rPr.child("b") != nil {
				st.bold = true
			}
			if rPr.child("i") != nil {
				st.italic = true
			}
			if c := rPr.child("color"); c != nil && c.attr("val") != "" {
				st.colorHex = c.attr("val")
			}
		}
		m[id] = st
	}
	return m
}

func hasPageBreak(p *xmlNode) bool {
	var found bool
	var walk func(*xmlNode)
	walk = func(n *xmlNode) {
		if n.Local == "br" && n.attr("type") == "page" {
			found = true
			return
		}
		for _, c := range n.Kids {
			walk(c)
		}
	}
	walk(p)
	return found
}

type paraLayout struct {
	lines       []docLine
	jc          string
	shdHex      string
	indLeftPx   float64
	indRightPx  float64
	hangingPx   float64
	spcBeforePx float64
	spcAfterPx  float64
	leftBdrHex  string
	leftBdrW    int
	topBdrHex   string
	topBdrW     int
	botBdrHex   string
	botBdrW     int
	totalHeight float64
}

func (dr *docRenderer) layoutParagraph(p *xmlNode, availW float64) paraLayout {
	st := dr.styles["Normal"]
	styleID := paragraphStyle(p)
	if s, ok := dr.styles[styleID]; ok {
		st = s
	}

	pl := paraLayout{
		jc:          "left",
		spcBeforePx: st.spaceBefore * dr.ptToPx,
		spcAfterPx:  st.spaceAfter * dr.ptToPx,
		botBdrHex:   st.bottomColor,
		botBdrW:     max(1, int(0.8*dr.ptToPx)),
	}
	lineMult := 1.24

	if pPr := p.child("pPr"); pPr != nil {
		if shd := pPr.child("shd"); shd != nil && shd.attr("fill") != "" && shd.attr("fill") != "auto" {
			pl.shdHex = shd.attr("fill")
		}
		if jc := pPr.child("jc"); jc != nil && jc.attr("val") != "" {
			pl.jc = jc.attr("val")
		}
		if ind := pPr.child("ind"); ind != nil {
			if v, err := strconv.ParseFloat(ind.attr("left"), 64); err == nil {
				pl.indLeftPx = v * dr.dxaToPx
			}
			if v, err := strconv.ParseFloat(ind.attr("right"), 64); err == nil {
				pl.indRightPx = v * dr.dxaToPx
			}
			if v, err := strconv.ParseFloat(ind.attr("hanging"), 64); err == nil {
				pl.hangingPx = v * dr.dxaToPx
			}
		}
		if sp := pPr.child("spacing"); sp != nil {
			if v, err := strconv.ParseFloat(sp.attr("before"), 64); err == nil {
				pl.spcBeforePx = v * dr.dxaToPx
			}
			if v, err := strconv.ParseFloat(sp.attr("after"), 64); err == nil {
				pl.spcAfterPx = v * dr.dxaToPx
			}
			if v, err := strconv.ParseFloat(sp.attr("line"), 64); err == nil && v >= 200 {
				lineMult = v / 240.0
			}
		}
		if bdr := pPr.child("pBdr"); bdr != nil {
			if l := bdr.child("left"); l != nil && l.attr("val") != "none" {
				pl.leftBdrHex = l.attr("color")
				sz, _ := strconv.ParseFloat(l.attr("sz"), 64)
				pl.leftBdrW = max(2, int(math.Round((sz/8.0)*dr.ptToPx)))
			}
			if t := bdr.child("top"); t != nil && t.attr("val") != "none" {
				pl.topBdrHex = t.attr("color")
				sz, _ := strconv.ParseFloat(t.attr("sz"), 64)
				pl.topBdrW = max(1, int(math.Round((sz/8.0)*dr.ptToPx)))
			}
			if b := bdr.child("bottom"); b != nil && b.attr("val") != "none" {
				pl.botBdrHex = b.attr("color")
				sz, _ := strconv.ParseFloat(b.attr("sz"), 64)
				pl.botBdrW = max(1, int(math.Round((sz/8.0)*dr.ptToPx)))
			}
		}
	}

	defCol := docColor(st.colorHex, color.NRGBA{R: 15, G: 23, B: 42, A: 255})
	var runs []docRun
	for _, rk := range p.Kids {
		if rk.Local != "r" {
			continue
		}
		run := docRun{font: st.font, sizePt: st.sizePt, bold: st.bold, italic: st.italic, col: defCol}
		if rPr := rk.child("rPr"); rPr != nil {
			if rf := rPr.child("rFonts"); rf != nil && rf.attr("ascii") != "" {
				run.font = rf.attr("ascii")
			}
			if sz := rPr.child("sz"); sz != nil {
				if v, err := strconv.ParseFloat(sz.attr("val"), 64); err == nil && v > 0 {
					run.sizePt = v / 2.0
				}
			}
			if rPr.child("b") != nil {
				run.bold = true
			}
			if rPr.child("i") != nil {
				run.italic = true
			}
			if c := rPr.child("color"); c != nil && c.attr("val") != "" {
				run.col = docColor(c.attr("val"), defCol)
			}
		}
		for _, sub := range rk.Kids {
			switch sub.Local {
			case "t":
				if sub.Text != "" {
					rc := run
					rc.text = sub.Text
					runs = append(runs, rc)
				}
			case "drawing":
				if img, iw, ih := dr.extractDrawing(sub, availW); img != nil {
					rc := run
					rc.img, rc.imgW, rc.imgH = img, iw, ih
					runs = append(runs, rc)
				}
			}
		}
	}

	wrapW := math.Max(20, availW-pl.indLeftPx-pl.indRightPx)
	var toks []docToken
	for _, rn := range runs {
		if rn.img != nil {
			toks = append(toks, docToken{run: rn, width: float64(rn.imgW)})
			continue
		}
		s := rn.text
		i := 0
		for i < len(s) {
			sp := s[i] == ' ' || s[i] == '\t'
			j := i + 1
			for j < len(s) && ((s[j] == ' ' || s[j] == '\t') == sp) {
				j++
			}
			ch := s[i:j]
			toks = append(toks, docToken{text: ch, run: rn, width: dr.measure(ch, rn)})
			i = j
		}
	}

	var cur []docToken
	curW := 0.0
	flush := func() {
		if len(cur) == 0 {
			return
		}
		for len(cur) > 1 && cur[len(cur)-1].run.img == nil && strings.TrimSpace(cur[len(cur)-1].text) == "" {
			curW -= cur[len(cur)-1].width
			cur = cur[:len(cur)-1]
		}
		asc, desc, lh := 8.0, 3.0, 12.0
		for _, t := range cur {
			if t.run.img != nil {
				ih := float64(t.run.imgH)
				if ih > asc {
					asc = ih
				}
				if ih+4 > lh {
					lh = ih + 4
				}
				continue
			}
			fc := dr.face(t.run.font, t.run.bold, t.run.italic, t.run.sizePt)
			m := fc.Metrics()
			a, d := float64(m.Ascent)/64.0, float64(m.Descent)/64.0
			if a > asc {
				asc = a
			}
			if d > desc {
				desc = d
			}
			candH := math.Max(a+d, t.run.sizePt*dr.ptToPx*lineMult)
			if candH > lh {
				lh = candH
			}
		}
		pl.lines = append(pl.lines, docLine{tokens: cur, width: curW, ascent: asc, descent: desc, height: lh})
		cur = nil
		curW = 0
	}

	for _, t := range toks {
		lineMax := wrapW
		if len(pl.lines) == 0 && pl.hangingPx > 0 {
			lineMax = wrapW + pl.hangingPx
		}
		isSpace := t.run.img == nil && strings.TrimSpace(t.text) == ""
		if len(cur) == 0 && isSpace && len(pl.lines) > 0 {
			continue
		}
		if len(cur) > 0 && !isSpace && curW+t.width > lineMax+1.5 {
			flush()
		}
		cur = append(cur, t)
		curW += t.width
	}
	flush()

	h := pl.spcBeforePx + pl.spcAfterPx
	for _, ln := range pl.lines {
		h += ln.height
	}
	if pl.shdHex != "" && pl.topBdrHex != "" {
		h += 10 * dr.ptToPx
	}
	if len(pl.lines) == 0 {
		h = pl.spcAfterPx
	}
	if pl.botBdrHex != "" {
		h += 5 * dr.ptToPx
	}
	pl.totalHeight = h
	return pl
}

func (dr *docRenderer) drawParaLayout(pg *image.NRGBA, pl paraLayout, x0, y0, availW float64) float64 {
	if len(pl.lines) == 0 {
		return y0 + pl.totalHeight
	}
	if pl.shdHex != "" {
		padEnd := y0 + pl.totalHeight
		if pl.botBdrHex != "" {
			padEnd = y0 + pl.totalHeight - pl.spcAfterPx + 5*dr.ptToPx
		}
		fillImgRect(pg, int(x0), int(y0), int(x0+availW), int(math.Ceil(padEnd)), docColor(pl.shdHex, color.NRGBA{}))
	}
	curY := y0 + pl.spcBeforePx
	if pl.topBdrHex != "" {
		fillImgRect(pg, int(x0), int(y0), int(x0+availW), int(y0)+pl.topBdrW, docColor(pl.topBdrHex, color.NRGBA{}))
		if pl.shdHex != "" {
			curY += 10 * dr.ptToPx
		}
	}
	startBlockY := curY
	wrapW := math.Max(20, availW-pl.indLeftPx-pl.indRightPx)
	for lIdx, ln := range pl.lines {
		lx := x0 + pl.indLeftPx
		lineW := wrapW
		if lIdx == 0 && pl.hangingPx > 0 {
			lx -= pl.hangingPx
			lineW += pl.hangingPx
		}
		switch pl.jc {
		case "center":
			lx += (lineW - ln.width) * 0.5
		case "right":
			lx = x0 + availW - pl.indRightPx - ln.width
		}
		baseY := curY + ln.ascent
		cx := lx
		for _, tok := range ln.tokens {
			if tok.run.img != nil {
				dst := image.Rect(int(cx), int(curY), int(cx)+tok.run.imgW, int(curY)+tok.run.imgH)
				xdraw.CatmullRom.Scale(pg, dst, tok.run.img, tok.run.img.Bounds(), xdraw.Over, nil)
				cx += float64(tok.run.imgW)
			} else {
				cx = dr.drawText(pg, tok.text, cx, baseY, tok.run)
			}
		}
		curY += ln.height
	}
	if pl.leftBdrHex != "" {
		bx := int(x0 + pl.indLeftPx - 10*dr.ptToPx)
		fillImgRect(pg, bx, int(startBlockY), bx+pl.leftBdrW, int(curY), docColor(pl.leftBdrHex, color.NRGBA{}))
	}
	if pl.botBdrHex != "" {
		by := int(curY + 3*dr.ptToPx)
		fillImgRect(pg, int(x0), by, int(x0+availW), by+pl.botBdrW, docColor(pl.botBdrHex, color.NRGBA{}))
		curY += 5 * dr.ptToPx
	}
	return curY + pl.spcAfterPx
}

func (dr *docRenderer) renderParagraph(p *xmlNode, x0, availW float64, topLevel bool) {
	pl := dr.layoutParagraph(p, availW)
	if len(pl.lines) == 0 {
		dr.curY += pl.totalHeight
		return
	}
	if topLevel {
		dr.ensureSpace(pl.totalHeight)
	}
	dr.curY = dr.drawParaLayout(dr.page(), pl, x0, dr.curY, availW)
}

func (dr *docRenderer) extractDrawing(drawing *xmlNode, maxW float64) (image.Image, int, int) {
	var cxEMU, cyEMU float64
	var embed string
	var walk func(*xmlNode)
	walk = func(n *xmlNode) {
		if n.Local == "extent" && cxEMU == 0 {
			cxEMU, _ = strconv.ParseFloat(n.attr("cx"), 64)
			cyEMU, _ = strconv.ParseFloat(n.attr("cy"), 64)
		}
		if n.Local == "blip" && embed == "" {
			embed = n.attr("embed")
		}
		for _, c := range n.Kids {
			walk(c)
		}
	}
	walk(drawing)
	part, ok := dr.rels[embed]
	if !ok {
		return nil, 0, 0
	}
	raw, ok := dr.parts[part]
	if !ok {
		return nil, 0, 0
	}
	img, _, err := image.Decode(bytes.NewReader(raw))
	if err != nil {
		return nil, 0, 0
	}
	// 1 pt = 12700 EMU
	wPx := (cxEMU / 12700.0) * dr.ptToPx
	hPx := (cyEMU / 12700.0) * dr.ptToPx
	if wPx <= 0 || hPx <= 0 {
		wPx = float64(img.Bounds().Dx())
		hPx = float64(img.Bounds().Dy())
	}
	if wPx > maxW {
		sc := maxW / wPx
		wPx = maxW
		hPx *= sc
	}
	return img, max(1, int(math.Round(wPx))), max(1, int(math.Round(hPx)))
}

func (dr *docRenderer) renderTable(tbl *xmlNode, x0, availW float64) {
	tblPr := tbl.child("tblPr")
	padT, padB, padL, padR := 5.0*dr.ptToPx, 5.0*dr.ptToPx, 7.0*dr.ptToPx, 7.0*dr.ptToPx
	var tblTopHex, tblBotHex, tblLeftHex, tblRightHex string
	var tblTopW, tblBotW, tblLeftW, tblRightW int

	if tblPr != nil {
		if cm := tblPr.child("tblCellMar"); cm != nil {
			if t := cm.child("top"); t != nil {
				if v, err := strconv.ParseFloat(t.attr("w"), 64); err == nil {
					padT = v * dr.dxaToPx
				}
			}
			if b := cm.child("bottom"); b != nil {
				if v, err := strconv.ParseFloat(b.attr("w"), 64); err == nil {
					padB = v * dr.dxaToPx
				}
			}
			if l := cm.child("left"); l != nil {
				if v, err := strconv.ParseFloat(l.attr("w"), 64); err == nil {
					padL = v * dr.dxaToPx
				}
			}
			if r := cm.child("right"); r != nil {
				if v, err := strconv.ParseFloat(r.attr("w"), 64); err == nil {
					padR = v * dr.dxaToPx
				}
			}
		}
		if bdr := tblPr.child("tblBorders"); bdr != nil {
			parseB := func(side string) (string, int) {
				if n := bdr.child(side); n != nil && n.attr("val") != "" && n.attr("val") != "none" {
					sz, _ := strconv.ParseFloat(n.attr("sz"), 64)
					return n.attr("color"), max(1, int(math.Round((sz/8.0)*dr.ptToPx)))
				}
				return "", 0
			}
			tblTopHex, tblTopW = parseB("top")
			tblBotHex, tblBotW = parseB("bottom")
			tblLeftHex, tblLeftW = parseB("left")
			tblRightHex, tblRightW = parseB("right")
		}
	}

	var rows []*xmlNode
	for _, k := range tbl.Kids {
		if k.Local == "tr" {
			rows = append(rows, k)
		}
	}
	if len(rows) == 0 {
		return
	}

	tableStartY := dr.curY
	for _, tr := range rows {
		var cells []*xmlNode
		var widths []float64
		sumW := 0.0
		for _, k := range tr.Kids {
			if k.Local != "tc" {
				continue
			}
			cells = append(cells, k)
			cw := 2000.0
			if tcPr := k.child("tcPr"); tcPr != nil {
				if tw := tcPr.child("tcW"); tw != nil {
					if v, err := strconv.ParseFloat(tw.attr("w"), 64); err == nil && v > 0 {
						cw = v
					}
				}
			}
			widths = append(widths, cw)
			sumW += cw
		}
		if len(cells) == 0 {
			continue
		}
		for i := range widths {
			widths[i] = (widths[i] / math.Max(1, sumW)) * availW
		}

		// Measure every cell in this row first.
		cellLayouts := make([][]paraLayout, len(cells))
		rowH := 18.0 * dr.ptToPx
		for ci, tc := range cells {
			inW := math.Max(16, widths[ci]-padL-padR)
			ch := padT + padB
			for _, pk := range tc.Kids {
				if pk.Local == "p" {
					pl := dr.layoutParagraph(pk, inW)
					cellLayouts[ci] = append(cellLayouts[ci], pl)
					ch += pl.totalHeight
				}
			}
			if ch > rowH {
				rowH = ch
			}
		}

		if dr.curY+rowH > float64(dr.hPx)-dr.marB && dr.curY > dr.marT+24*dr.ptToPx {
			dr.newPage()
			tableStartY = dr.curY
		}
		pg := dr.page()
		cx := x0
		y0 := dr.curY
		y1 := y0 + rowH

		for ci, tc := range cells {
			cw := widths[ci]
			tcPr := tc.child("tcPr")
			vCenter := false
			if tcPr != nil {
				if shd := tcPr.child("shd"); shd != nil && shd.attr("fill") != "" && shd.attr("fill") != "auto" {
					fillImgRect(pg, int(cx), int(y0), int(cx+cw), int(y1), docColor(shd.attr("fill"), color.NRGBA{}))
				}
				if va := tcPr.child("vAlign"); va != nil && va.attr("val") == "center" {
					vCenter = true
				}
				if tb := tcPr.child("tcBorders"); tb != nil {
					if top := tb.child("top"); top != nil && top.attr("val") != "none" && top.attr("color") != "" {
						sz, _ := strconv.ParseFloat(top.attr("sz"), 64)
						w := max(1, int(math.Round((sz/8.0)*dr.ptToPx)))
						fillImgRect(pg, int(cx), int(y0), int(cx+cw), int(y0)+w, docColor(top.attr("color"), color.NRGBA{}))
					}
					if bot := tb.child("bottom"); bot != nil && bot.attr("val") != "none" && bot.attr("color") != "" {
						sz, _ := strconv.ParseFloat(bot.attr("sz"), 64)
						w := max(1, int(math.Round((sz/8.0)*dr.ptToPx)))
						bc := docColor(bot.attr("color"), color.NRGBA{})
						if bot.attr("val") == "double" {
							fillImgRect(pg, int(cx), int(y1)-w-3, int(cx+cw), int(y1)-3, bc)
							fillImgRect(pg, int(cx), int(y1)-1, int(cx+cw), int(y1), bc)
						} else {
							fillImgRect(pg, int(cx), int(y1)-w, int(cx+cw), int(y1), bc)
						}
					}
					if right := tb.child("right"); right != nil && right.attr("val") != "none" && right.attr("color") != "" {
						sz, _ := strconv.ParseFloat(right.attr("sz"), 64)
						w := max(1, int(math.Round((sz/8.0)*dr.ptToPx)))
						fillImgRect(pg, int(cx+cw)-w, int(y0), int(cx+cw), int(y1), docColor(right.attr("color"), color.NRGBA{}))
					}
				}
			}

			contentH := 0.0
			for _, pl := range cellLayouts[ci] {
				contentH += pl.totalHeight
			}
			py := y0 + padT
			if vCenter && contentH < rowH-padT-padB {
				py = y0 + (rowH-contentH)*0.5
			}
			inW := math.Max(16, cw-padL-padR)
			for _, pl := range cellLayouts[ci] {
				py = dr.drawParaLayout(pg, pl, cx+padL, py, inW)
			}
			cx += cw
		}

		// Table-level outer borders on this row segment.
		if tblLeftHex != "" {
			fillImgRect(pg, int(x0), int(y0), int(x0)+tblLeftW, int(y1), docColor(tblLeftHex, color.NRGBA{}))
		}
		if tblRightHex != "" {
			fillImgRect(pg, int(x0+availW)-tblRightW, int(y0), int(x0+availW), int(y1), docColor(tblRightHex, color.NRGBA{}))
		}
		dr.curY = y1
	}

	pg := dr.page()
	if tblTopHex != "" {
		fillImgRect(pg, int(x0), int(tableStartY), int(x0+availW), int(tableStartY)+tblTopW, docColor(tblTopHex, color.NRGBA{}))
	}
	if tblBotHex != "" {
		fillImgRect(pg, int(x0), int(dr.curY)-tblBotW, int(x0+availW), int(dr.curY), docColor(tblBotHex, color.NRGBA{}))
	}
}
