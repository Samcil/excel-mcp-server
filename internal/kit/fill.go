package kit

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"fmt"
	"image"
	_ "image/jpeg"
	_ "image/png"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"office-mcp/internal/dna"
)

// FillData is what a template is filled with. One shape serves all three
// formats: decks read Slides, documents read Blocks, workbooks read Cells
// and Rows, and every format replaces {{tokens}}.
type FillData struct {
	Tokens     map[string]string `json:"tokens,omitempty"`
	AccentFont string            `json:"accentFont,omitempty"` // face for _accent_ runs; defaults to the serif of a brand.json beside the template
	Slides     []SlideFill       `json:"slides,omitempty"`
	KeepSlides bool              `json:"keepSlides,omitempty"` // keep the template's own slides in front of the new ones
	Blocks     []Block           `json:"blocks,omitempty"`
	Cover      string            `json:"cover,omitempty"` // "dark": first-page header uses the reversed logo
	// ReplaceBody discards the template's own body (its sample title block)
	// and keeps only its page setup, so the blocks are the whole document.
	ReplaceBody bool               `json:"replaceBody,omitempty"`
	Cells       map[string]any     `json:"cells,omitempty"` // "Sheet!A1": value or "=formula"
	Rows        map[string][][]any `json:"rows,omitempty"`  // "Sheet!A1": block of rows written from that cell
}

// SlideFill is one slide: a layout and the content of its slots. A slot is
// named by its shape name ("Kicker"), its inferred role ("kpi.2.value") or
// its placeholder type ("title").
type SlideFill struct {
	Layout string            `json:"layout"`
	Slots  map[string]string `json:"slots,omitempty"`
	Table  *TableFill        `json:"table,omitempty"`
	Image  *ImageFill        `json:"image,omitempty"`
}

type TableFill struct {
	Slot     string     `json:"slot,omitempty"`
	Style    string     `json:"style,omitempty"`
	Header   []string   `json:"header"`
	Rows     [][]string `json:"rows"`
	Widths   []float64  `json:"widths,omitempty"` // relative
	TotalRow bool       `json:"totalRow,omitempty"`
}

type ImageFill struct {
	Slot string `json:"slot,omitempty"`
	Path string `json:"path"`
}

type KPI struct {
	Value string `json:"value"`
	Label string `json:"label"`
	Note  string `json:"note,omitempty"`
}

// Block is one piece of a document, in reading order.
type Block struct {
	Style      string     `json:"style,omitempty"`
	Text       string     `json:"text,omitempty"`
	Items      []string   `json:"items,omitempty"` // a bulleted list (numbered when Style is "List Number")
	Table      *TableFill `json:"table,omitempty"`
	Image      string     `json:"image,omitempty"`
	WidthIn    float64    `json:"widthIn,omitempty"`
	KPIs       []KPI      `json:"kpis,omitempty"`
	PageBreak  bool       `json:"pageBreak,omitempty"`
	Background *Backdrop  `json:"background,omitempty"` // a picture behind this paragraph's page
}

// Backdrop is a picture anchored to the page behind the text. Inches.
type Backdrop struct {
	Path       string    `json:"path"`
	X, Y, W, H float64   `json:"-"`
	Box        []float64 `json:"box"` // x, y, w, h
}

// FillReport says what happened, including what could not be placed.
type FillReport struct {
	Out      string   `json:"out"`
	Kind     string   `json:"kind"`
	Slides   int      `json:"slides,omitempty"`
	Blocks   int      `json:"blocks,omitempty"`
	Cells    int      `json:"cells,omitempty"`
	Tokens   int      `json:"tokensReplaced"`
	Warnings []string `json:"warnings,omitempty"`
}

func (r *FillReport) String() string {
	s := fmt.Sprintf("filled %s → %s  (slides %d, blocks %d, cells %d, tokens %d)", r.Kind, r.Out, r.Slides, r.Blocks, r.Cells, r.Tokens)
	for _, w := range r.Warnings {
		s += "\n  warn: " + w
	}
	return s
}

func (r *FillReport) warn(format string, args ...any) {
	r.Warnings = append(r.Warnings, fmt.Sprintf(format, args...))
}

// Fill fills template with the JSON in raw and writes out.
func Fill(template, out string, raw []byte) (*FillReport, error) {
	return fill(template, out, raw, "")
}

// FillFile is Fill with the data read from a JSON file. Picture paths in the
// file are relative to the file itself, so a fill folder can be moved or
// handed to someone else and still build.
func FillFile(template, out, dataPath string) (*FillReport, error) {
	raw, err := os.ReadFile(dataPath)
	if err != nil {
		return nil, err
	}
	return fill(template, out, raw, filepath.Dir(dataPath))
}

func fill(template, out string, raw []byte, base string) (*FillReport, error) {
	var d FillData
	dec := json.NewDecoder(bytes.NewReader(raw))
	dec.DisallowUnknownFields()
	if err := dec.Decode(&d); err != nil {
		return nil, fmt.Errorf("fill data: %w", err)
	}
	if base != "" {
		rel := func(p *string) {
			if *p != "" && !filepath.IsAbs(*p) {
				*p = filepath.Join(base, *p)
			}
		}
		for i := range d.Slides {
			if d.Slides[i].Image != nil {
				rel(&d.Slides[i].Image.Path)
			}
		}
		for i := range d.Blocks {
			rel(&d.Blocks[i].Image)
			if d.Blocks[i].Background != nil {
				rel(&d.Blocks[i].Background.Path)
			}
		}
	}
	if d.AccentFont == "" {
		if spec, err := dna.LoadSpec(filepath.Join(filepath.Dir(template), "brand.json")); err == nil {
			d.AccentFont = spec.Font("serif").Office
		}
	}
	rep := &FillReport{Out: out}
	var err error
	switch strings.ToLower(filepath.Ext(template)) {
	case ".pptx", ".potx":
		rep.Kind = "deck"
		err = fillDeck(template, out, d, rep)
	case ".docx", ".dotx":
		rep.Kind = "document"
		err = fillDoc(template, out, d, rep)
	case ".xlsx", ".xltx":
		rep.Kind = "workbook"
		err = fillBook(template, out, d, rep)
	default:
		err = fmt.Errorf("cannot fill %s: expected .pptx/.potx, .docx/.dotx or .xlsx/.xltx", filepath.Ext(template))
	}
	if err != nil {
		return nil, err
	}
	return rep, nil
}

func readZip(path string) (map[string][]byte, error) {
	zr, err := zip.OpenReader(path)
	if err != nil {
		return nil, err
	}
	defer zr.Close()
	parts := map[string][]byte{}
	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			return nil, err
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			return nil, err
		}
		parts[f.Name] = data
	}
	return parts, nil
}

var (
	reTok     = regexp.MustCompile(`\{\{\s*([A-Za-z0-9_.\-]+)\s*\}\}`)
	reRID     = regexp.MustCompile(`Id="rId(\d+)"`)
	reInline  = regexp.MustCompile(`\*\*([^*\n]+)\*\*|_([^_\n]+)_`)
	reNumeric = regexp.MustCompile(`^[\s(+\-–]*(?:[A-Z]{0,3}[£$€₵]?)\s*[\d,]*\.?\d+\s*(?:%|x|k|m|bn|pp)?\)?$`)
)

func numeric(s string) bool {
	s = strings.TrimSpace(s)
	return s == "–" || s == "-" || reNumeric.MatchString(s)
}

// replaceTokens replaces {{name}} in XML text. Unfilled tokens are blanked
// and reported: a finished document must never show a placeholder.
func replaceTokens(xmlText []byte, tokens map[string]string, rep *FillReport, where string) []byte {
	return reTok.ReplaceAllFunc(xmlText, func(m []byte) []byte {
		name := string(reTok.FindSubmatch(m)[1])
		if v, ok := tokens[name]; ok {
			rep.Tokens++
			return []byte(esc(v))
		}
		rep.warn("%s: token {{%s}} had no value and was cleared", where, name)
		return nil
	})
}

func nextRID(rels []byte) int {
	n := 0
	for _, m := range reRID.FindAllSubmatch(rels, -1) {
		if v, _ := strconv.Atoi(string(m[1])); v > n {
			n = v
		}
	}
	return n + 1
}

const relBase = "http://schemas.openxmlformats.org/"

func addRel(relsXML []byte, id, typ, target string) []byte {
	if len(relsXML) == 0 {
		relsXML = []byte(xmlHead + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`)
	}
	item := fmt.Sprintf(`<Relationship Id="%s" Type="%s%s" Target="%s"/>`, id, relBase, typ, esc(target))
	return bytes.Replace(relsXML, []byte("</Relationships>"), []byte(item+"</Relationships>"), 1)
}

func addOverride(ct []byte, part, typ string) []byte {
	if bytes.Contains(ct, []byte(`PartName="/`+part+`"`)) {
		return ct
	}
	return bytes.Replace(ct, []byte("</Types>"), []byte(fmt.Sprintf(`<Override PartName="/%s" ContentType="%s"/></Types>`, part, typ)), 1)
}

func addDefault(ct []byte, ext, typ string) []byte {
	if bytes.Contains(bytes.ToLower(ct), []byte(`extension="`+ext+`"`)) {
		return ct
	}
	return bytes.Replace(ct, []byte("</Types>"), []byte(fmt.Sprintf(`<Default Extension="%s" ContentType="%s"/></Types>`, ext, typ)), 1)
}

// media adds a picture file to the package and returns its part name and
// pixel size.
func addMedia(parts map[string][]byte, dir, path string) (name string, w, h int, err error) {
	data, err := os.ReadFile(path)
	if err != nil {
		return "", 0, 0, err
	}
	cfg, format, err := image.DecodeConfig(bytes.NewReader(data))
	if err != nil {
		return "", 0, 0, fmt.Errorf("%s: %w", path, err)
	}
	ext := map[string]string{"png": "png", "jpeg": "jpg"}[format]
	for i := 1; ; i++ {
		name = fmt.Sprintf("%sfill%d.%s", dir, i, ext)
		if _, taken := parts[name]; !taken {
			break
		}
	}
	parts[name] = data
	ct := parts["[Content_Types].xml"]
	ct = addDefault(ct, "png", "image/png")
	ct = addDefault(ct, "jpg", "image/jpeg")
	parts["[Content_Types].xml"] = ct
	return name, cfg.Width, cfg.Height, nil
}

// ---- decks ----

// drawingParas turns text into DrawingML paragraphs. A blank line or newline
// starts a paragraph, "- " starts a bullet, _underscores_ mark the accent
// voice (italic, in the accent face when one is known).
func drawingParas(text, accentFont string, sizeHundredths int) string {
	var b strings.Builder
	sz := ""
	if sizeHundredths > 0 {
		sz = fmt.Sprintf(` sz="%d"`, sizeHundredths)
	}
	for _, line := range strings.Split(strings.ReplaceAll(text, "\r\n", "\n"), "\n") {
		b.WriteString("<a:p>")
		if strings.HasPrefix(line, "- ") {
			b.WriteString(`<a:pPr lvl="1"/>`)
			line = line[2:]
		}
		if strings.TrimSpace(line) == "" {
			b.WriteString(`<a:endParaRPr lang="en-GB"` + sz + `/></a:p>`)
			continue
		}
		pos := 0
		plain := func(s string) {
			if s != "" {
				b.WriteString(`<a:r><a:rPr lang="en-GB"` + sz + ` dirty="0"/><a:t>` + esc(s) + `</a:t></a:r>`)
			}
		}
		for _, m := range reInline.FindAllStringSubmatchIndex(line, -1) {
			plain(line[pos:m[0]])
			if m[2] >= 0 {
				b.WriteString(`<a:r><a:rPr lang="en-GB"` + sz + ` b="1" dirty="0"/><a:t>` + esc(line[m[2]:m[3]]) + `</a:t></a:r>`)
			} else {
				face := ""
				if accentFont != "" {
					face = `<a:latin typeface="` + esc(accentFont) + `"/>`
				}
				b.WriteString(`<a:r><a:rPr lang="en-GB"` + sz + ` b="0" i="1" spc="0" dirty="0">` + face + `</a:rPr><a:t>` + esc(line[m[4]:m[5]]) + `</a:t></a:r>`)
			}
			pos = m[1]
		}
		plain(line[pos:])
		b.WriteString("</a:p>")
	}
	return b.String()
}

type rawPh struct {
	name, typ, idx string
	slot           *dna.Slot
	prompt         string
}

func fillDeck(template, out string, d FillData, rep *FillReport) error {
	parts, err := readZip(template)
	if err != nil {
		return err
	}
	audit, _, err := dna.AuditDeck(template, "")
	if err != nil {
		return err
	}
	var layouts []dna.LayoutProfile
	for _, m := range audit.Masters {
		layouts = append(layouts, m.Layouts...)
	}
	if len(layouts) == 0 {
		return fmt.Errorf("%s has no slide layouts to fill", filepath.Base(template))
	}
	findLayout := func(want string) *dna.LayoutProfile {
		for pass := 0; pass < 3; pass++ {
			for i := range layouts {
				l := &layouts[i]
				switch {
				case pass == 0 && strings.EqualFold(l.Name, want), pass == 1 && strings.EqualFold(l.Role, want),
					pass == 2 && strings.Contains(strings.ToLower(l.Name), strings.ToLower(want)):
					return l
				}
			}
		}
		return nil
	}
	tableStyle := ""
	if ts := parts["ppt/tableStyles.xml"]; ts != nil {
		if n, err := dna.ParseXML(ts); err == nil {
			tableStyle = n.A("def")
			if st := n.First("tblStyle"); st != nil {
				tableStyle = st.A("styleId")
			}
		}
	}

	pres, presRels, ct := parts["ppt/presentation.xml"], parts["ppt/_rels/presentation.xml.rels"], parts["[Content_Types].xml"]
	if pres == nil || presRels == nil {
		return fmt.Errorf("%s is not a presentation package", filepath.Base(template))
	}
	slideNo, slideID := 0, 255
	if d.KeepSlides {
		for name := range parts {
			if strings.HasPrefix(name, "ppt/slides/slide") {
				if v, _ := strconv.Atoi(strings.TrimSuffix(strings.TrimPrefix(name, "ppt/slides/slide"), ".xml")); v > slideNo {
					slideNo = v
				}
				parts[name] = replaceTokens(parts[name], d.Tokens, rep, name)
			}
		}
		for _, m := range regexp.MustCompile(`<p:sldId [^>]*id="(\d+)"`).FindAllSubmatch(pres, -1) {
			if v, _ := strconv.Atoi(string(m[1])); v > slideID {
				slideID = v
			}
		}
	} else {
		for name := range parts {
			if strings.HasPrefix(name, "ppt/slides/") || strings.HasPrefix(name, "ppt/notesSlides/") {
				delete(parts, name)
			}
		}
		presRels = regexp.MustCompile(`<Relationship [^>]*Type="[^"]*/relationships/slide"[^>]*/>`).ReplaceAll(presRels, nil)
		ct = regexp.MustCompile(`<Override [^>]*PartName="/ppt/(slides|notesSlides)/[^>]*/>`).ReplaceAll(ct, nil)
		pres = regexp.MustCompile(`(?s)<p:sldIdLst>.*?</p:sldIdLst>|<p:sldIdLst/>|<p:custShowLst>.*?</p:custShowLst>|<p:extLst>.*?</p:extLst>`).ReplaceAll(pres, nil)
	}
	rid := nextRID(presRels)
	var ids strings.Builder

	for si, sf := range d.Slides {
		l := findLayout(sf.Layout)
		if l == nil {
			var names []string
			for _, x := range layouts {
				names = append(names, x.Name)
			}
			return fmt.Errorf("slide %d: no layout %q; this template has: %s", si+1, sf.Layout, strings.Join(names, ", "))
		}
		// Placeholders as the layout declares them, joined to the audit's slots.
		var phs []rawPh
		if n, err := dna.ParseXML(parts[l.Part]); err == nil {
			for _, sp := range n.Find("sp") {
				ph := sp.First("ph")
				if ph == nil {
					continue
				}
				p := rawPh{name: sp.First("cNvPr").A("name"), typ: ph.A("type"), idx: ph.A("idx"), prompt: sp.TextOf("t")}
				for i := range l.Slots {
					if l.Slots[i].ShapeName == p.name && l.Slots[i].Idx == p.idx {
						p.slot = &l.Slots[i]
					}
				}
				phs = append(phs, p)
			}
		}
		find := func(key string) *rawPh {
			for pass := 0; pass < 3; pass++ {
				for i := range phs {
					p := &phs[i]
					switch {
					case pass == 0 && strings.EqualFold(p.name, key), pass == 1 && p.slot != nil && strings.EqualFold(p.slot.Name, key),
						pass == 2 && (strings.EqualFold(p.typ, key) || p.slot != nil && strings.EqualFold(p.slot.PhType, key)):
						return p
					}
				}
			}
			return nil
		}
		phXML := func(p *rawPh) string {
			a := ""
			if p.typ != "" {
				a += ` type="` + p.typ + `"`
			}
			if p.idx != "" {
				a += ` idx="` + p.idx + `"`
			}
			return "<p:ph" + a + "/>"
		}
		var shapes strings.Builder
		id := 2
		sp := func(p *rawPh, body string) {
			fmt.Fprintf(&shapes, `<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>%s</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>`,
				id, esc(p.name), phXML(p), body)
			id++
		}
		keys := make([]string, 0, len(sf.Slots))
		for k := range sf.Slots {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		used := map[*rawPh]bool{}
		for _, k := range keys {
			p := find(k)
			if p == nil || used[p] {
				rep.warn("slide %d (%s): no slot %q", si+1, l.Name, k)
				continue
			}
			used[p] = true
			sp(p, drawingParas(sf.Slots[k], d.AccentFont, 0))
		}
		// Page furniture the layout offers: slide number and footer.
		for i := range phs {
			p := &phs[i]
			switch {
			case used[p]:
			case p.typ == "sldNum":
				sp(p, `<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-GB"/><a:t>‹#›</a:t></a:fld></a:p>`)
			case p.typ == "ftr" && strings.TrimSpace(p.prompt) != "":
				sp(p, `<a:p><a:r><a:rPr lang="en-GB"/><a:t>`+esc(p.prompt)+`</a:t></a:r></a:p>`)
			}
		}
		slideNo++
		part := fmt.Sprintf("ppt/slides/slide%d.xml", slideNo)
		relPart := fmt.Sprintf("ppt/slides/_rels/slide%d.xml.rels", slideNo)
		srels := addRel(nil, "rId1", relOD+"slideLayout", "../"+strings.TrimPrefix(l.Part, "ppt/"))
		box := func(slot string, fallback []string) (dna.Box, bool) {
			for _, k := range append([]string{slot}, fallback...) {
				if k == "" {
					continue
				}
				if p := find(k); p != nil && p.slot != nil && p.slot.Box.W > 0 {
					return p.slot.Box, true
				}
			}
			return dna.Box{}, false
		}
		if t := sf.Table; t != nil && len(t.Header) > 0 {
			bx, ok := box(t.Slot, []string{"tbl", "table", "body"})
			if !ok {
				bx = dna.Box{X: audit.SlideW / 12, Y: audit.SlideH / 3, W: audit.SlideW * 10 / 12}
				rep.warn("slide %d (%s): no table slot; the table was placed on the page grid", si+1, l.Name)
			}
			shapes.WriteString(deckTable(t, bx, id, tableStyle))
			id++
		}
		if im := sf.Image; im != nil {
			bx, ok := box(im.Slot, []string{"pic", "picture", "chart", "body"})
			name, w, h, err := addMedia(parts, "ppt/media/", im.Path)
			switch {
			case err != nil:
				return fmt.Errorf("slide %d: %w", si+1, err)
			case !ok:
				rep.warn("slide %d (%s): no picture slot for %s", si+1, l.Name, filepath.Base(im.Path))
			default:
				// Fit inside the slot, keeping the aspect ratio, centred.
				cx, cy := bx.W, bx.W*int64(h)/int64(w)
				if cy > bx.H {
					cx, cy = bx.H*int64(w)/int64(h), bx.H
				}
				bx.X, bx.Y = bx.X+(bx.W-cx)/2, bx.Y+(bx.H-cy)/2
				srels = addRel(srels, "rId2", relOD+"image", "../media/"+filepath.Base(name))
				fmt.Fprintf(&shapes, `<p:pic><p:nvPicPr><p:cNvPr id="%d" name="Picture" descr="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>`+
					`<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`,
					id, esc(filepath.Base(im.Path)), bx.X, bx.Y, cx, cy)
				id++
			}
		}
		parts[part] = replaceTokens([]byte(xmlHead+`<p:sld `+pNS+`><p:cSld><p:spTree>`+grpHead+shapes.String()+`</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`), d.Tokens, rep, part)
		parts[relPart] = srels
		ct = addOverride(ct, part, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
		presRels = addRel(presRels, fmt.Sprintf("rId%d", rid), relOD+"slide", fmt.Sprintf("slides/slide%d.xml", slideNo))
		slideID++
		fmt.Fprintf(&ids, `<p:sldId id="%d" r:id="rId%d"/>`, slideID, rid)
		rid++
		rep.Slides++
	}
	if bytes.Contains(pres, []byte("</p:sldIdLst>")) {
		pres = bytes.Replace(pres, []byte("</p:sldIdLst>"), []byte(ids.String()+"</p:sldIdLst>"), 1)
	} else if ids.Len() > 0 {
		pres = bytes.Replace(pres, []byte("<p:sldSz"), []byte("<p:sldIdLst>"+ids.String()+"</p:sldIdLst><p:sldSz"), 1)
	}
	ct = bytes.ReplaceAll(ct, []byte("presentationml.template.main+xml"), []byte("presentationml.presentation.main+xml"))
	parts["ppt/presentation.xml"], parts["ppt/_rels/presentation.xml.rels"], parts["[Content_Types].xml"] = pres, presRels, ct
	return writeZip(out, parts)
}

// numericColumns reports which columns hold numbers in most of their rows;
// those are set flush right so the digits line up.
func numericColumns(t *TableFill, cols int) []bool {
	right := make([]bool, cols)
	for c := 1; c < cols; c++ {
		n := 0
		for _, r := range t.Rows {
			if c < len(r) && numeric(r[c]) {
				n++
			}
		}
		right[c] = n > 0 && n*2 >= len(t.Rows)
	}
	return right
}

// deckTable is a native table. Numbers are right-aligned; the look comes
// from the template's own table style.
func deckTable(t *TableFill, bx dna.Box, id int, styleID string) string {
	cols := len(t.Header)
	total := 0.0
	widths := make([]float64, cols)
	for i := range widths {
		widths[i] = 1
		if i == 0 {
			widths[i] = 2
		}
		if i < len(t.Widths) && t.Widths[i] > 0 {
			widths[i] = t.Widths[i]
		}
		total += widths[i]
	}
	right := numericColumns(t, cols)
	const rowH = 338328 // 0.37 in
	var b strings.Builder
	last := ""
	if t.TotalRow {
		last = ` lastRow="1"`
	}
	fmt.Fprintf(&b, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`+
		`<p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"%s>`,
		id, bx.X, bx.Y, bx.W, int64(rowH*(len(t.Rows)+1)), last)
	if styleID != "" {
		b.WriteString(`<a:tableStyleId>` + styleID + `</a:tableStyleId>`)
	}
	b.WriteString(`</a:tblPr><a:tblGrid>`)
	for _, w := range widths {
		fmt.Fprintf(&b, `<a:gridCol w="%d"/>`, int64(float64(bx.W)*w/total))
	}
	b.WriteString(`</a:tblGrid>`)
	row := func(cells []string, head bool) {
		fmt.Fprintf(&b, `<a:tr h="%d">`, rowH)
		for c := 0; c < cols; c++ {
			v := ""
			if c < len(cells) {
				v = cells[c]
			}
			algn, rpr := "l", `<a:rPr lang="en-GB" sz="1100" dirty="0"/>`
			if right[c] {
				algn = "r"
			}
			if head {
				rpr = `<a:rPr lang="en-GB" sz="850" cap="all" spc="60" dirty="0"/>`
			}
			fmt.Fprintf(&b, `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="%s"/><a:r>%s<a:t>%s</a:t></a:r></a:p></a:txBody><a:tcPr marL="0" marR="182880" marT="45720" marB="45720" anchor="ctr"/></a:tc>`, algn, rpr, esc(v))
		}
		b.WriteString(`</a:tr>`)
	}
	row(t.Header, true)
	for _, r := range t.Rows {
		row(r, false)
	}
	b.WriteString(`</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`)
	return b.String()
}

// ---- documents ----

const (
	nsWP  = `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"`
	nsA   = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`
	nsPic = `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`
)

func docPic(rID string, id int, cxEmu, cyEmu int64, name string, back *Backdrop) string {
	graphic := fmt.Sprintf(`<a:graphic %s><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic %s><pic:nvPicPr><pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>`+
		`<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`,
		nsA, nsPic, id, esc(name), rID, cxEmu, cyEmu)
	if back != nil {
		return fmt.Sprintf(`<w:r><w:drawing><wp:anchor %s distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>`+
			`<wp:positionH relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionV><wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>`+
			`<wp:docPr id="%d" name="%s"/><wp:cNvGraphicFramePr/>%s</wp:anchor></w:drawing></w:r>`, nsWP, emu(back.X), emu(back.Y), cxEmu, cyEmu, id, esc(name), graphic)
	}
	return fmt.Sprintf(`<w:r><w:drawing><wp:inline %s distT="0" distB="0" distL="0" distR="0"><wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="%d" name="%s" descr="%s"/>`+
		`<wp:cNvGraphicFramePr><a:graphicFrameLocks %s noChangeAspect="1"/></wp:cNvGraphicFramePr>%s</wp:inline></w:drawing></w:r>`, nsWP, cxEmu, cyEmu, id, esc(name), esc(name), nsA, graphic)
}

type docFiller struct {
	d      FillData
	rep    *FillReport
	parts  map[string][]byte
	styles map[string]string // lower name or id -> id
	rels   []byte
	rid    int
	picID  int
	textW  int // twips
	tableW map[string]int
}

func (f *docFiller) style(names ...string) string {
	for _, n := range names {
		if id, ok := f.styles[strings.ToLower(n)]; ok {
			return id
		}
	}
	return ""
}

func (f *docFiller) runs(text string) string {
	var b strings.Builder
	plain := func(s, rpr string) {
		for i, seg := range strings.Split(s, "\n") {
			if i > 0 {
				b.WriteString(`<w:r><w:br/></w:r>`)
			}
			if seg != "" {
				b.WriteString(`<w:r>` + rpr + `<w:t xml:space="preserve">` + esc(seg) + `</w:t></w:r>`)
			}
		}
	}
	pos := 0
	for _, m := range reInline.FindAllStringSubmatchIndex(text, -1) {
		plain(text[pos:m[0]], "")
		if m[2] >= 0 {
			plain(text[m[2]:m[3]], `<w:rPr><w:b/><w:bCs/></w:rPr>`)
		} else if id := f.style("Serif Accent", "Emphasis"); id != "" {
			plain(text[m[4]:m[5]], `<w:rPr><w:rStyle w:val="`+id+`"/></w:rPr>`)
		} else {
			plain(text[m[4]:m[5]], `<w:rPr><w:i/><w:iCs/></w:rPr>`)
		}
		pos = m[1]
	}
	plain(text[pos:], "")
	return b.String()
}

func (f *docFiller) para(styleID, inner, extraPPr string) string {
	ppr := ""
	if styleID != "" {
		ppr = `<w:pStyle w:val="` + styleID + `"/>`
	}
	if ppr+extraPPr != "" {
		ppr = `<w:pPr>` + ppr + extraPPr + `</w:pPr>`
	}
	return `<w:p>` + ppr + inner + `</w:p>`
}

func (f *docFiller) picture(path string, widthIn float64, back *Backdrop) (string, error) {
	name, w, h, err := addMedia(f.parts, "word/media/", path)
	if err != nil {
		return "", err
	}
	id := fmt.Sprintf("rId%d", f.rid)
	f.rid++
	f.rels = addRel(f.rels, id, relOD+"image", "media/"+filepath.Base(name))
	f.picID++
	cx := emu(widthIn)
	cy := cx * int64(h) / int64(w)
	if back != nil {
		cx, cy = emu(back.W), emu(back.H)
	}
	return docPic(id, f.picID, cx, cy, filepath.Base(path), back), nil
}

func (f *docFiller) table(t *TableFill) string {
	cols := len(t.Header)
	styleID := f.style(t.Style)
	if styleID == "" {
		for name, id := range f.styles {
			if strings.HasSuffix(name, " ledger") {
				styleID = id
			}
		}
	}
	if styleID == "" {
		styleID = f.style("Table Grid", "Grid Table 1 Light")
	}
	width := f.textW
	if w, ok := f.tableW[styleID]; ok {
		width = w
	}
	total := 0.0
	widths := make([]float64, cols)
	for i := range widths {
		widths[i] = 1
		if i == 0 {
			widths[i] = 2.2
		}
		if i < len(t.Widths) && t.Widths[i] > 0 {
			widths[i] = t.Widths[i]
		}
		total += widths[i]
	}
	right := numericColumns(t, cols)
	var b strings.Builder
	b.WriteString(`<w:tbl><w:tblPr>`)
	if styleID != "" {
		b.WriteString(`<w:tblStyle w:val="` + styleID + `"/>`)
	}
	last := 0
	if t.TotalRow {
		last = 1
	}
	fmt.Fprintf(&b, `<w:tblW w:w="%d" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="%d" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid>`, width, last)
	tw := make([]int, cols)
	for i, w := range widths {
		tw[i] = int(float64(width) * w / total)
		fmt.Fprintf(&b, `<w:gridCol w:w="%d"/>`, tw[i])
	}
	b.WriteString(`</w:tblGrid>`)
	head, text, num := f.style("Table Head"), f.style("Table Text"), f.style("Table Number")
	keep := len(t.Rows) <= 14 // a short table stays on one page: each row is kept with the next
	row := func(cells []string, isHead, isLast bool) {
		b.WriteString(`<w:tr><w:trPr><w:cantSplit/>`)
		if isHead {
			b.WriteString(`<w:tblHeader/>`)
		}
		b.WriteString(`</w:trPr>`)
		for c := 0; c < cols; c++ {
			v := ""
			if c < len(cells) {
				v = cells[c]
			}
			st, extra := text, ""
			switch {
			case isHead:
				st = head
				if right[c] {
					extra = `<w:jc w:val="right"/>`
				}
			case right[c]:
				st = num
				if st == "" {
					extra = `<w:jc w:val="right"/>`
				}
			}
			cnf := ""
			if isHead {
				cnf = `<w:cnfStyle w:val="100000000000" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:oddVBand="0" w:evenVBand="0" w:oddHBand="0" w:evenHBand="0" w:firstRowFirstColumn="0" w:firstRowLastColumn="0" w:lastRowFirstColumn="0" w:lastRowLastColumn="0"/>`
			} else if isLast && t.TotalRow {
				cnf = `<w:cnfStyle w:val="010000000000" w:firstRow="0" w:lastRow="1" w:firstColumn="0" w:lastColumn="0" w:oddVBand="0" w:evenVBand="0" w:oddHBand="0" w:evenHBand="0" w:firstRowFirstColumn="0" w:firstRowLastColumn="0" w:lastRowFirstColumn="0" w:lastRowLastColumn="0"/>`
			}
			if keep && !isLast {
				extra = `<w:keepNext/>` + extra
			}
			fmt.Fprintf(&b, `<w:tc><w:tcPr>%s<w:tcW w:w="%d" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>%s</w:tc>`, cnf, tw[c], f.para(st, f.runs(v), extra))
		}
		b.WriteString(`</w:tr>`)
	}
	row(t.Header, true, len(t.Rows) == 0)
	for i, r := range t.Rows {
		row(r, false, i == len(t.Rows)-1)
	}
	// A table butts against whatever follows it; a fixed 8 pt empty line gives
	// the closing rule room without relying on the next style's space-before.
	b.WriteString(`</w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="160" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>`)
	return b.String()
}

func (f *docFiller) kpis(items []KPI) string {
	styleID := ""
	for name, id := range f.styles {
		if strings.HasSuffix(name, " kpi strip") {
			styleID = id
		}
	}
	width := f.textW
	if w, ok := f.tableW[styleID]; ok {
		width = w
	}
	var b strings.Builder
	b.WriteString(`<w:tbl><w:tblPr>`)
	if styleID != "" {
		b.WriteString(`<w:tblStyle w:val="` + styleID + `"/>`)
	}
	fmt.Fprintf(&b, `<w:tblW w:w="%d" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid>`, width)
	cw := width / len(items)
	for range items {
		fmt.Fprintf(&b, `<w:gridCol w:w="%d"/>`, cw)
	}
	b.WriteString(`</w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>`)
	for _, k := range items {
		fmt.Fprintf(&b, `<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr>`, cw)
		b.WriteString(f.para(f.style("KPI Value", "Heading 1"), f.runs(k.Value), ""))
		b.WriteString(f.para(f.style("KPI Label", "Heading 3"), f.runs(k.Label), ""))
		b.WriteString(f.para(f.style("KPI Note"), f.runs(k.Note), ""))
		b.WriteString(`</w:tc>`)
	}
	b.WriteString(`</w:tr></w:tbl>`)
	return b.String()
}

func fillDoc(template, out string, d FillData, rep *FillReport) error {
	parts, err := readZip(template)
	if err != nil {
		return err
	}
	doc := parts["word/document.xml"]
	if doc == nil {
		return fmt.Errorf("%s is not a Word package", filepath.Base(template))
	}
	f := &docFiller{d: d, rep: rep, parts: parts, styles: map[string]string{}, tableW: map[string]int{}, rels: parts["word/_rels/document.xml.rels"], picID: 1000}
	f.rid = nextRID(f.rels)
	attr := func(tag []byte, name string) int {
		m := regexp.MustCompile(`w:` + name + `="(-?\d+)"`).FindSubmatch(tag)
		if m == nil {
			return 0
		}
		v, _ := strconv.Atoi(string(m[1]))
		return v
	}
	pgSz, pgMar := regexp.MustCompile(`<w:pgSz [^>]*>`).FindAll(doc, -1), regexp.MustCompile(`<w:pgMar [^>]*>`).FindAll(doc, -1)
	f.textW = 9026
	if len(pgSz) > 0 && len(pgMar) > 0 {
		f.textW = attr(pgSz[len(pgSz)-1], "w") - attr(pgMar[len(pgMar)-1], "left") - attr(pgMar[len(pgMar)-1], "right")
	}
	if n, err := dna.ParseXML(parts["word/styles.xml"]); err == nil {
		for _, s := range n.All("style") {
			id := s.A("styleId")
			f.styles[strings.ToLower(id)] = id
			f.styles[strings.ToLower(s.Child("name").A("val"))] = id
			// A table style that hangs into the margin is wider than the text.
			if ind := s.First("tblInd"); ind != nil && s.A("type") == "table" {
				if v, _ := strconv.Atoi(ind.A("w")); v < 0 {
					f.tableW[id] = f.textW - v
				}
			}
		}
	}

	var body strings.Builder
	for i, bl := range d.Blocks {
		rep.Blocks++
		sid := f.style(bl.Style)
		if bl.Style != "" && sid == "" {
			rep.warn("block %d: the template has no style %q; Normal was used", i+1, bl.Style)
		}
		lead := ""
		if bl.Background != nil {
			if len(bl.Background.Box) == 4 {
				bl.Background.X, bl.Background.Y, bl.Background.W, bl.Background.H = bl.Background.Box[0], bl.Background.Box[1], bl.Background.Box[2], bl.Background.Box[3]
			}
			pic, err := f.picture(bl.Background.Path, 0, bl.Background)
			if err != nil {
				return fmt.Errorf("block %d: %w", i+1, err)
			}
			lead = pic
		}
		switch {
		case bl.PageBreak:
			body.WriteString(`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`)
		case bl.Table != nil:
			body.WriteString(f.table(bl.Table))
		case len(bl.KPIs) > 0:
			body.WriteString(f.kpis(bl.KPIs))
		case bl.Image != "":
			w := bl.WidthIn
			if w == 0 {
				w = float64(f.textW) / 1440
			}
			pic, err := f.picture(bl.Image, w, nil)
			if err != nil {
				return fmt.Errorf("block %d: %w", i+1, err)
			}
			if sid == "" {
				sid = f.style("Figure")
			}
			body.WriteString(f.para(sid, pic, ""))
		case len(bl.Items) > 0:
			if sid == "" {
				sid = f.style("List Bullet", "List Paragraph")
			}
			for _, it := range bl.Items {
				body.WriteString(f.para(sid, f.runs(it), ""))
			}
		default:
			body.WriteString(f.para(sid, lead+f.runs(bl.Text), ""))
		}
	}

	// The blocks replace the paragraph holding {{body}}; a template without
	// one gets them before its final section properties.
	if open, sect := bytes.Index(doc, []byte("<w:body>")), bytes.LastIndex(doc, []byte("<w:sectPr")); d.ReplaceBody && open >= 0 && sect > open {
		doc = append(append(append([]byte{}, doc[:open+len("<w:body>")]...), body.String()...), doc[sect:]...)
	} else if at := bytes.Index(doc, []byte("{{body}}")); at >= 0 && body.Len() > 0 {
		start := bytes.LastIndex(doc[:at], []byte("<w:p>"))
		if s2 := bytes.LastIndex(doc[:at], []byte("<w:p ")); s2 > start {
			start = s2
		}
		end := at + bytes.Index(doc[at:], []byte("</w:p>")) + len("</w:p>")
		doc = append(append(append([]byte{}, doc[:start]...), body.String()...), doc[end:]...)
	} else if body.Len() > 0 {
		at := bytes.LastIndex(doc, []byte("<w:sectPr"))
		if at < 0 {
			at = bytes.LastIndex(doc, []byte("</w:body>"))
		}
		doc = append(append(append([]byte{}, doc[:at]...), body.String()...), doc[at:]...)
	}
	parts["word/document.xml"] = replaceTokens(doc, d.Tokens, rep, "document")
	for name := range parts {
		if strings.HasPrefix(name, "word/header") || strings.HasPrefix(name, "word/footer") || name == "docProps/core.xml" {
			parts[name] = replaceTokens(parts[name], d.Tokens, rep, name)
		}
	}
	if d.Cover == "dark" && parts["word/media/image3.png"] != nil {
		for _, m := range regexp.MustCompile(`<w:(header|footer)Reference w:type="first" r:id="(rId\d+)"`).FindAllSubmatch(doc, -1) {
			target := regexp.MustCompile(`Id="` + string(m[2]) + `"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="` + string(m[2]) + `"`).FindSubmatch(f.rels)
			if target == nil {
				continue
			}
			part := "word/" + string(append(target[1], target[2]...))
			if string(m[1]) == "header" {
				relName := "word/_rels/" + filepath.Base(part) + ".rels"
				parts[relName] = bytes.ReplaceAll(parts[relName], []byte("media/image1.png"), []byte("media/image3.png"))
			} else {
				parts[part] = regexp.MustCompile(`(?s)<w:r>.*</w:r>`).ReplaceAll(parts[part], nil)
				parts[part] = regexp.MustCompile(`<w:pStyle w:val="[^"]*"/>`).ReplaceAll(parts[part], nil)
			}
		}
	}
	parts["word/_rels/document.xml.rels"] = f.rels
	parts["[Content_Types].xml"] = bytes.ReplaceAll(parts["[Content_Types].xml"], []byte("wordprocessingml.template.main+xml"), []byte("wordprocessingml.document.main+xml"))
	return writeZip(out, parts)
}

// ---- workbooks ----

func fillBook(template, out string, d FillData, rep *FillReport) error {
	f, err := excelize.OpenFile(template)
	if err != nil {
		return err
	}
	defer f.Close()
	for _, sh := range f.GetSheetList() {
		rows, err := f.GetRows(sh, excelize.Options{RawCellValue: true})
		if err != nil {
			return err
		}
		for r, row := range rows {
			for c, v := range row {
				if !strings.Contains(v, "{{") {
					continue
				}
				cell, _ := excelize.CoordinatesToCellName(c+1, r+1)
				whole := reTok.FindString(v) == strings.TrimSpace(v)
				nv := string(replaceTokens([]byte(v), d.Tokens, rep, sh+"!"+cell))
				nv = strings.NewReplacer("&amp;", "&", "&lt;", "<", "&gt;", ">", "&#34;", `"`, "&#39;", "'").Replace(nv)
				if num, err := strconv.ParseFloat(strings.ReplaceAll(nv, ",", ""), 64); err == nil && whole {
					err = f.SetCellValue(sh, cell, num)
				} else {
					err = f.SetCellStr(sh, cell, nv)
				}
				if err != nil {
					return err
				}
			}
		}
	}
	set := func(sh, cell string, v any) error {
		rep.Cells++
		if s, ok := v.(string); ok && strings.HasPrefix(s, "=") {
			return f.SetCellFormula(sh, cell, s[1:])
		}
		return f.SetCellValue(sh, cell, v)
	}
	split := func(key string) (string, string, error) {
		sh, cell, ok := strings.Cut(key, "!")
		if !ok {
			return "", "", fmt.Errorf("cell %q: write it as Sheet!A1", key)
		}
		if idx, _ := f.GetSheetIndex(sh); idx < 0 {
			return "", "", fmt.Errorf("cell %q: no sheet %q (have %s)", key, sh, strings.Join(f.GetSheetList(), ", "))
		}
		return sh, cell, nil
	}
	for key, v := range d.Cells {
		sh, cell, err := split(key)
		if err != nil {
			return err
		}
		if err := set(sh, cell, v); err != nil {
			return err
		}
	}
	// A rows block is addressed by cell ("Data!B5") or, better, by the defined
	// name of the block the template reserved for it ("Data_Rows"): the name
	// survives the template being rearranged. When the data is shorter than the
	// reserved block, the unused rows are hidden so the total sits under the
	// last real row; the formulas keep summing the whole block.
	type named struct {
		sheet      string
		c0, r0, r1 int
	}
	blocks := map[string]named{}
	for _, dn := range f.GetDefinedName() {
		sh, rng, ok := strings.Cut(strings.ReplaceAll(strings.TrimPrefix(dn.RefersTo, "="), "$", ""), "!")
		from, to, isRange := strings.Cut(rng, ":")
		if !ok || !isRange {
			continue
		}
		c0, r0, err1 := excelize.CellNameToCoordinates(from)
		_, r1, err2 := excelize.CellNameToCoordinates(to)
		if err1 == nil && err2 == nil {
			blocks[strings.ToLower(dn.Name)] = named{strings.Trim(sh, "'"), c0, r0, r1}
		}
	}
	for key, block := range d.Rows {
		var sh, cell string
		var reserved *named
		if nb, ok := blocks[strings.ToLower(key)]; ok && !strings.Contains(key, "!") {
			sh, reserved = nb.sheet, &nb
			cell, _ = excelize.CoordinatesToCellName(nb.c0, nb.r0)
		} else {
			var err error
			if sh, cell, err = split(key); err != nil {
				if !strings.Contains(key, "!") && len(blocks) > 0 {
					names := make([]string, 0, len(blocks))
					for _, dn := range f.GetDefinedName() {
						names = append(names, dn.Name)
					}
					return fmt.Errorf("rows %q: not a Sheet!A1 cell or a named block (have %s)", key, strings.Join(names, ", "))
				}
				return err
			}
		}
		c0, r0, err := excelize.CellNameToCoordinates(cell)
		if err != nil {
			return err
		}
		if reserved == nil {
			for _, nb := range blocks {
				if nb.sheet == sh && nb.c0 == c0 && nb.r0 == r0 {
					nb := nb
					reserved = &nb
				}
			}
		}
		if reserved != nil {
			if room := reserved.r1 - reserved.r0 + 1; len(block) > room {
				return fmt.Errorf("rows %q: %d rows given, the template reserves %d", key, len(block), room)
			}
			for r := reserved.r0 + len(block); r <= reserved.r1; r++ {
				if err := f.SetRowVisible(sh, r, false); err != nil {
					return err
				}
			}
		}
		for i, row := range block {
			for j, v := range row {
				if v == nil {
					continue
				}
				name, _ := excelize.CoordinatesToCellName(c0+j, r0+i)
				if err := set(sh, name, v); err != nil {
					return err
				}
			}
		}
	}
	if err := f.UpdateLinkedValue(); err != nil {
		return err
	}
	return f.SaveAs(out)
}
