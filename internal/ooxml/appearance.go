package ooxml

import (
	"bytes"
	"fmt"
	"strconv"

	"office-mcp/internal/excel"
)

// Excel's defaults when a sheet does not state them: 8.43 characters plus
// padding (64 px) and the row height of an 11 pt default font.
const (
	defaultColWidth  = 9.140625
	defaultRowHeight = 15.0
)

// Appearance reports how r on sheet looks: column widths, row heights, each
// cell's format, merges, frozen panes and gridlines.
//
// The worksheet part is scanned as raw bytes rather than through
// encoding/xml: only a handful of attributes on <row> and <c> matter here, and
// a byte scan of a 20 MB sheet takes a few tens of milliseconds where
// tokenising it takes a second.
func (p *Package) Appearance(sheet string, r excel.Rect) (*excel.Appearance, error) {
	if r.IsZero() {
		return nil, fmt.Errorf("appearance of %q needs a non-empty range", sheet)
	}
	entry, err := p.Sheet(sheet)
	if err != nil {
		return nil, err
	}
	if entry.IsChart {
		return nil, fmt.Errorf("%q is a chart sheet and has no cells", sheet)
	}
	styles, err := p.StyleSheet()
	if err != nil {
		return nil, err
	}
	data, err := p.readPart(entry.Part)
	if err != nil {
		return nil, err
	}
	app := scanGeometry(data, r)
	internFormats(app, styles)
	return app, nil
}

// internFormats turns the xf index scanGeometry left in each Styles slot into
// an index into app.Formats, resolving each distinct xf once.
func internFormats(app *excel.Appearance, styles *StyleSheet) {
	byXf := make([]int32, len(styles.Formats))
	for i := range byXf {
		byXf[i] = -1
	}
	seen := map[excel.CellFormat]uint32{}
	app.Formats = app.Formats[:0]
	intern := func(xf uint32) uint32 {
		if int(xf) >= len(byXf) {
			xf = 0
		}
		if i := byXf[xf]; i >= 0 {
			return uint32(i)
		}
		f := styles.Formats[xf]
		i, ok := seen[f]
		if !ok {
			i = uint32(len(app.Formats))
			app.Formats = append(app.Formats, f)
			seen[f] = i
		}
		byXf[xf] = int32(i)
		return i
	}
	intern(0) // Formats[0] is the workbook default
	for i, xf := range app.Styles {
		app.Styles[i] = intern(xf)
	}
}

// geometry carries the sheet-wide facts read before <sheetData>.
type geometry struct {
	defaultWidth, defaultHeight float64
	rowsHidden                  bool
	viewSeen                    bool
	viewTopCol, viewTopRow      int
	xSplit, ySplit              int
	frozen                      bool
}

func scanGeometry(data []byte, r excel.Rect) *excel.Appearance {
	cols, rows := r.Cols(), r.Rows()
	app := &excel.Appearance{
		Rect:          r,
		ColWidths:     make([]float64, cols),
		RowHeights:    make([]float64, rows),
		Styles:        make([]uint32, cols*rows),
		ShowGridlines: true,
	}
	colStyle := make([]uint32, cols)
	g := geometry{defaultWidth: -1, defaultHeight: defaultRowHeight, viewTopCol: 1, viewTopRow: 1}
	sc := tagScanner{data: data}
	started := false
	// start fills the defaults once everything before <sheetData> is known.
	start := func() {
		started = true
		if g.defaultWidth < 0 {
			g.defaultWidth = defaultColWidth
		}
		for i := range app.ColWidths {
			if app.ColWidths[i] == 0 {
				app.ColWidths[i] = g.defaultWidth
			} else if app.ColWidths[i] < 0 {
				app.ColWidths[i] = 0
			}
		}
		h := g.defaultHeight
		if g.rowsHidden {
			h = 0
		}
		for i := range app.RowHeights {
			app.RowHeights[i] = h
			copy(app.Styles[i*cols:(i+1)*cols], colStyle)
		}
	}

	row, col := 0, 0
	var rowStyles []uint32
	for {
		name, end, attrs, ok := sc.next()
		if !ok {
			break
		}
		if end {
			if bytes.Equal(name, []byte("sheetData")) && !started {
				start()
			}
			continue
		}
		switch string(name) {
		case "sheetView":
			if g.viewSeen {
				continue
			}
			g.viewSeen = true
			if v := attrValue(attrs, "showGridLines"); v != nil && !attrTrue(string(v)) {
				app.ShowGridlines = false
			}
			if c, rr, ok := parseCellRef(attrValue(attrs, "topLeftCell")); ok {
				g.viewTopCol, g.viewTopRow = c, rr
			}
		case "pane":
			if g.frozen || !g.viewSeen {
				continue
			}
			state := string(attrValue(attrs, "state"))
			if state == "frozen" || state == "frozenSplit" {
				g.frozen = true
				g.xSplit = int(parseFloat(attrValue(attrs, "xSplit"), 0))
				g.ySplit = int(parseFloat(attrValue(attrs, "ySplit"), 0))
			}
		case "sheetFormatPr":
			if v := attrValue(attrs, "defaultColWidth"); v != nil {
				g.defaultWidth = parseFloat(v, defaultColWidth)
			} else if v := attrValue(attrs, "baseColWidth"); v != nil {
				// 64 px for the usual base of 8 characters; 7 px per character.
				g.defaultWidth = parseFloat(v, 8) + defaultColWidth - 8
			}
			g.defaultHeight = parseFloat(attrValue(attrs, "defaultRowHeight"), defaultRowHeight)
			g.rowsHidden = attrTrue(string(attrValue(attrs, "zeroHeight")))
		case "col":
			lo, hi := atoi(attrValue(attrs, "min")), atoi(attrValue(attrs, "max"))
			w := parseFloat(attrValue(attrs, "width"), 0)
			if attrTrue(string(attrValue(attrs, "hidden"))) {
				w = -1 // hidden; start() turns it into 0 after defaults fill the rest
			}
			style := uint32(atoi(attrValue(attrs, "style")))
			for c := max(lo, r.Col1); c <= min(hi, r.Col2); c++ {
				app.ColWidths[c-r.Col1] = w
				colStyle[c-r.Col1] = style
			}
		case "sheetData":
			start()
			if bytes.HasSuffix(attrs, []byte("/")) {
				continue
			}
		case "row":
			if !started {
				start()
			}
			row++
			if v := attrValue(attrs, "r"); v != nil {
				row = atoi(v)
			}
			col = 0
			if row > r.Row2 {
				sc.skipPast("sheetData")
				continue
			}
			if row < r.Row1 {
				rowStyles = nil
				continue
			}
			i := row - r.Row1
			if v := attrValue(attrs, "ht"); v != nil {
				app.RowHeights[i] = parseFloat(v, g.defaultHeight)
			} else if g.rowsHidden {
				app.RowHeights[i] = g.defaultHeight
			}
			if attrTrue(string(attrValue(attrs, "hidden"))) {
				app.RowHeights[i] = 0
			}
			rowStyles = app.Styles[i*cols : (i+1)*cols]
			if attrTrue(string(attrValue(attrs, "customFormat"))) {
				s := uint32(atoi(attrValue(attrs, "s")))
				for j := range rowStyles {
					rowStyles[j] = s
				}
			}
		case "c":
			col++
			if c, _, ok := parseCellRef(attrValue(attrs, "r")); ok {
				col = c
			}
			if rowStyles != nil && col >= r.Col1 && col <= r.Col2 {
				rowStyles[col-r.Col1] = uint32(atoi(attrValue(attrs, "s")))
			}
		case "mergeCell":
			if m, err := excel.ParseRect(string(attrValue(attrs, "ref"))); err == nil {
				if _, ok := m.Intersect(r); ok {
					app.Merges = append(app.Merges, m)
				}
			}
		}
	}
	if !started {
		start()
	}
	if g.frozen {
		if g.ySplit > 0 {
			app.FrozenRows = g.viewTopRow - 1 + g.ySplit
		}
		if g.xSplit > 0 {
			app.FrozenCols = g.viewTopCol - 1 + g.xSplit
		}
	}
	return app
}

// tagScanner walks the element tags of an XML document as byte slices. It
// relies on what well-formed XML guarantees: '<' never appears unescaped in
// text or attribute values, so every '<' starts markup.
type tagScanner struct {
	data []byte
	pos  int
}

// next returns the local name of the next element tag, whether it is an end
// tag, and the raw bytes between the name and '>' (attributes, plus a
// trailing '/' on an empty element).
func (s *tagScanner) next() (name []byte, end bool, attrs []byte, ok bool) {
	for {
		i := bytes.IndexByte(s.data[s.pos:], '<')
		if i < 0 {
			return nil, false, nil, false
		}
		s.pos += i + 1
		rest := s.data[s.pos:]
		switch {
		case bytes.HasPrefix(rest, []byte("!--")):
			s.skipTo("-->")
			continue
		case bytes.HasPrefix(rest, []byte("![CDATA[")):
			s.skipTo("]]>")
			continue
		case len(rest) > 0 && (rest[0] == '?' || rest[0] == '!'):
			s.skipTo(">")
			continue
		}
		if len(rest) > 0 && rest[0] == '/' {
			end = true
			rest = rest[1:]
		}
		n := 0
		for n < len(rest) && !isNameEnd(rest[n]) {
			n++
		}
		name = rest[:n]
		if k := bytes.IndexByte(name, ':'); k >= 0 {
			name = name[k+1:]
		}
		gt := bytes.IndexByte(rest[n:], '>')
		if gt < 0 {
			return nil, false, nil, false
		}
		attrs = rest[n : n+gt]
		s.pos += len(s.data[s.pos:]) - len(rest) + n + gt + 1
		return name, end, attrs, true
	}
}

func (s *tagScanner) skipTo(marker string) {
	if i := bytes.Index(s.data[s.pos:], []byte(marker)); i >= 0 {
		s.pos += i + len(marker)
	} else {
		s.pos = len(s.data)
	}
}

// skipPast jumps to just after the end tag of element local, without visiting
// the tags in between.
func (s *tagScanner) skipPast(local string) {
	marker := []byte(local + ">")
	for {
		i := bytes.Index(s.data[s.pos:], marker)
		if i < 0 {
			s.pos = len(s.data)
			return
		}
		at := s.pos + i
		s.pos = at + len(marker)
		lt := bytes.LastIndexByte(s.data[:at], '<')
		if lt >= 0 && lt+1 < at && s.data[lt+1] == '/' && !bytes.ContainsAny(s.data[lt:at], " \t\r\n>") {
			return
		}
	}
}

func isNameEnd(c byte) bool {
	return c == ' ' || c == '>' || c == '/' || c == '\t' || c == '\r' || c == '\n'
}

// attrValue returns the value of the attribute called name in attrs, or nil.
func attrValue(attrs []byte, name string) []byte {
	for i := 0; i < len(attrs); {
		for i < len(attrs) && (attrs[i] == ' ' || attrs[i] == '\t' || attrs[i] == '\r' || attrs[i] == '\n') {
			i++
		}
		eq := bytes.IndexByte(attrs[i:], '=')
		if eq < 0 {
			return nil
		}
		key := bytes.TrimSpace(attrs[i : i+eq])
		j := i + eq + 1
		for j < len(attrs) && attrs[j] != '"' && attrs[j] != '\'' {
			j++
		}
		if j >= len(attrs) {
			return nil
		}
		q := attrs[j]
		k := bytes.IndexByte(attrs[j+1:], q)
		if k < 0 {
			return nil
		}
		if string(key) == name {
			return attrs[j+1 : j+1+k]
		}
		i = j + 1 + k + 1
	}
	return nil
}

func atoi(b []byte) int {
	n := 0
	for _, c := range b {
		if c < '0' || c > '9' {
			break
		}
		n = n*10 + int(c-'0')
	}
	return n
}

func parseFloat(b []byte, fallback float64) float64 {
	if b == nil {
		return fallback
	}
	v, err := strconv.ParseFloat(string(b), 64)
	if err != nil {
		return fallback
	}
	return v
}

// parseCellRef parses "AB12" (or "$AB$12") without allocating.
func parseCellRef(b []byte) (col, row int, ok bool) {
	i := 0
	if i < len(b) && b[i] == '$' {
		i++
	}
	for i < len(b) {
		c := b[i] | 0x20 // lower-case letters
		if c < 'a' || c > 'z' {
			break
		}
		col = col*26 + int(c-'a'+1)
		i++
	}
	if i < len(b) && b[i] == '$' {
		i++
	}
	for i < len(b) && b[i] >= '0' && b[i] <= '9' {
		row = row*10 + int(b[i]-'0')
		i++
	}
	return col, row, col > 0 && row > 0 && i == len(b)
}
