// Package docx reads and edits Word (.docx) documents in pure Go, with no
// Microsoft Word installation required.
package docx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"sort"
	"strconv"
	"strings"
)

// Doc is a parsed Word (.docx) document.
type Doc struct {
	Path           string          `json:"path"`
	Properties     Properties      `json:"properties"`
	Blocks         []Block         `json:"blocks"`
	Headers        []string        `json:"headers,omitempty"`
	Footers        []string        `json:"footers,omitempty"`
	Comments       []Comment       `json:"comments,omitempty"`
	TrackedChanges []TrackedChange `json:"trackedChanges,omitempty"`
	ImageCount     int             `json:"imageCount"`
	ParagraphCount int             `json:"paragraphCount"`
	TableCount     int             `json:"tableCount"`
}

// Properties holds core document metadata from docProps/core.xml.
type Properties struct {
	Title          string `json:"title,omitempty"`
	Subject        string `json:"subject,omitempty"`
	Creator        string `json:"creator,omitempty"`
	LastModifiedBy string `json:"lastModifiedBy,omitempty"`
	Created        string `json:"created,omitempty"`
	Modified       string `json:"modified,omitempty"`
}

// Block is one top-level item in document order: a paragraph/heading or a table.
type Block struct {
	Index        int        `json:"index"` // 1-based block index
	Kind         string     `json:"kind"`  // "heading", "paragraph", "table"
	Style        string     `json:"style,omitempty"`
	HeadingLevel int        `json:"headingLevel,omitempty"`
	Text         string     `json:"text,omitempty"`
	TableIndex   int        `json:"tableIndex,omitempty"` // 1-based table index when Kind == "table"
	Rows         [][]string `json:"rows,omitempty"`
}

// Comment is a reviewer comment from word/comments.xml.
type Comment struct {
	ID     string `json:"id"`
	Author string `json:"author,omitempty"`
	Date   string `json:"date,omitempty"`
	Text   string `json:"text"`
}

// TrackedChange records a <w:ins> insertion or <w:del> deletion.
type TrackedChange struct {
	Kind   string `json:"kind"` // "insert" or "delete"
	Author string `json:"author,omitempty"`
	Date   string `json:"date,omitempty"`
	Text   string `json:"text"`
	Block  int    `json:"block"` // 1-based block index
}

// Heading is an entry in the document outline.
type Heading struct {
	Block int    `json:"block"`
	Level int    `json:"level"`
	Text  string `json:"text"`
}

// Outline returns every heading block in document order.
func (d *Doc) Outline() []Heading {
	var out []Heading
	for _, b := range d.Blocks {
		if b.Kind == "heading" {
			out = append(out, Heading{Block: b.Index, Level: b.HeadingLevel, Text: b.Text})
		}
	}
	return out
}

// Open parses the .docx file at path.
func Open(path string) (*Doc, error) {
	raw, err := os.ReadFile(path)
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
	if err != nil {
		return nil, fmt.Errorf("open %s as zip: %w", path, err)
	}
	files := make(map[string]*zip.File, len(zr.File))
	for _, f := range zr.File {
		name := strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")
		files[name] = f
	}

	readPart := func(name string) ([]byte, bool, error) {
		f := files[name]
		if f == nil {
			return nil, false, nil
		}
		rc, err := f.Open()
		if err != nil {
			return nil, true, err
		}
		defer rc.Close()
		b, err := io.ReadAll(rc)
		return b, true, err
	}

	docBytes, ok, err := readPart("word/document.xml")
	if err != nil {
		return nil, err
	}
	if !ok {
		return nil, fmt.Errorf("%s is missing word/document.xml", path)
	}

	doc := &Doc{Path: path}

	// Count embedded media images.
	for name := range files {
		if strings.HasPrefix(name, "word/media/") {
			doc.ImageCount++
		}
	}

	// Core properties.
	if propBytes, ok, _ := readPart("docProps/core.xml"); ok {
		doc.Properties = parseCoreProps(propBytes)
	}

	// Comments.
	if cmtBytes, ok, _ := readPart("word/comments.xml"); ok {
		doc.Comments = parseComments(cmtBytes)
	}

	// Headers and footers (sorted by filename).
	var hdrNames, ftrNames []string
	for name := range files {
		if strings.HasPrefix(name, "word/header") && strings.HasSuffix(name, ".xml") {
			hdrNames = append(hdrNames, name)
		} else if strings.HasPrefix(name, "word/footer") && strings.HasSuffix(name, ".xml") {
			ftrNames = append(ftrNames, name)
		}
	}
	sort.Strings(hdrNames)
	sort.Strings(ftrNames)
	for _, name := range hdrNames {
		if b, ok, _ := readPart(name); ok {
			if txt := strings.TrimSpace(extractPlainText(b)); txt != "" {
				doc.Headers = append(doc.Headers, txt)
			}
		}
	}
	for _, name := range ftrNames {
		if b, ok, _ := readPart(name); ok {
			if txt := strings.TrimSpace(extractPlainText(b)); txt != "" {
				doc.Footers = append(doc.Footers, txt)
			}
		}
	}

	// Body blocks (paragraphs, headings, tables) and tracked changes.
	if err := parseBody(docBytes, doc); err != nil {
		return nil, err
	}
	return doc, nil
}

type xmlNode struct {
	Local string
	Attr  []xml.Attr
	Kids  []*xmlNode
	Text  string
}

func (n *xmlNode) attr(local string) string {
	for _, a := range n.Attr {
		if a.Name.Local == local {
			return a.Value
		}
	}
	return ""
}

func (n *xmlNode) child(local string) *xmlNode {
	for _, k := range n.Kids {
		if k.Local == local {
			return k
		}
	}
	return nil
}

func parseTree(data []byte) (*xmlNode, error) {
	dec := xml.NewDecoder(bytes.NewReader(data))
	dec.Strict = false
	root := &xmlNode{}
	stack := []*xmlNode{root}
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, err
		}
		top := stack[len(stack)-1]
		switch t := tok.(type) {
		case xml.StartElement:
			n := &xmlNode{Local: t.Name.Local, Attr: t.Attr}
			top.Kids = append(top.Kids, n)
			stack = append(stack, n)
		case xml.EndElement:
			if len(stack) > 1 {
				stack = stack[:len(stack)-1]
			}
		case xml.CharData:
			if len(t) > 0 {
				top.Text += string(t)
			}
		}
	}
	if len(root.Kids) == 0 {
		return root, nil
	}
	return root.Kids[0], nil
}

func parseCoreProps(data []byte) Properties {
	root, err := parseTree(data)
	if err != nil {
		return Properties{}
	}
	var p Properties
	for _, k := range root.Kids {
		val := strings.TrimSpace(k.Text)
		switch k.Local {
		case "title":
			p.Title = val
		case "subject":
			p.Subject = val
		case "creator":
			p.Creator = val
		case "lastModifiedBy":
			p.LastModifiedBy = val
		case "created":
			p.Created = val
		case "modified":
			p.Modified = val
		}
	}
	return p
}

func parseComments(data []byte) []Comment {
	root, err := parseTree(data)
	if err != nil {
		return nil
	}
	var out []Comment
	for _, k := range root.Kids {
		if k.Local != "comment" {
			continue
		}
		var parts []string
		for _, p := range k.Kids {
			if p.Local == "p" {
				if t := strings.TrimSpace(paragraphText(p, nil, 0)); t != "" {
					parts = append(parts, t)
				}
			}
		}
		out = append(out, Comment{
			ID:     k.attr("id"),
			Author: k.attr("author"),
			Date:   k.attr("date"),
			Text:   strings.Join(parts, "\n"),
		})
	}
	return out
}

func parseBody(data []byte, doc *Doc) error {
	root, err := parseTree(data)
	if err != nil {
		return err
	}
	body := root.child("body")
	if body == nil {
		return nil
	}
	blockIdx := 0
	tableIdx := 0
	for _, k := range body.Kids {
		switch k.Local {
		case "p":
			style := paragraphStyle(k)
			level := headingLevel(style)
			txt := strings.TrimSpace(paragraphText(k, &doc.TrackedChanges, blockIdx+1))
			if txt == "" {
				continue
			}
			blockIdx++
			doc.ParagraphCount++
			kind := "paragraph"
			if level > 0 {
				kind = "heading"
			}
			doc.Blocks = append(doc.Blocks, Block{
				Index:        blockIdx,
				Kind:         kind,
				Style:        style,
				HeadingLevel: level,
				Text:         txt,
			})
		case "tbl":
			rows := parseTable(k, &doc.TrackedChanges, blockIdx+1)
			if len(rows) == 0 {
				continue
			}
			blockIdx++
			tableIdx++
			doc.TableCount++
			doc.Blocks = append(doc.Blocks, Block{
				Index:      blockIdx,
				Kind:       "table",
				TableIndex: tableIdx,
				Rows:       rows,
			})
		}
	}
	return nil
}

func paragraphStyle(p *xmlNode) string {
	if pPr := p.child("pPr"); pPr != nil {
		if ps := pPr.child("pStyle"); ps != nil {
			return ps.attr("val")
		}
	}
	return ""
}

func headingLevel(style string) int {
	s := strings.ToLower(strings.TrimSpace(style))
	if s == "title" {
		return 1
	}
	if strings.HasPrefix(s, "heading") {
		tail := strings.TrimSpace(strings.TrimPrefix(s, "heading"))
		if n, err := strconv.Atoi(tail); err == nil && n >= 1 && n <= 6 {
			return n
		}
	}
	return 0
}

func paragraphText(p *xmlNode, tracked *[]TrackedChange, blockIdx int) string {
	var b strings.Builder
	var walk func(n *xmlNode, inDel bool)
	walk = func(n *xmlNode, inDel bool) {
		switch n.Local {
		case "ins":
			var insBuf strings.Builder
			for _, c := range n.Kids {
				collectRunText(c, &insBuf, false)
			}
			txt := insBuf.String()
			if tracked != nil && strings.TrimSpace(txt) != "" {
				*tracked = append(*tracked, TrackedChange{
					Kind:   "insert",
					Author: n.attr("author"),
					Date:   n.attr("date"),
					Text:   txt,
					Block:  blockIdx,
				})
			}
			b.WriteString(txt)
			return
		case "del":
			var delBuf strings.Builder
			for _, c := range n.Kids {
				collectRunText(c, &delBuf, true)
			}
			txt := delBuf.String()
			if tracked != nil && strings.TrimSpace(txt) != "" {
				*tracked = append(*tracked, TrackedChange{
					Kind:   "delete",
					Author: n.attr("author"),
					Date:   n.attr("date"),
					Text:   txt,
					Block:  blockIdx,
				})
			}
			return
		case "t":
			if !inDel {
				b.WriteString(n.Text)
			}
			return
		case "tab":
			if !inDel {
				b.WriteByte('\t')
			}
			return
		case "br", "cr":
			if !inDel {
				b.WriteByte('\n')
			}
			return
		}
		for _, c := range n.Kids {
			walk(c, inDel)
		}
	}
	for _, c := range p.Kids {
		walk(c, false)
	}
	return b.String()
}

func collectRunText(n *xmlNode, b *strings.Builder, del bool) {
	switch n.Local {
	case "t":
		if !del {
			b.WriteString(n.Text)
		}
		return
	case "delText":
		if del {
			b.WriteString(n.Text)
		}
		return
	case "tab":
		b.WriteByte('\t')
		return
	case "br", "cr":
		b.WriteByte('\n')
		return
	}
	for _, c := range n.Kids {
		collectRunText(c, b, del)
	}
}

func parseTable(tbl *xmlNode, tracked *[]TrackedChange, blockIdx int) [][]string {
	var rows [][]string
	for _, tr := range tbl.Kids {
		if tr.Local != "tr" {
			continue
		}
		var cells []string
		for _, tc := range tr.Kids {
			if tc.Local != "tc" {
				continue
			}
			var parts []string
			for _, k := range tc.Kids {
				if k.Local == "p" {
					if t := strings.TrimSpace(paragraphText(k, tracked, blockIdx)); t != "" {
						parts = append(parts, t)
					}
				}
			}
			cells = append(cells, strings.Join(parts, " "))
		}
		if len(cells) > 0 {
			rows = append(rows, cells)
		}
	}
	return rows
}

func extractPlainText(data []byte) string {
	root, err := parseTree(data)
	if err != nil {
		return ""
	}
	var lines []string
	var walk func(n *xmlNode)
	walk = func(n *xmlNode) {
		if n.Local == "p" {
			if t := strings.TrimSpace(paragraphText(n, nil, 0)); t != "" {
				lines = append(lines, t)
			}
			return
		}
		for _, c := range n.Kids {
			walk(c)
		}
	}
	walk(root)
	return strings.Join(lines, "\n")
}
