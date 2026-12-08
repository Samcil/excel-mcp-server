// Package dna performs deep brand and template discovery ("brand DNA") across
// the files a company already has: PowerPoint decks and templates, Word
// documents and templates, Excel workbooks and templates, and web design
// systems (CSS tokens, HTML copy, inline SVG marks).
//
// Where package brand reads a theme's colour slots with regular expressions,
// dna walks the real package graph: presentation -> master -> layout -> slide,
// styles -> basedOn chains, cellXfs -> usage counts. Every token it reports
// carries evidence (which part, how often) and a confidence, and everything it
// could not establish is returned as a diagnostic rather than a silent default.
package dna

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"path"
	"sort"
	"strings"
)

// Node is a namespace-light XML element: names are local, attributes are keyed
// by local name, except relationship attributes which keep an "r:" prefix so
// r:id and id never collide.
type Node struct {
	Name string
	Attr map[string]string
	Kids []*Node
	Text string
}

const relNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

// ParseXML reads data into a Node tree. It is tolerant: a truncated document
// returns the tree read so far together with the error.
func ParseXML(data []byte) (*Node, error) {
	dec := xml.NewDecoder(bytes.NewReader(data))
	dec.Strict = false
	root := &Node{Name: "#root"}
	stack := []*Node{root}
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return firstKid(root), err
		}
		switch t := tok.(type) {
		case xml.StartElement:
			n := &Node{Name: t.Name.Local}
			if len(t.Attr) > 0 {
				n.Attr = make(map[string]string, len(t.Attr))
				for _, a := range t.Attr {
					key := a.Name.Local
					if a.Name.Space == relNS {
						key = "r:" + key
					}
					n.Attr[key] = a.Value
				}
			}
			top := stack[len(stack)-1]
			top.Kids = append(top.Kids, n)
			stack = append(stack, n)
		case xml.EndElement:
			if len(stack) > 1 {
				stack = stack[:len(stack)-1]
			}
		case xml.CharData:
			stack[len(stack)-1].Text += string(t)
		}
	}
	return firstKid(root), nil
}

func firstKid(n *Node) *Node {
	if len(n.Kids) == 0 {
		return &Node{Name: "#empty"}
	}
	return n.Kids[0]
}

// A returns attribute name, or "" when n is nil or the attribute is absent.
func (n *Node) A(name string) string {
	if n == nil {
		return ""
	}
	return n.Attr[name]
}

// Has reports whether attribute name is present.
func (n *Node) Has(name string) bool {
	if n == nil {
		return false
	}
	_, ok := n.Attr[name]
	return ok
}

// Child descends through direct children by name; nil-safe at every step.
func (n *Node) Child(names ...string) *Node {
	cur := n
	for _, name := range names {
		if cur == nil {
			return nil
		}
		var next *Node
		for _, k := range cur.Kids {
			if k.Name == name {
				next = k
				break
			}
		}
		cur = next
	}
	return cur
}

// All returns the direct children called name.
func (n *Node) All(name string) []*Node {
	if n == nil {
		return nil
	}
	var out []*Node
	for _, k := range n.Kids {
		if k.Name == name {
			out = append(out, k)
		}
	}
	return out
}

// Find returns every descendant called name, in document order.
func (n *Node) Find(name string) []*Node {
	if n == nil {
		return nil
	}
	var out []*Node
	var walk func(*Node)
	walk = func(c *Node) {
		for _, k := range c.Kids {
			if k.Name == name {
				out = append(out, k)
			}
			walk(k)
		}
	}
	walk(n)
	return out
}

// First returns the first descendant called name, or nil.
func (n *Node) First(name string) *Node {
	if n == nil {
		return nil
	}
	for _, k := range n.Kids {
		if k.Name == name {
			return k
		}
		if f := k.First(name); f != nil {
			return f
		}
	}
	return nil
}

// TextOf concatenates the text of every descendant element called leaf
// ("t" for both DrawingML and WordprocessingML runs).
func (n *Node) TextOf(leaf string) string {
	var b strings.Builder
	for _, t := range n.Find(leaf) {
		b.WriteString(t.Text)
	}
	return b.String()
}

// Pkg is an OOXML package held in memory.
type Pkg struct {
	Path  string
	Parts map[string][]byte
	Names []string // sorted part names
	cache map[string]*Node
}

// OpenPkg reads every part of the zip at path.
func OpenPkg(p string) (*Pkg, error) {
	raw, err := os.ReadFile(p)
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
	if err != nil {
		return nil, fmt.Errorf("%s is not an OOXML package: %w", path.Base(strings.ReplaceAll(p, "\\", "/")), err)
	}
	pk := &Pkg{Path: p, Parts: map[string][]byte{}, cache: map[string]*Node{}}
	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			continue
		}
		b, _ := io.ReadAll(rc)
		rc.Close()
		name := strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")
		pk.Parts[name] = b
		pk.Names = append(pk.Names, name)
	}
	sort.Strings(pk.Names)
	return pk, nil
}

// XML returns the parsed part, or nil when it is missing.
func (p *Pkg) XML(name string) *Node {
	if n, ok := p.cache[name]; ok {
		return n
	}
	data, ok := p.Parts[name]
	if !ok {
		return nil
	}
	n, _ := ParseXML(data)
	p.cache[name] = n
	return n
}

// Rel is one resolved relationship of a part.
type Rel struct {
	ID, Type, Target string
	External         bool
}

// Rels returns the relationships of part, keyed by id, with internal targets
// resolved to package-absolute part names.
func (p *Pkg) Rels(part string) map[string]Rel {
	dir, base := path.Split(part)
	n := p.XML(dir + "_rels/" + base + ".rels")
	out := map[string]Rel{}
	for _, r := range n.All("Relationship") {
		rel := Rel{ID: r.A("Id"), Type: path.Base(r.A("Type")), Target: r.A("Target"), External: r.A("TargetMode") == "External"}
		if !rel.External {
			if strings.HasPrefix(rel.Target, "/") {
				rel.Target = strings.TrimPrefix(rel.Target, "/")
			} else {
				rel.Target = path.Clean(dir + rel.Target)
			}
		}
		out[rel.ID] = rel
	}
	return out
}

// RelOfType returns the first relationship target of the given type suffix
// (e.g. "slideLayout", "theme"), or "".
func (p *Pkg) RelOfType(part, typ string) string {
	rels := p.Rels(part)
	ids := make([]string, 0, len(rels))
	for id := range rels {
		ids = append(ids, id)
	}
	sort.Strings(ids)
	for _, id := range ids {
		if rels[id].Type == typ {
			return rels[id].Target
		}
	}
	return ""
}

// WithPrefix lists part names under prefix ending in suffix, in natural order
// (slide2 before slide10).
func (p *Pkg) WithPrefix(prefix, suffix string) []string {
	var out []string
	for _, n := range p.Names {
		if strings.HasPrefix(n, prefix) && strings.HasSuffix(n, suffix) && !strings.Contains(n[len(prefix):], "/") {
			out = append(out, n)
		}
	}
	sort.SliceStable(out, func(i, j int) bool { return naturalLess(out[i], out[j]) })
	return out
}

func naturalLess(a, b string) bool {
	na, nb := trailingNumber(a), trailingNumber(b)
	if na != nb {
		return na < nb
	}
	return a < b
}

func trailingNumber(s string) int {
	s = strings.TrimSuffix(s, path.Ext(s))
	n, mul := 0, 1
	for i := len(s) - 1; i >= 0 && s[i] >= '0' && s[i] <= '9'; i-- {
		n += int(s[i]-'0') * mul
		mul *= 10
	}
	return n
}
