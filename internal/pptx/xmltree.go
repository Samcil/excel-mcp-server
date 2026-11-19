package pptx

import (
	"bytes"
	"encoding/xml"
	"io"
	"strings"
)

// node is a parsed XML element. Slide XML nests drawing, table, chart and
// markup-compatibility elements arbitrarily, so the reader walks a small tree
// rather than unmarshalling into fixed structs.
type node struct {
	Space string // namespace URI
	Local string
	Attr  []xml.Attr
	Kids  []*node
	Text  string // character data directly inside this element
}

const (
	nsMC  = "http://schemas.openxmlformats.org/markup-compatibility/2006"
	nsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)

// parseXML reads a whole document into a tree. mc:AlternateContent is
// resolved while parsing: the Fallback is kept (it uses only the base schema
// every reader understands), or the first Choice when there is no Fallback.
func parseXML(data []byte) (*node, error) {
	dec := xml.NewDecoder(bytes.NewReader(data))
	dec.Strict = false
	root := &node{}
	stack := []*node{root}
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
			n := &node{Space: t.Name.Space, Local: t.Name.Local, Attr: t.Attr}
			top.Kids = append(top.Kids, n)
			stack = append(stack, n)
		case xml.EndElement:
			if top.Space == nsMC && top.Local == "AlternateContent" {
				resolveAlternate(stack[len(stack)-2], top)
			}
			stack = stack[:len(stack)-1]
		case xml.CharData:
			top.Text += string(t)
		}
	}
	if len(root.Kids) == 0 {
		return nil, io.ErrUnexpectedEOF
	}
	return root.Kids[0], nil
}

// resolveAlternate replaces ac in parent with the children of its chosen branch.
func resolveAlternate(parent, ac *node) {
	var chosen *node
	for _, k := range ac.Kids {
		if k.Space == nsMC && k.Local == "Fallback" {
			chosen = k
		}
	}
	if chosen == nil {
		for _, k := range ac.Kids {
			if k.Space == nsMC && k.Local == "Choice" {
				chosen = k
				break
			}
		}
	}
	out := make([]*node, 0, len(parent.Kids))
	for _, k := range parent.Kids {
		if k == ac {
			if chosen != nil {
				out = append(out, chosen.Kids...)
			}
			continue
		}
		out = append(out, k)
	}
	parent.Kids = out
}

// child returns the first child with the given local name.
func (n *node) child(local string) *node {
	if n == nil {
		return nil
	}
	for _, k := range n.Kids {
		if k.Local == local {
			return k
		}
	}
	return nil
}

// path follows a chain of local names.
func (n *node) path(locals ...string) *node {
	for _, l := range locals {
		n = n.child(l)
	}
	return n
}

// children returns every child with the given local name.
func (n *node) children(local string) []*node {
	if n == nil {
		return nil
	}
	var out []*node
	for _, k := range n.Kids {
		if k.Local == local {
			out = append(out, k)
		}
	}
	return out
}

// find returns the first descendant (depth first) with the given local name.
func (n *node) find(local string) *node {
	if n == nil {
		return nil
	}
	for _, k := range n.Kids {
		if k.Local == local {
			return k
		}
		if f := k.find(local); f != nil {
			return f
		}
	}
	return nil
}

// findAll returns every descendant with the given local name, not descending
// into matches.
func (n *node) findAll(local string) []*node {
	var out []*node
	var rec func(*node)
	rec = func(m *node) {
		for _, k := range m.Kids {
			if k.Local == local {
				out = append(out, k)
				continue
			}
			rec(k)
		}
	}
	if n != nil {
		rec(n)
	}
	return out
}

// attr returns an attribute by local name, ignoring its namespace.
func (n *node) attr(local string) string {
	if n == nil {
		return ""
	}
	for _, a := range n.Attr {
		if a.Name.Local == local {
			return a.Value
		}
	}
	return ""
}

// relAttr returns an r:-namespaced attribute such as r:id or r:embed.
func (n *node) relAttr(local string) string {
	if n == nil {
		return ""
	}
	for _, a := range n.Attr {
		if a.Name.Local == local && a.Name.Space == nsRel {
			return a.Value
		}
	}
	return ""
}

// value returns the trimmed character data of a child, e.g. <c:v>.
func (n *node) value(local string) string {
	return strings.TrimSpace(n.child(local).text())
}

func (n *node) text() string {
	if n == nil {
		return ""
	}
	return n.Text
}
