package ppttools

import (
	"fmt"
	"slices"
	"strconv"
	"strings"

	"office-mcp/internal/pptx"
)

// SlideSelection is the slide choice shared by the tools that take one. It is
// not named Slides, which would hide its field from the schema (see
// tool.Format).
type SlideSelection struct {
	Slides []int `json:"slides,omitempty" jsonschema:"Slide numbers to use, counting from 1 (e.g. [2, 5]). Omit for every slide"`
}

// Check rejects slide numbers below 1 and drops repeats, keeping order.
func (s *SlideSelection) Check() error {
	var seen []int
	for _, n := range s.Slides {
		if n < 1 {
			return fmt.Errorf("slide %d does not exist: slides are numbered from 1; omit slides to mean every slide", n)
		}
		if !slices.Contains(seen, n) {
			seen = append(seen, n)
		}
	}
	s.Slides = seen
	return nil
}

// Pick returns the selected slides of d, or all of them when none were named.
func (s *SlideSelection) Pick(d *pptx.Deck) ([]*pptx.Slide, error) {
	if len(s.Slides) == 0 {
		return d.Slides, nil
	}
	out := make([]*pptx.Slide, 0, len(s.Slides))
	for _, n := range s.Slides {
		sl, err := d.Slide(n)
		if err != nil {
			return nil, err
		}
		out = append(out, sl)
	}
	return out, nil
}

// slideList formats slide numbers as a JSON-style list for suggested calls.
func slideList(ns []int) string {
	parts := make([]string, len(ns))
	for i, n := range ns {
		parts[i] = strconv.Itoa(n)
	}
	return "[" + strings.Join(parts, ", ") + "]"
}

// kindOrder fixes the order shape kinds are listed in.
var kindOrder = []pptx.Kind{
	pptx.KindText, pptx.KindTable, pptx.KindChart, pptx.KindPicture, pptx.KindSmartArt,
	pptx.KindEmbedded, pptx.KindMedia, pptx.KindGroup, pptx.KindShape, pptx.KindConnector, pptx.KindOther,
}

// kindSummary renders shape counts as "2 text, 1 table".
func kindSummary(counts map[pptx.Kind]int) string {
	var parts []string
	for _, k := range kindOrder {
		if n := counts[k]; n > 0 {
			parts = append(parts, fmt.Sprintf("%d %s", n, k))
		}
	}
	if len(parts) == 0 {
		return "none"
	}
	return strings.Join(parts, ", ")
}

// oneLine collapses whitespace so text fits a table cell or heading.
func oneLine(s string) string { return strings.Join(strings.Fields(s), " ") }

func slideHeading(s *pptx.Slide) string {
	if s.Title == "" {
		return fmt.Sprintf("Slide %d", s.Number)
	}
	return fmt.Sprintf("Slide %d: %s", s.Number, oneLine(s.Title))
}
