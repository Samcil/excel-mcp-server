package render

import (
	"image/color"
	"strings"

	"office-mcp/internal/excel"
)

// Class is what a cell holds, as the layout picture colours it. The order is
// also the tie-break priority when a block of cells shares one pixel: later
// classes are rarer and say more about how a sheet works.
type Class uint8

const (
	Empty      Class = iota
	Label            // text constant
	Input            // number or boolean constant
	DateInput        // date constant
	Formula          // formula over this sheet only
	CrossSheet       // formula referring to another sheet
	External         // formula referring to another workbook
	Error            // any cell showing an error value
	NumClasses
)

var classNames = [NumClasses]string{
	"empty", "text", "input number", "input date", "formula", "formula → other sheet", "formula → other workbook", "error",
}

func (c Class) String() string { return classNames[c] }

// classColors are chosen to stay distinct for common colour-vision
// deficiencies by varying lightness as well as hue, and so that the
// financial-modelling convention (blue inputs, green links) still reads.
var classColors = [NumClasses]color.RGBA{
	Empty:      rgb(0xFFFFFF),
	Label:      rgb(0xFDE68A), // pale amber
	Input:      rgb(0x3B82F6), // blue
	DateInput:  rgb(0xC4B5FD), // lavender
	Formula:    rgb(0xB4B4BC), // grey
	CrossSheet: rgb(0x34D399), // green
	External:   rgb(0xF97316), // orange
	Error:      rgb(0xDC2626), // red
}

// ClassColor is the fill the layout picture gives class c.
func ClassColor(c Class) color.RGBA { return classColors[c] }

// Classify reports the class of one cell.
func Classify(c *excel.Cell) Class {
	switch {
	case c.Kind == excel.Error:
		return Error
	case c.Formula != "":
		switch otherSheet, otherBook := formulaReach(c.Formula); {
		case otherBook:
			return External
		case otherSheet:
			return CrossSheet
		}
		return Formula
	}
	switch c.Kind {
	case excel.Text:
		return Label
	case excel.Number, excel.Bool:
		return Input
	case excel.Date:
		return DateInput
	}
	return Empty
}

// formulaReach reports whether a formula refers to another sheet (a "!"
// outside string literals) and whether that sheet is in another workbook (a
// "[n]" link index or a "[Book.xlsx]" name before the "!").
func formulaReach(f string) (otherSheet, otherBook bool) {
	if strings.IndexByte(f, '!') < 0 {
		return false, false
	}
	inString, pendingBook := false, false
	for i := 0; i < len(f); i++ {
		switch ch := f[i]; {
		case ch == '"':
			inString = !inString
		case inString:
		case ch == '[':
			end := strings.IndexByte(f[i:], ']')
			if end < 0 {
				continue
			}
			if inner := f[i+1 : i+end]; isLinkIndex(inner) || strings.Contains(strings.ToLower(inner), ".xl") {
				pendingBook = true
			}
			i += end
		case ch == '!':
			otherSheet = true
			if pendingBook {
				return true, true
			}
		}
	}
	return otherSheet, false
}

func isLinkIndex(s string) bool {
	if s == "" {
		return false
	}
	for i := 0; i < len(s); i++ {
		if s[i] < '0' || s[i] > '9' {
			return false
		}
	}
	return true
}

// Counts tallies cells by class.
type Counts [NumClasses]int

// Total is the number of cells counted.
func (c *Counts) Total() int {
	n := 0
	for _, v := range c {
		n += v
	}
	return n
}

// Dominant is the class a block of cells is drawn as: an error anywhere in the
// block wins, so no error can hide inside an aggregate; otherwise the most
// common non-empty class, ties going to the rarer class; Empty only when
// every cell is empty.
func (c *Counts) Dominant() Class {
	if c[Error] > 0 {
		return Error
	}
	best, most := Empty, 0
	for k := Label; k < NumClasses; k++ {
		if c[k] > 0 && c[k] >= most {
			best, most = k, c[k]
		}
	}
	return best
}

// Shade is the colour of a block: its dominant class, washed towards white in
// proportion to the block's empty cells, so sparse blocks look sparse. The
// wash stops at 35% strength so a single cell in a large block stays visible.
// Errors are never washed.
func (c *Counts) Shade() color.RGBA {
	d := c.Dominant()
	if d == Empty || d == Error {
		return classColors[d]
	}
	total := c.Total()
	filled := float64(total-c[Empty]) / float64(total)
	return mix(classColors[Empty], classColors[d], 0.35+0.65*filled)
}
