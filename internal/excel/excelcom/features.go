//go:build windows

package excelcom

import (
	"context"
	"errors"
	"fmt"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
)

// Caps keep one call bounded on very large sheets; anything capped is named in
// SheetFeatures.Truncated so a short list is never taken as complete.
const (
	maxItemsPerFeature = 500
	maxMergeProbes     = 20000
)

// Features reports the sheet's merges, comments, hyperlinks, validation,
// conditional formats, pictures, frozen panes and protection.
//
// Excel raises errors for ordinary absences (no validated cells, no
// comments), so each collector treats a failed lookup as "none" and only a
// failure to reach the collection at all as unsupported.
func (sh *Sheet) Features(ctx context.Context) (*excel.SheetFeatures, error) {
	f := &excel.SheetFeatures{}
	err := sh.with(ctx, func(ws *ole.IDispatch) error {
		used, err := getObj(ws, "UsedRange")
		if err != nil {
			return err
		}
		defer used.Release()
		collectMerges(f, used)
		collectComments(f, ws)
		collectHyperlinks(f, ws)
		collectValidations(f, used)
		collectConditionalFormats(f, ws)
		collectPictures(f, ws)
		sh.collectFreezePanes(f, ws)
		collectProtection(f, ws)
		return nil
	})
	if err != nil {
		return nil, err
	}
	return f, nil
}

func capped(f *excel.SheetFeatures, feature string, total int) {
	if total > maxItemsPerFeature {
		f.Truncated = append(f.Truncated, fmt.Sprintf("%s (%d present, first %d returned)", feature, total, maxItemsPerFeature))
	}
}

// collectMerges finds merged areas without visiting every cell: Range.MergeCells
// is true, false or mixed (VT_NULL) for a whole block, so a mixed block is
// split in two and searched again, and an all-merged block yields its areas
// one MergeArea at a time. Cost grows with the number of merges, not cells.
func collectMerges(f *excel.SheetFeatures, used *ole.IDispatch) {
	addr, err := address(used)
	if err != nil {
		f.Unsupported = append(f.Unsupported, "mergedCells")
		return
	}
	root, err := excel.ParseRect(addr)
	if err != nil {
		f.Unsupported = append(f.Unsupported, "mergedCells")
		return
	}
	ws, err := getObj(used, "Worksheet")
	if err != nil {
		f.Unsupported = append(f.Unsupported, "mergedCells")
		return
	}
	defer ws.Release()

	seen := map[excel.Rect]bool{}
	probes := 0
	stack := []excel.Rect{root}
	for len(stack) > 0 {
		if probes >= maxMergeProbes || len(f.MergedCells) >= maxItemsPerFeature {
			f.Truncated = append(f.Truncated, fmt.Sprintf("mergedCells (search stopped after %d merges)", len(f.MergedCells)))
			return
		}
		r := stack[len(stack)-1]
		stack = stack[:len(stack)-1]
		probes++
		var merged, known bool
		_ = withRange(ws, r.String(), func(rng *ole.IDispatch) error {
			merged, known, _ = getBool(rng, "MergeCells")
			return nil
		})
		switch {
		case known && !merged:
			continue
		case known && merged:
			area, value := mergeAreaAt(ws, r.Col1, r.Row1)
			if area.IsZero() {
				continue
			}
			if !seen[area] {
				seen[area] = true
				f.MergedCells = append(f.MergedCells, excel.MergedCell{Range: area.String(), Value: value})
			}
			stack = append(stack, subtract(r, area)...)
		case r.Cells() > 1: // an unresolvable single cell is skipped, not split
			stack = append(stack, halves(r)...)
		}
	}
}

func mergeAreaAt(ws *ole.IDispatch, col, row int) (excel.Rect, string) {
	var area excel.Rect
	var value string
	_ = withRange(ws, excel.CellName(col, row), func(cell *ole.IDispatch) error {
		return withObj(cell, "MergeArea", nil, func(m *ole.IDispatch) error {
			addr, err := address(m)
			if err != nil {
				return err
			}
			area, _ = excel.ParseRect(addr)
			// The anchor's value, the same Value text a read would give.
			return withObj(m, "Cells", []any{1, 1}, func(anchor *ole.IDispatch) error {
				v, err := get(anchor, "Value2")
				if err == nil {
					value, _ = cellValue(&v, false, false)
					ole.VariantClear(&v)
				}
				return nil
			})
		})
	})
	return area, value
}

func rect(col1, row1, col2, row2 int) excel.Rect {
	return excel.Rect{Col1: col1, Row1: row1, Col2: col2, Row2: row2}
}

// halves splits r across its longer side.
func halves(r excel.Rect) []excel.Rect {
	if r.Rows() >= r.Cols() {
		mid := r.Row1 + r.Rows()/2 - 1
		return []excel.Rect{rect(r.Col1, r.Row1, r.Col2, mid), rect(r.Col1, mid+1, r.Col2, r.Row2)}
	}
	mid := r.Col1 + r.Cols()/2 - 1
	return []excel.Rect{rect(r.Col1, r.Row1, mid, r.Row2), rect(mid+1, r.Row1, r.Col2, r.Row2)}
}

// subtract returns the parts of r outside area, as up to four rectangles.
func subtract(r, area excel.Rect) []excel.Rect {
	in, ok := r.Intersect(area)
	if !ok {
		return []excel.Rect{r}
	}
	var out []excel.Rect
	if in.Row1 > r.Row1 {
		out = append(out, rect(r.Col1, r.Row1, r.Col2, in.Row1-1))
	}
	if in.Row2 < r.Row2 {
		out = append(out, rect(r.Col1, in.Row2+1, r.Col2, r.Row2))
	}
	if in.Col1 > r.Col1 {
		out = append(out, rect(r.Col1, in.Row1, in.Col1-1, in.Row2))
	}
	if in.Col2 < r.Col2 {
		out = append(out, rect(in.Col2+1, in.Row1, r.Col2, in.Row2))
	}
	return out
}

// parentAddress is the address of an object's anchoring range (a comment's
// Parent, a hyperlink's Range).
func parentAddress(d *ole.IDispatch, prop string) string {
	var addr string
	_ = withObj(d, prop, nil, func(r *ole.IDispatch) error {
		addr, _ = address(r)
		return nil
	})
	return addr
}

func collectComments(f *excel.SheetFeatures, ws *ole.IDispatch) {
	err := withObj(ws, "Comments", nil, func(notes *ole.IDispatch) error {
		capped(f, "comments", count(notes))
		return each(notes, func(i int, n *ole.IDispatch) error {
			if i > maxItemsPerFeature {
				return nil
			}
			c := excel.CellComment{Cell: parentAddress(n, "Parent")}
			c.Author, _ = getString(n, "Author")
			c.Text, _ = getString(n, "Text")
			f.Comments = append(f.Comments, c)
			return nil
		})
	})
	if err != nil {
		f.Unsupported = append(f.Unsupported, "comments")
		return
	}
	// Threaded comments arrived in Excel 365; older versions lack the member.
	_ = withObj(ws, "CommentsThreaded", nil, func(threads *ole.IDispatch) error {
		capped(f, "threaded comments", count(threads))
		return each(threads, func(i int, t *ole.IDispatch) error {
			if i > maxItemsPerFeature {
				return nil
			}
			c := excel.CellComment{Cell: parentAddress(t, "Parent"), Threaded: true}
			c.Text, _ = getString(t, "Text")
			_ = withObj(t, "Author", nil, func(a *ole.IDispatch) error {
				c.Author, _ = getString(a, "Name")
				return nil
			})
			f.Comments = append(f.Comments, c)
			return nil
		})
	})
}

func collectHyperlinks(f *excel.SheetFeatures, ws *ole.IDispatch) {
	err := withObj(ws, "Hyperlinks", nil, func(links *ole.IDispatch) error {
		capped(f, "hyperlinks", count(links))
		return each(links, func(i int, l *ole.IDispatch) error {
			if i > maxItemsPerFeature {
				return nil
			}
			h := excel.Hyperlink{Cell: parentAddress(l, "Range")}
			h.Address, _ = getString(l, "Address")
			h.SubAddress, _ = getString(l, "SubAddress")
			h.DisplayText, _ = getString(l, "TextToDisplay")
			h.ScreenTip, _ = getString(l, "ScreenTip")
			f.Hyperlinks = append(f.Hyperlinks, h)
			return nil
		})
	})
	if err != nil {
		f.Unsupported = append(f.Unsupported, "hyperlinks")
	}
}

const xlCellTypeAllValidation = -4174

// collectValidations jumps to validated cells with SpecialCells; Excel raises
// "No cells were found" when there are none.
func collectValidations(f *excel.SheetFeatures, used *ole.IDispatch) {
	special, err := getObj(used, "SpecialCells", xlCellTypeAllValidation)
	if err != nil {
		return
	}
	defer special.Release()
	_ = withObj(special, "Areas", nil, func(areas *ole.IDispatch) error {
		capped(f, "dataValidations", count(areas))
		return each(areas, func(i int, area *ole.IDispatch) error {
			if i > maxItemsPerFeature {
				return nil
			}
			rule := excel.DataValidationRule{}
			rule.Range, _ = address(area)
			_ = withObj(area, "Validation", nil, func(v *ole.IDispatch) error {
				t, _ := getInt(v, "Type")
				op, _ := getInt(v, "Operator")
				rule.Type, rule.Operator = validationType(t), operatorName(op)
				rule.Formula1, _ = getString(v, "Formula1")
				rule.Formula2, _ = getString(v, "Formula2")
				rule.InputMessage, _ = getString(v, "InputMessage")
				rule.ErrorMessage, _ = getString(v, "ErrorMessage")
				return nil
			})
			f.DataValidations = append(f.DataValidations, rule)
			return nil
		})
	})
}

// collectConditionalFormats reads the rules on the sheet's whole grid: a
// rule applying beyond the used range would be missed by asking the used
// range only.
func collectConditionalFormats(f *excel.SheetFeatures, ws *ole.IDispatch) {
	err := withObj(ws, "Cells", nil, func(all *ole.IDispatch) error {
		return withObj(all, "FormatConditions", nil, func(list *ole.IDispatch) error {
			capped(f, "conditionalFormats", count(list))
			return each(list, func(i int, fc *ole.IDispatch) error {
				if i > maxItemsPerFeature {
					return nil
				}
				t, _ := getInt(fc, "Type")
				rule := excel.ConditionalFormatRule{Range: parentAddress(fc, "AppliesTo"), Type: conditionType(t)}
				if op, err := getInt(fc, "Operator"); err == nil {
					rule.Operator = operatorName(op)
				}
				rule.Formula, _ = getString(fc, "Formula1")
				f.ConditionalFormats = append(f.ConditionalFormats, rule)
				return nil
			})
		})
	})
	if err != nil {
		f.Unsupported = append(f.Unsupported, "conditionalFormats")
	}
}

const (
	msoLinkedPicture = 11
	msoPicture       = 13
)

func collectPictures(f *excel.SheetFeatures, ws *ole.IDispatch) {
	err := withObj(ws, "Shapes", nil, func(shapes *ole.IDispatch) error {
		return each(shapes, func(_ int, s *ole.IDispatch) error {
			if t, _ := getInt(s, "Type"); t != msoPicture && t != msoLinkedPicture {
				return nil
			}
			if len(f.Pictures) == maxItemsPerFeature {
				f.Truncated = append(f.Truncated, fmt.Sprintf("pictures (first %d returned)", maxItemsPerFeature))
				return errStop
			}
			p := excel.PictureInfo{AnchorCell: parentAddress(s, "TopLeftCell")}
			p.Name, _ = getString(s, "Name")
			p.AltText, _ = getString(s, "AlternativeText")
			f.Pictures = append(f.Pictures, p)
			return nil
		})
	})
	if err != nil && !errors.Is(err, errStop) {
		f.Unsupported = append(f.Unsupported, "pictures")
	}
}

var errStop = errors.New("stop")

// collectFreezePanes reads the panes, which belong to a window rather than
// the sheet. They can be read without disturbing anyone when the sheet is
// already the active one, or in a private Excel nobody sees; otherwise the
// user's view would have to change, so it is reported as unsupported.
func (sh *Sheet) collectFreezePanes(f *excel.SheetFeatures, ws *ole.IDispatch) {
	err := withObj(sh.s.wb, "Windows", []any{1}, func(win *ole.IDispatch) error {
		active := ""
		_ = withObj(sh.s.wb, "ActiveSheet", nil, func(a *ole.IDispatch) error {
			active, _ = getString(a, "Name")
			return nil
		})
		if active != sh.name {
			if !sh.s.owned {
				return errStop
			}
			if err := call(ws, "Activate"); err != nil {
				return err
			}
		}
		frozen, _, _ := getBool(win, "FreezePanes")
		if !frozen {
			return nil
		}
		rows, _ := getInt(win, "SplitRow")
		cols, _ := getInt(win, "SplitColumn")
		f.FreezePanes = &excel.FreezePanes{FrozenRows: rows, FrozenCols: cols, TopLeftCell: excel.CellName(cols+1, rows+1)}
		return nil
	})
	if err != nil {
		f.Unsupported = append(f.Unsupported, "freezePanes")
	}
}

func collectProtection(f *excel.SheetFeatures, ws *ole.IDispatch) {
	protected, known, err := getBool(ws, "ProtectContents")
	if err != nil || !known {
		f.Unsupported = append(f.Unsupported, "protection")
		return
	}
	f.Protection.Protected = protected
	if protected {
		// The object model cannot say whether a password is set.
		f.Unsupported = append(f.Unsupported, "protection.password")
	}
}

// Names follow the OOXML vocabulary (ST_DataValidationType, ST_CfType,
// ST_ConditionalFormattingOperator) so callers see one set of terms.

func validationType(t int) string {
	names := [...]string{"none", "whole", "decimal", "list", "date", "time", "textLength", "custom"}
	if t >= 0 && t < len(names) {
		return names[t]
	}
	return fmt.Sprintf("type %d", t)
}

func operatorName(op int) string {
	names := [...]string{"", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"}
	if op > 0 && op < len(names) {
		return names[op]
	}
	return ""
}

func conditionType(t int) string {
	switch t {
	case 1:
		return "cellIs"
	case 2:
		return "expression"
	case 3:
		return "colorScale"
	case 4:
		return "dataBar"
	case 5:
		return "top10"
	case 6:
		return "iconSet"
	case 8:
		return "uniqueValues"
	case 9:
		return "containsText"
	case 10:
		return "containsBlanks"
	case 11:
		return "timePeriod"
	case 12:
		return "aboveAverage"
	case 13:
		return "notContainsBlanks"
	case 16:
		return "containsErrors"
	case 17:
		return "notContainsErrors"
	}
	return fmt.Sprintf("type %d", t)
}
