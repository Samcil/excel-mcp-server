//go:build windows

package excelcom

import (
	"context"
	"errors"
	"fmt"
	"strings"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
	"office-mcp/internal/store"
)

// Workbook is a workbook open in Excel. Not safe for concurrent use.
type Workbook struct{ s *session }

var (
	_ excel.Workbook       = (*Workbook)(nil)
	_ excel.MetadataReader = (*Workbook)(nil)
	_ excel.VBAReader      = (*Workbook)(nil)
	_ excel.ChartReader    = (*Workbook)(nil)
	_ excel.WorkbookEditor = (*Workbook)(nil)
)

func newWorkbook(s *session) *Workbook { return &Workbook{s: s} }

func (w *Workbook) Path() string    { return w.s.path }
func (w *Workbook) Backend() string { return "excel" }

// Excel's XlSheetVisibility values.
const (
	xlSheetVisible    = -1
	xlSheetHidden     = 0
	xlSheetVeryHidden = 2
)

func (w *Workbook) Sheets(ctx context.Context) ([]excel.SheetInfo, error) {
	var out []excel.SheetInfo
	err := w.s.do(ctx, func() error {
		charts, err := w.chartSheetNames()
		if err != nil {
			return err
		}
		return withObj(w.s.wb, "Sheets", nil, func(sheets *ole.IDispatch) error {
			return each(sheets, func(i int, sh *ole.IDispatch) error {
				info, err := sheetInfo(sh, i, charts)
				out = append(out, info)
				return err
			})
		})
	})
	return out, err
}

func (w *Workbook) chartSheetNames() (map[string]bool, error) {
	names := map[string]bool{}
	err := withObj(w.s.wb, "Charts", nil, func(charts *ole.IDispatch) error {
		return each(charts, func(_ int, ch *ole.IDispatch) error {
			name, err := getString(ch, "Name")
			names[name] = true
			return err
		})
	})
	return names, err
}

func sheetInfo(sh *ole.IDispatch, index int, chartSheets map[string]bool) (excel.SheetInfo, error) {
	name, err := getString(sh, "Name")
	if err != nil {
		return excel.SheetInfo{}, err
	}
	info := excel.SheetInfo{Index: index, Name: name, IsChart: chartSheets[name]}
	switch vis, _ := getInt(sh, "Visible"); vis {
	case xlSheetHidden:
		info.Visibility = excel.Hidden
	case xlSheetVeryHidden:
		info.Visibility = excel.VeryHidden
	}
	if info.IsChart {
		return info, nil
	}
	if info.UsedRange, err = usedRange(sh); err != nil {
		return info, err
	}
	info.Tables = tables(sh)
	info.PivotTables = pivotTables(sh)
	return info, nil
}

// tables lists a sheet's Excel Tables. Failures leave the list short rather
// than failing the whole sheet listing.
func tables(sh *ole.IDispatch) []excel.Table {
	var out []excel.Table
	_ = withObj(sh, "ListObjects", nil, func(list *ole.IDispatch) error {
		return each(list, func(_ int, lo *ole.IDispatch) error {
			t := excel.Table{}
			t.Name, _ = getString(lo, "Name")
			_ = withObj(lo, "Range", nil, func(r *ole.IDispatch) error {
				t.Range, _ = address(r)
				return nil
			})
			_ = withObj(lo, "HeaderRowRange", nil, func(h *ole.IDispatch) error {
				v, err := get(h, "Value2")
				if err == nil {
					t.Columns, _ = readStrings(v)
				}
				return nil
			})
			out = append(out, t)
			return nil
		})
	})
	return out
}

func pivotTables(sh *ole.IDispatch) []excel.PivotTable {
	var out []excel.PivotTable
	_ = withObj(sh, "PivotTables", nil, func(list *ole.IDispatch) error {
		return each(list, func(_ int, pt *ole.IDispatch) error {
			p := excel.PivotTable{}
			p.Name, _ = getString(pt, "Name")
			_ = withObj(pt, "TableRange1", nil, func(r *ole.IDispatch) error {
				p.Range, _ = address(r)
				return nil
			})
			if src, err := getString(pt, "SourceData"); err == nil {
				p.SourceRange = a1Reference(pt, src)
			}
			p.RowFields = fieldNames(pt, "RowFields")
			p.ColumnFields = fieldNames(pt, "ColumnFields")
			p.FilterFields = fieldNames(pt, "PageFields")
			p.DataFields = fieldNames(pt, "DataFields")
			out = append(out, p)
			return nil
		})
	})
	return out
}

const (
	xlA1       = 1
	xlR1C1     = -4150
	xlRelative = 4
)

// a1Reference converts the R1C1 reference Excel's object model returns for a
// pivot source ("Data!R1C1:R10C4") to A1 ("Data!A1:D10"), as the file stores
// it. Text that is not a reference (an external source) is returned as is.
func a1Reference(obj *ole.IDispatch, r1c1 string) string {
	var out string
	err := withObj(obj, "Application", nil, func(app *ole.IDispatch) error {
		v, err := getString(app, "ConvertFormula", "="+r1c1, xlR1C1, xlA1, xlRelative)
		out = strings.TrimPrefix(v, "=")
		return err
	})
	if err != nil || out == "" {
		return r1c1
	}
	// ConvertFormula qualifies the reference with this workbook's name
	// ("[Book.xlsx]Data!A1:D10"); the file does not. A source in another
	// workbook keeps its qualifier.
	var book string
	_ = withObj(obj, "Parent", nil, func(sheet *ole.IDispatch) error {
		return withObj(sheet, "Parent", nil, func(wb *ole.IDispatch) error {
			book, _ = getString(wb, "Name")
			return nil
		})
	})
	if book != "" {
		out = strings.Replace(out, "["+book+"]", "", 1)
	}
	return out
}

func fieldNames(pt *ole.IDispatch, collection string) []string {
	var out []string
	_ = withObj(pt, collection, nil, func(fields *ole.IDispatch) error {
		return each(fields, func(_ int, f *ole.IDispatch) error {
			if name, err := getString(f, "Name"); err == nil {
				out = append(out, name)
			}
			return nil
		})
	})
	return out
}

func (w *Workbook) Sheet(ctx context.Context, name string) (excel.Sheet, error) {
	err := w.s.do(ctx, func() error {
		ws, err := w.s.worksheet(name)
		if err != nil {
			return err
		}
		ws.Release()
		return nil
	})
	if err != nil {
		return nil, err
	}
	return &Sheet{s: w.s, name: name}, nil
}

// worksheet returns the named worksheet; the caller must Release it.
func (s *session) worksheet(name string) (*ole.IDispatch, error) {
	ws, err := item(s.wb, "Worksheets", name)
	if err == nil {
		return ws, nil
	}
	if ch, chErr := item(s.wb, "Charts", name); chErr == nil {
		ch.Release()
		return nil, fmt.Errorf("%q is a chart sheet and has no cells", name)
	}
	return nil, fmt.Errorf("sheet %q: %w", name, excel.ErrNotFound)
}

// builtinNames maps the names Excel's object model shows for its reserved
// names to the _xlnm. form stored in the file, so both backends agree.
var builtinNames = map[string]string{
	"Print_Area": "_xlnm.Print_Area", "Print_Titles": "_xlnm.Print_Titles",
	"_FilterDatabase": "_xlnm._FilterDatabase", "Criteria": "_xlnm.Criteria",
	"Extract": "_xlnm.Extract", "Consolidate_Area": "_xlnm.Consolidate_Area",
	"Database": "_xlnm.Database", "Sheet_Title": "_xlnm.Sheet_Title",
}

func (w *Workbook) Names(ctx context.Context) ([]excel.DefinedName, error) {
	var out []excel.DefinedName
	err := w.s.do(ctx, func() error {
		return withObj(w.s.wb, "Names", nil, func(names *ole.IDispatch) error {
			return each(names, func(_ int, n *ole.IDispatch) error {
				dn, err := definedName(n)
				if err == nil {
					out = append(out, dn)
				}
				return err
			})
		})
	})
	return out, err
}

func definedName(n *ole.IDispatch) (excel.DefinedName, error) {
	full, err := getString(n, "Name")
	if err != nil {
		return excel.DefinedName{}, err
	}
	scope, name := splitScopedName(full)
	if b, ok := builtinNames[name]; ok {
		name = b
	}
	refersTo, _ := getString(n, "RefersTo")
	comment, _ := getString(n, "Comment")
	visible, known, _ := getBool(n, "Visible")
	return excel.DefinedName{
		Name:     name,
		RefersTo: strings.TrimPrefix(refersTo, "="),
		Scope:    scope,
		Comment:  comment,
		Hidden:   known && !visible,
	}, nil
}

// splitScopedName splits Excel's "Sheet1!rate" or "'My Sheet'!rate" into
// scope and name; a workbook-scoped name has no "!".
func splitScopedName(full string) (scope, name string) {
	i := strings.LastIndex(full, "!")
	if i < 0 {
		return "", full
	}
	scope = full[:i]
	if len(scope) >= 2 && scope[0] == '\'' && scope[len(scope)-1] == '\'' {
		scope = strings.ReplaceAll(scope[1:len(scope)-1], "''", "'")
	}
	return scope, full[i+1:]
}

// --- Metadata ---------------------------------------------------------------

const xlExcelLinks = 1

func (w *Workbook) Metadata(ctx context.Context) (*excel.WorkbookMetadata, error) {
	m := &excel.WorkbookMetadata{}
	err := w.s.do(ctx, func() error {
		structure, sKnown, _ := getBool(w.s.wb, "ProtectStructure")
		windows, wKnown, _ := getBool(w.s.wb, "ProtectWindows")
		if !sKnown && !wKnown {
			m.Unsupported = append(m.Unsupported, "protection")
		}
		m.Protection = excel.WorkbookProtection{StructureLocked: structure, WindowsLocked: windows}
		if structure || windows {
			// The object model cannot say whether that protection has a
			// password (HasPassword is the file-open password, not this).
			m.Unsupported = append(m.Unsupported, "protection.password")
		}

		if v, err := get(w.s.wb, "LinkSources", xlExcelLinks); err != nil {
			m.Unsupported = append(m.Unsupported, "externalLinks")
		} else if targets, err := readStrings(v); err == nil {
			for i, t := range targets {
				m.ExternalLinks = append(m.ExternalLinks, excel.ExternalLink{Index: i + 1, Target: t})
			}
		}
		if err := withObj(w.s.wb, "SlicerCaches", nil, func(caches *ole.IDispatch) error {
			m.Slicers = slicers(caches)
			return nil
		}); err != nil {
			m.Unsupported = append(m.Unsupported, "slicers")
		}
		return nil
	})
	return m, err
}

func slicers(caches *ole.IDispatch) []excel.SlicerInfo {
	var out []excel.SlicerInfo
	_ = each(caches, func(_ int, cache *ole.IDispatch) error {
		source, _ := getString(cache, "SourceName")
		return withObj(cache, "Slicers", nil, func(list *ole.IDispatch) error {
			return each(list, func(_ int, sl *ole.IDispatch) error {
				info := excel.SlicerInfo{SourceName: source}
				info.Name, _ = getString(sl, "Name")
				info.Caption, _ = getString(sl, "Caption")
				_ = withObj(sl, "Parent", nil, func(p *ole.IDispatch) error {
					info.Sheet, _ = getString(p, "Name")
					return nil
				})
				out = append(out, info)
				return nil
			})
		})
	})
	return out
}

// --- Editing ---------------------------------------------------------------

func (w *Workbook) AddSheet(ctx context.Context, name, before string) error {
	return w.s.do(ctx, func() error {
		if ws, err := w.s.worksheet(name); err == nil {
			ws.Release()
			return fmt.Errorf("a sheet named %q already exists", name)
		}
		anchor, after, err := w.s.addAnchor(before)
		if err != nil {
			return err
		}
		defer anchor.Release()
		args := []any{anchor} // Add(Before)
		if after {
			args = []any{missing, anchor} // Add(, After)
		}
		return withObj(w.s.wb, "Worksheets", nil, func(sheets *ole.IDispatch) error {
			added, err := getObj(sheets, "Add", args...)
			if err != nil {
				return err
			}
			defer added.Release()
			if err := put(added, "Name", name); err != nil {
				_ = call(added, "Delete")
				return err
			}
			return nil
		})
	})
}

// addAnchor returns the sheet a new sheet goes before, or, when before is
// empty, the last sheet, which it goes after.
func (s *session) addAnchor(before string) (anchor *ole.IDispatch, after bool, err error) {
	if before != "" {
		anchor, err = s.worksheet(before)
		return anchor, false, err
	}
	err = withObj(s.wb, "Sheets", nil, func(sheets *ole.IDispatch) error {
		anchor, err = getObj(sheets, "Item", count(sheets))
		return err
	})
	return anchor, true, err
}

// item returns collection(key) of d; the caller must Release it.
func item(d *ole.IDispatch, collection string, key any) (*ole.IDispatch, error) {
	var out *ole.IDispatch
	err := withObj(d, collection, nil, func(c *ole.IDispatch) error {
		var err error
		out, err = getObj(c, "Item", key)
		return err
	})
	return out, err
}

func (w *Workbook) CopySheet(ctx context.Context, src, dst string) error {
	return w.s.do(ctx, func() error {
		if ws, err := w.s.worksheet(dst); err == nil {
			ws.Release()
			return fmt.Errorf("a sheet named %q already exists", dst)
		}
		ws, err := w.s.worksheet(src)
		if err != nil {
			return err
		}
		defer ws.Release()
		return w.s.quietly(func() error {
			// Copy(Before, After): the copy lands straight after its source.
			if err := call(ws, "Copy", missing, ws); err != nil {
				return err
			}
			idx, err := getInt(ws, "Index")
			if err != nil {
				return err
			}
			copied, err := item(w.s.wb, "Sheets", idx+1)
			if err != nil {
				return err
			}
			defer copied.Release()
			if err := put(copied, "Name", dst); err != nil {
				_ = call(copied, "Delete") // leave no "Sheet (2)" behind
				return err
			}
			return nil
		})
	})
}

func (w *Workbook) RenameSheet(ctx context.Context, from, to string) error {
	return w.s.do(ctx, func() error {
		ws, err := w.s.worksheet(from)
		if err != nil {
			return err
		}
		defer ws.Release()
		return put(ws, "Name", to)
	})
}

func (w *Workbook) MoveSheet(ctx context.Context, name string, position int) error {
	return w.s.do(ctx, func() error {
		ws, err := w.s.worksheet(name)
		if err != nil {
			return err
		}
		defer ws.Release()
		return withObj(w.s.wb, "Sheets", nil, func(sheets *ole.IDispatch) error {
			n := count(sheets)
			if position < 1 || position > n {
				return fmt.Errorf("position %d is outside 1..%d", position, n)
			}
			cur, err := getInt(ws, "Index")
			if err != nil || cur == position {
				return err
			}
			target, err := getObj(sheets, "Item", position)
			if err != nil {
				return err
			}
			defer target.Release()
			if position < cur {
				return call(ws, "Move", target) // Move(Before)
			}
			return call(ws, "Move", missing, target) // Move(, After)
		})
	})
}

func (w *Workbook) SetVisibility(ctx context.Context, name string, v excel.Visibility) error {
	value := map[excel.Visibility]int{excel.Visible: xlSheetVisible, excel.Hidden: xlSheetHidden, excel.VeryHidden: xlSheetVeryHidden}[v]
	return w.s.do(ctx, func() error {
		ws, err := w.s.worksheet(name)
		if err != nil {
			return err
		}
		defer ws.Release()
		return put(ws, "Visible", value)
	})
}

func (w *Workbook) DeleteSheet(ctx context.Context, name string) error {
	return w.s.do(ctx, func() error {
		ws, err := w.s.worksheet(name)
		if err != nil {
			return err
		}
		defer ws.Release()
		n := 0
		_ = withObj(w.s.wb, "Sheets", nil, func(s *ole.IDispatch) error { n = count(s); return nil })
		if n <= 1 {
			return errors.New("cannot delete the only sheet in a workbook")
		}
		return w.s.quietly(func() error {
			ok, known, err := getBool(ws, "Delete")
			if err == nil && known && !ok {
				return fmt.Errorf("Excel declined to delete sheet %q", name)
			}
			return err
		})
	})
}

// quietly runs fn with Excel's confirmation dialogs off. A private Excel
// always runs that way; in the user's Excel a dialog (such as "delete this
// sheet?") would block the call until someone answered it.
func (s *session) quietly(fn func() error) error {
	if s.owned {
		return fn()
	}
	was, known, _ := getBool(s.app, "DisplayAlerts")
	if err := put(s.app, "DisplayAlerts", false); err != nil {
		return err
	}
	if known {
		defer put(s.app, "DisplayAlerts", was)
	}
	return fn()
}

// findName returns the defined name in scope ("" for the workbook), or nil.
func (s *session) findName(name, scope string) (*ole.IDispatch, error) {
	if scope != "" {
		ws, err := s.worksheet(scope)
		if err != nil {
			return nil, err
		}
		defer ws.Release()
		if !hasLocalName(ws, name) {
			return nil, nil
		}
		return item(ws, "Names", name)
	}
	n, err := item(s.wb, "Names", name)
	if err != nil {
		return nil, nil
	}
	if full, _ := getString(n, "Name"); !strings.Contains(full, "!") {
		return n, nil
	}
	n.Release()
	// Names(x) returns the active sheet's local x when there is one, even if
	// a workbook-level x exists too, so look for that one by hand.
	var found *ole.IDispatch
	err = withObj(s.wb, "Names", nil, func(names *ole.IDispatch) error {
		return each(names, func(_ int, candidate *ole.IDispatch) error {
			if full, _ := getString(candidate, "Name"); found == nil && strings.EqualFold(full, name) {
				candidate.AddRef()
				found = candidate
			}
			return nil
		})
	})
	return found, err
}

func (w *Workbook) SetName(ctx context.Context, n excel.DefinedName, replace bool) error {
	refersTo := n.RefersTo
	if !strings.HasPrefix(refersTo, "=") {
		refersTo = "=" + refersTo
	}
	return w.s.do(ctx, func() error {
		existing, err := w.s.findName(n.Name, n.Scope)
		if err != nil {
			return err
		}
		if existing != nil {
			defer existing.Release()
			if !replace {
				return fmt.Errorf("defined name %q already exists in %s; set replace to repoint it", n.Name, scopeLabel(n.Scope))
			}
			// Repointing in place keeps every formula that uses the name.
			return w.s.unshadowed(n.Name, n.Scope, func() error {
				if err := put(existing, "RefersTo", refersTo); err != nil {
					return err
				}
				return put(existing, "Comment", n.Comment)
			})
		}
		owner := w.s.wb
		if n.Scope != "" {
			ws, err := w.s.worksheet(n.Scope)
			if err != nil {
				return err
			}
			defer ws.Release()
			owner = ws
		}
		return withObj(owner, "Names", nil, func(names *ole.IDispatch) error {
			added, err := getObj(names, "Add", n.Name, refersTo)
			if err != nil {
				return err
			}
			defer added.Release()
			if n.Comment != "" {
				return put(added, "Comment", n.Comment)
			}
			return nil
		})
	})
}

func (w *Workbook) DeleteName(ctx context.Context, name, scope string) error {
	return w.s.do(ctx, func() error {
		n, err := w.s.findName(name, scope)
		if err != nil {
			return err
		}
		if n == nil {
			return fmt.Errorf("defined name %q in %s: %w", name, scopeLabel(scope), excel.ErrNotFound)
		}
		defer n.Release()
		return w.s.unshadowed(name, scope, func() error { return call(n, "Delete") })
	})
}

// unshadowed runs fn, which changes the workbook-level name called name,
// with a sheet active that has no local name of that text. Excel re-resolves
// a Name object's Delete and RefersTo by its text, and the active sheet's
// local name wins: deleting the workbook-level "x" while a sheet owning a
// local "x" is active deletes that sheet's "x" instead. The user's active
// sheet is restored afterwards.
func (s *session) unshadowed(name, scope string, fn func() error) error {
	if scope != "" {
		return fn()
	}
	active, err := getObj(s.wb, "ActiveSheet")
	if err != nil || !hasLocalName(active, name) {
		if active != nil {
			active.Release()
		}
		return fn()
	}
	defer active.Release()
	var other *ole.IDispatch
	_ = withObj(s.wb, "Sheets", nil, func(sheets *ole.IDispatch) error {
		return each(sheets, func(_ int, sh *ole.IDispatch) error {
			if vis, _ := getInt(sh, "Visible"); other == nil && vis == xlSheetVisible && !hasLocalName(sh, name) {
				sh.AddRef()
				other = sh
			}
			return nil
		})
	})
	if other == nil {
		return fmt.Errorf("every visible sheet has its own %q, which hides the workbook-level one from Excel; rename one of them first", name)
	}
	defer other.Release()
	if err := call(other, "Activate"); err != nil {
		return err
	}
	defer call(active, "Activate")
	return fn()
}

// hasLocalName reports whether sheet has a sheet-level name called name.
// Sheet.Names(x) can fall back to the workbook-level x, hence the "!" test.
func hasLocalName(sheet *ole.IDispatch, name string) bool {
	n, err := item(sheet, "Names", name)
	if err != nil {
		return false
	}
	defer n.Release()
	full, _ := getString(n, "Name")
	return strings.Contains(full, "!")
}

func scopeLabel(scope string) string {
	if scope == "" {
		return "workbook scope"
	}
	return "sheet " + scope
}

// Save saves the workbook in place. A workbook opened read-only (ReadOnly or
// Recalculate) cannot be saved.
func (w *Workbook) Save(ctx context.Context) error {
	if w.s.mode != store.Writable {
		return fmt.Errorf("%s was opened read-only and cannot be saved", w.s.path)
	}
	return w.s.do(ctx, func() error { return call(w.s.wb, "Save") })
}
