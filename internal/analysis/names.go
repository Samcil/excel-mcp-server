package analysis

import (
	"fmt"
	"slices"
	"strconv"
	"strings"

	"office-mcp/internal/excel"
)

// NameStatus is a defined name's health. Exactly one applies to each name.
type NameStatus string

const (
	NameOK           NameStatus = "OK"
	NameBroken       NameStatus = "BROKEN"        // #REF!, an error value or empty
	NameMissingSheet NameStatus = "MISSING_SHEET" // names a sheet this workbook lacks
	NameExternal     NameStatus = "EXTERNAL"      // points into another workbook
	NameConstant     NameStatus = "CONSTANT"      // a literal, not a range
	NameNoData       NameStatus = "NO_DATA"       // resolves, but every cell is empty
	NameFormula      NameStatus = "FORMULA"       // a named formula (e.g. a dynamic OFFSET range)
)

// NameStatuses lists the statuses most urgent first.
var NameStatuses = []NameStatus{NameBroken, NameMissingSheet, NameNoData, NameExternal, NameFormula, NameConstant, NameOK}

// Area is a rectangle on a named sheet.
type Area struct {
	Sheet string
	Rect  excel.Rect
}

func (a Area) String() string { return excel.QuoteSheet(a.Sheet) + "!" + a.Rect.String() }

// Name is a defined name with its health and what it resolves to.
type Name struct {
	excel.DefinedName
	// Builtin names (_xlnm.Print_Area, _xlnm._FilterDatabase) are Excel's own.
	Builtin bool
	Status  NameStatus
	Detail  string
	// Areas are the cells the name refers to: its range, or every range a
	// named formula reads.
	Areas []Area
	// Checked is false when the name's cells lay outside the rows read, so a
	// NO_DATA verdict could not be reached either way.
	Checked bool
	// Uses is how many formula cells read refer to the name directly.
	Uses int

	uses []NameRef // names the definition itself uses
}

// cellSource answers the questions name classification needs about sheets.
type cellSource interface {
	sheetInfo(name string) (excel.SheetInfo, bool)
	scanned(name string) *Sheet
	sheetsIn(ref string) []string
}

// classifyName is the one place a defined name's health is decided.
func classifyName(dn excel.DefinedName, src cellSource) *Name {
	n := &Name{DefinedName: dn, Builtin: strings.HasPrefix(dn.Name, "_xlnm."), Checked: true}
	text := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(dn.RefersTo), "="))
	set := func(s NameStatus, format string, a ...any) *Name {
		n.Status, n.Detail = s, fmt.Sprintf(format, a...)
		return n
	}
	if text == "" {
		return set(NameBroken, "the definition is empty")
	}
	p := ParseFormula("="+text, 1, 1)
	n.uses = p.Names
	switch {
	case p.RefError:
		return set(NameBroken, "the definition contains #REF!: the cells it pointed at were deleted")
	case excel.IsErrorValue(text):
		return set(NameBroken, "the definition is the error value %s", text)
	case len(p.Books) > 0:
		return set(NameExternal, "points into external workbook [%s], which is not read here", strings.Join(p.Books, ", "))
	case len(p.Refs) == 0 && len(p.Names) == 0 && len(p.Functions) == 0:
		return set(NameConstant, "bound to the literal %s rather than a range", text)
	}
	for _, r := range p.Refs {
		if r.Sheet == "" {
			continue
		}
		sheets := src.sheetsIn(r.Sheet)
		if _, ok := src.sheetInfo(sheets[0]); !ok {
			return set(NameMissingSheet, "sheet %q is not in this workbook", r.Sheet)
		}
		if rect, ok := r.At(1, 1); ok {
			for _, sh := range sheets {
				n.Areas = append(n.Areas, Area{Sheet: sh, Rect: rect})
			}
		}
	}
	if len(n.Areas) > 0 && isPlainRef(text) {
		// A 3-D range has data when any of its sheets does.
		for _, a := range n.Areas {
			probe := classifyRange(&Name{Checked: true}, src, a.Sheet, a.Rect)
			if probe.Status == NameOK || n.Status == "" {
				n.Status, n.Detail, n.Checked = probe.Status, probe.Detail, probe.Checked
			}
			if probe.Status == NameOK && probe.Checked {
				break
			}
		}
		return n
	}
	return set(NameFormula, "a named formula, not a fixed range; it reads %s", areasString(n.Areas))
}

func classifyRange(n *Name, src cellSource, sheet string, rect excel.Rect) *Name {
	info, _ := src.sheetInfo(sheet)
	if _, inside := rect.Intersect(info.UsedRange); !inside {
		n.Status = NameNoData
		n.Detail = fmt.Sprintf("%s lies outside the sheet's used range (%s): the name may be left over from data that moved, or anchor a button or shape", rect, info.UsedRange)
		return n
	}
	s := src.scanned(sheet)
	if s == nil || !s.Covers(rect) {
		n.Status, n.Checked = NameOK, false
		n.Detail = "resolves; its cells were not read in this pass, so emptiness was not checked"
		return n
	}
	f, c := s.CountIn(rect)
	if f+c == 0 {
		n.Status, n.Detail = NameNoData, "every cell in the range is empty"
		return n
	}
	n.Status = NameOK
	return n
}

// isPlainRef reports whether a definition is nothing but one sheet-qualified
// range, as opposed to a formula that happens to contain one.
func isPlainRef(text string) bool {
	tail := text[strings.LastIndexByte(text, '!')+1:]
	for i := 0; i < len(tail); i++ {
		if c := tail[i]; !(isAlpha(c) || isDigit(c) || c == '$' || c == ':') {
			return false
		}
	}
	return tail != ""
}

func canonicalSheet(src cellSource, name string) string {
	if info, ok := src.sheetInfo(name); ok {
		return info.Name
	}
	return name
}

func areasString(areas []Area) string {
	if len(areas) == 0 {
		return "no cell ranges"
	}
	parts := make([]string, len(areas))
	for i, a := range areas {
		parts[i] = a.String()
	}
	return strings.Join(parts, ", ")
}

// Names is the workbook's defined names, looked up as Excel does.
type Names struct {
	List  []*Name
	byKey map[string][]*Name // lower-case name
}

func newNames(list []*Name) *Names {
	ns := &Names{List: list, byKey: map[string][]*Name{}}
	for _, n := range list {
		k := strings.ToLower(n.Name)
		ns.byKey[k] = append(ns.byKey[k], n)
	}
	return ns
}

// Lookup resolves name as used in a formula on sheet: a name scoped to that
// sheet wins over a workbook-scoped one. qualifier is an explicit sheet
// prefix (Sheet1!name), which selects that sheet's scope.
func (ns *Names) Lookup(name, sheet, qualifier string) *Name {
	cands := ns.byKey[strings.ToLower(name)]
	scope := sheet
	if qualifier != "" {
		scope = qualifier
	}
	var global *Name
	for _, n := range cands {
		if strings.EqualFold(n.Scope, scope) && n.Scope != "" {
			return n
		}
		if n.Scope == "" {
			global = n
		}
	}
	return global
}

// Counts tallies names by status.
func (ns *Names) Counts() map[NameStatus]int {
	out := map[NameStatus]int{}
	for _, n := range ns.List {
		out[n.Status]++
	}
	return out
}

// CountsString renders Counts most urgent first: "BROKEN 1 · OK 30".
func (ns *Names) CountsString() string {
	counts := ns.Counts()
	var parts []string
	for _, s := range NameStatuses {
		if counts[s] > 0 {
			parts = append(parts, string(s)+" "+strconv.Itoa(counts[s]))
		}
	}
	return strings.Join(parts, " · ")
}

// Sorted returns the names most urgent first, then by name.
func (ns *Names) Sorted() []*Name {
	out := slices.Clone(ns.List)
	rank := func(s NameStatus) int { return slices.Index(NameStatuses, s) }
	slices.SortStableFunc(out, func(a, b *Name) int {
		if ra, rb := rank(a.Status), rank(b.Status); ra != rb {
			return ra - rb
		}
		return strings.Compare(strings.ToLower(a.Name), strings.ToLower(b.Name))
	})
	return out
}

func itoa(n int) string { return strconv.Itoa(n) }
