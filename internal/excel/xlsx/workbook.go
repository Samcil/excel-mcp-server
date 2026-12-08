// Package xlsx is the pure-Go Excel backend for .xlsx and .xlsm files. It
// needs no Excel and runs on any OS.
//
// Reads come straight from the OOXML package (internal/ooxml), which streams a
// sheet once and never decompresses parts it does not need. excelize is opened
// lazily, on the same bytes, only for what the package reader cannot do:
// number-format rendering, styles and every kind of edit. Once a workbook has
// been edited in memory the package on disk is stale, so reads switch to
// excelize until it is saved.
package xlsx

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"sync"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
)

// Workbook is an .xlsx or .xlsm file. Not safe for concurrent use.
type Workbook struct {
	pkg *ooxml.Package

	fileOnce sync.Once
	file     *excelize.File
	fileErr  error

	// stale is set by the first edit and never cleared: from then on pkg no
	// longer describes this workbook, even after Save, so reads use excelize.
	stale   bool
	unsaved bool

	// snap describes the in-memory workbook as of its last snapshot (pkg
	// until the first refresh), for finding shared-formula groups. touched
	// names the sheets edited since; moved records an edit that can shift
	// cells or rename sheets anywhere. Either makes snap untrustworthy for
	// the sheets concerned.
	snap    *ooxml.Package
	touched map[string]bool
	moved   bool

	// renames are replayed over the saved package, for the references
	// excelize cannot reach (see renamePart).
	renames []sheetRename
	// formulasWritten asks Excel to recalculate on opening: formulas this
	// backend writes carry no value, or a stale one.
	formulasWritten bool
	// cacheValues injects pure-Go evaluated <v> caches into the saved zip when
	// requested (e.g. by excel_polish or excel_feature op=recalc).
	cacheValues bool
	// recalc evaluates formulas in pure Go via excelize's formula engine.
	recalc bool

	memoMu sync.Mutex
	memo   map[string]*memoEntry
}

type memoEntry struct {
	done  chan struct{}
	value any
	err   error
}

var (
	_ excel.Workbook         = (*Workbook)(nil)
	_ excel.MetadataReader   = (*Workbook)(nil)
	_ excel.VBAReader        = (*Workbook)(nil)
	_ excel.ChartReader      = (*Workbook)(nil)
	_ excel.WorkbookEditor   = (*Workbook)(nil)
	_ excel.Memoizer         = (*Workbook)(nil)
	_ excel.ConcurrentReader = (*Workbook)(nil)
)

// Open reads path once and indexes it. excelize is not touched until needed.
func Open(path string) (*Workbook, error) {
	pkg, err := ooxml.Open(path)
	if err != nil {
		return nil, err
	}
	return &Workbook{pkg: pkg}, nil
}

// OpenRecalc opens path for read-only evaluation using excelize's pure-Go
// formula engine when Microsoft Excel is unavailable.
func OpenRecalc(path string) (*Workbook, error) {
	wb, err := Open(path)
	if err != nil {
		return nil, err
	}
	wb.recalc = true
	return wb, nil
}

// FromPackage wraps an already-read package.
func FromPackage(pkg *ooxml.Package) *Workbook { return &Workbook{pkg: pkg} }

func (w *Workbook) Path() string { return w.pkg.Path() }
func (w *Workbook) Backend() string {
	if w.recalc {
		return "xlsx (recalc)"
	}
	return "xlsx"
}

// Size is the size of the file the workbook was read from.
func (w *Workbook) Size() int { return w.pkg.Size() }

// Close releases excelize's temporary files, if it was opened.
func (w *Workbook) Close() error {
	if w.file != nil {
		return w.file.Close()
	}
	return nil
}

// excelize opens the workbook in excelize on first use, from the bytes
// already in memory.
func (w *Workbook) excelize() (*excelize.File, error) {
	w.fileOnce.Do(func() {
		w.file, w.fileErr = excelize.OpenReader(bytes.NewReader(w.pkg.Bytes()))
		if w.fileErr != nil {
			w.fileErr = fmt.Errorf("parse %s: %w", filepath.Base(w.Path()), w.fileErr)
		}
	})
	return w.file, w.fileErr
}

func (w *Workbook) Sheets(ctx context.Context) ([]excel.SheetInfo, error) {
	if w.stale {
		return w.sheetsFromExcelize()
	}
	entries, err := w.pkg.Sheets()
	if err != nil {
		return nil, err
	}
	out := make([]excel.SheetInfo, len(entries))
	for i, e := range entries {
		info := excel.SheetInfo{Index: i + 1, Name: e.Name, Visibility: e.Visibility, IsChart: e.IsChart}
		if !e.IsChart {
			info.UsedRange, _ = usedRangeIn(w.pkg, e.Name)
			info.Tables, _ = w.pkg.Tables(e.Name)
			info.PivotTables, _ = w.pkg.PivotTables(e.Name)
		}
		out[i] = info
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	return out, nil
}

func (w *Workbook) sheetsFromExcelize() ([]excel.SheetInfo, error) {
	f, err := w.excelize()
	if err != nil {
		return nil, err
	}
	names := f.GetSheetList()
	out := make([]excel.SheetInfo, len(names))
	for i, name := range names {
		info := excel.SheetInfo{Index: i + 1, Name: name}
		if dim, err := f.GetSheetDimension(name); err == nil {
			info.UsedRange, _ = excel.ParseRect(dim)
		}
		if v, err := f.GetSheetVisible(name); err == nil && !v {
			info.Visibility = excel.Hidden
		}
		tables, _ := f.GetTables(name)
		for _, t := range tables {
			info.Tables = append(info.Tables, excel.Table{Name: t.Name, Range: t.Range})
		}
		out[i] = info
	}
	return out, nil
}

func (w *Workbook) Sheet(ctx context.Context, name string) (excel.Sheet, error) {
	if w.stale {
		f, err := w.excelize()
		if err != nil {
			return nil, err
		}
		if idx, _ := f.GetSheetIndex(name); idx < 0 {
			return nil, fmt.Errorf("sheet %q: %w", name, excel.ErrNotFound)
		}
		return &Sheet{wb: w, name: name}, nil
	}
	e, err := w.pkg.Sheet(name)
	if err != nil {
		return nil, err
	}
	if e.IsChart {
		return nil, fmt.Errorf("%q is a chart sheet and has no cells", name)
	}
	return &Sheet{wb: w, name: name}, nil
}

func (w *Workbook) Names(ctx context.Context) ([]excel.DefinedName, error) {
	if !w.stale {
		return w.pkg.DefinedNames()
	}
	f, err := w.excelize()
	if err != nil {
		return nil, err
	}
	raw := f.GetDefinedName()
	out := make([]excel.DefinedName, len(raw))
	for i, n := range raw {
		scope := n.Scope
		if scope == "Workbook" {
			scope = ""
		}
		out[i] = excel.DefinedName{Name: n.Name, RefersTo: n.RefersTo, Scope: scope, Comment: n.Comment}
	}
	return out, nil
}

// ConcurrentReads is true until the first edit: the package reader is safe
// for concurrent use, excelize is not.
func (w *Workbook) ConcurrentReads() bool { return !w.stale }

// Memo caches compute's result under key. Nothing is cached once the
// workbook has been edited, since the result may describe the old contents.
func (w *Workbook) Memo(key string, compute func() (any, error)) (any, error) {
	if w.stale {
		return compute()
	}
	w.memoMu.Lock()
	if w.memo == nil {
		w.memo = map[string]*memoEntry{}
	}
	if e, ok := w.memo[key]; ok {
		w.memoMu.Unlock()
		<-e.done
		if e.err == nil {
			return e.value, nil
		}
		return w.Memo(key, compute)
	}
	e := &memoEntry{done: make(chan struct{})}
	w.memo[key] = e
	w.memoMu.Unlock()
	e.value, e.err = compute()
	if e.err != nil {
		w.memoMu.Lock()
		delete(w.memo, key)
		w.memoMu.Unlock()
	}
	close(e.done)
	return e.value, e.err
}

// errStale reports a package-level read on a workbook with unsaved edits.
var errStale = errors.New("workbook has unsaved edits; save before reading this")

func (w *Workbook) Metadata(ctx context.Context) (*excel.WorkbookMetadata, error) {
	if w.stale {
		return nil, errStale
	}
	return w.pkg.Metadata()
}

func (w *Workbook) VBA(ctx context.Context) (map[string]string, error) {
	if w.stale {
		return nil, errStale
	}
	return w.pkg.VBA()
}

func (w *Workbook) Charts(ctx context.Context) ([]excel.Chart, error) {
	if w.stale {
		return nil, errStale
	}
	return w.pkg.Charts()
}

// --- Editing --------------------------------------------------------------

// edit returns the excelize file for a mutation of sheet and marks the
// workbook dirty. sheet is "" for a change that can move cells or rename
// sheets beyond one sheet (row and column shifts adjust references
// everywhere).
func (w *Workbook) edit(sheet string) (*excelize.File, error) {
	f, err := w.excelize()
	if err != nil {
		return nil, err
	}
	w.stale, w.unsaved = true, true
	if sheet == "" {
		w.moved = true
	} else {
		if w.touched == nil {
			w.touched = map[string]bool{}
		}
		w.touched[sheet] = true
	}
	return f, nil
}

// pristine returns a package that still describes sheet exactly, or nil
// when sheet may have changed in memory since.
func (w *Workbook) pristine(sheet string) *ooxml.Package {
	if w.moved || w.touched[sheet] {
		return nil
	}
	if w.snap != nil {
		return w.snap
	}
	return w.pkg
}

// snapshotFor returns a package that describes sheet exactly as it is in
// memory, re-serialising the workbook only when sheet may have changed since
// the last snapshot.
func (w *Workbook) snapshotFor(sheet string) (*ooxml.Package, error) {
	if w.snap == nil {
		w.snap = w.pkg
	}
	if !w.moved && !w.touched[sheet] {
		return w.snap, nil
	}
	return w.refreshSnapshot()
}

func (w *Workbook) refreshSnapshot() (*ooxml.Package, error) {
	buf, err := w.file.WriteToBuffer()
	if err != nil {
		return nil, fmt.Errorf("snapshot %s: %w", filepath.Base(w.Path()), err)
	}
	snap, err := ooxml.FromBytes(w.Path(), buf.Bytes())
	if err != nil {
		return nil, err
	}
	w.snap, w.touched, w.moved = snap, nil, false
	return snap, nil
}

// snapshotAll is snapshotFor every sheet at once.
func (w *Workbook) snapshotAll() (*ooxml.Package, error) {
	if w.snap == nil {
		w.snap = w.pkg
	}
	if !w.moved && len(w.touched) == 0 {
		return w.snap, nil
	}
	return w.refreshSnapshot()
}

// unshare rewrites every cell of groups on sheet as an ordinary formula,
// with the text snap expands it to. Array members inside a group's ref are
// left alone: the reader reports the array's formula there, which is not
// theirs to hold.
func (w *Workbook) unshare(snap *ooxml.Package, sheet string, groups []ooxml.SharedGroup, arrays []ooxml.ArrayFormula) error {
	if len(groups) == 0 {
		return nil
	}
	area := groups[0].Ref
	for _, g := range groups[1:] {
		area = area.Union(g.Ref)
	}
	cells, err := snap.ReadCells(sheet, area, excel.Formulas)
	if err != nil {
		return err
	}
	f, err := w.edit(sheet)
	if err != nil {
		return err
	}
	w.formulasWritten = true
	inArray := func(col, row int) bool {
		for _, a := range arrays {
			if a.Ref.Contains(col, row) {
				return true
			}
		}
		return false
	}
	for _, g := range groups {
		// Children first: rewriting a master that is still shared deletes them.
		for row := g.Ref.Row1; row <= g.Ref.Row2; row++ {
			for col := g.Ref.Col1; col <= g.Ref.Col2; col++ {
				c := cells.At(col, row)
				if c.Formula == "" || (col == g.MasterCol && row == g.MasterRow) || inArray(col, row) {
					continue
				}
				if err := f.SetCellFormula(sheet, excel.CellName(col, row), c.Formula[1:]); err != nil {
					return fmt.Errorf("unshare formulas in %s: %w", g.Ref, err)
				}
			}
		}
		if c := cells.At(g.MasterCol, g.MasterRow); c.Formula != "" {
			if err := f.SetCellFormula(sheet, excel.CellName(g.MasterCol, g.MasterRow), c.Formula[1:]); err != nil {
				return fmt.Errorf("unshare formulas in %s: %w", g.Ref, err)
			}
		}
	}
	return nil
}

func (w *Workbook) sheetIndex(f *excelize.File, name string) (int, error) {
	idx, err := f.GetSheetIndex(name)
	if err != nil || idx < 0 {
		return -1, fmt.Errorf("sheet %q: %w", name, excel.ErrNotFound)
	}
	return idx, nil
}

func (w *Workbook) AddSheet(ctx context.Context, name, before string) error {
	f, err := w.edit("")
	if err != nil {
		return err
	}
	if idx, _ := f.GetSheetIndex(name); idx >= 0 {
		return fmt.Errorf("a sheet named %q already exists", name)
	}
	if _, err := f.NewSheet(name); err != nil {
		return err
	}
	if before != "" {
		if _, err := w.sheetIndex(f, before); err != nil {
			return err
		}
		return w.reorder(f, func() error { return f.MoveSheet(name, before) })
	}
	return nil
}

func (w *Workbook) CopySheet(ctx context.Context, src, dst string) error {
	f, err := w.edit("")
	if err != nil {
		return err
	}
	srcIdx, err := w.sheetIndex(f, src)
	if err != nil {
		return err
	}
	if idx, _ := f.GetSheetIndex(dst); idx >= 0 {
		return fmt.Errorf("a sheet named %q already exists", dst)
	}
	dstIdx, err := f.NewSheet(dst)
	if err != nil {
		return err
	}
	if err := f.CopySheet(srcIdx, dstIdx); err != nil {
		return err
	}
	dropOrphanRels(f, dst)
	// Place the copy straight after its source, as Excel's "Move or Copy" does.
	list := f.GetSheetList()
	if srcIdx+1 < len(list) && list[srcIdx+1] != dst {
		return w.reorder(f, func() error { return f.MoveSheet(dst, list[srcIdx+1]) })
	}
	return nil
}

// droppedByCopy matches the relationships of parts excelize's CopySheet
// leaves out of the copy (drawings, so charts and pictures; tables; page
// setup's printer settings) while copying the source's relationships part
// whole.
var droppedByCopy = regexp.MustCompile(`<Relationship\b[^>]*\bType="[^"]*/(?:drawing|table|printerSettings)"[^>]*(?:/>|>\s*</Relationship>)`)

// dropOrphanRels removes those relationships from sheet's part, so the copy
// does not appear to hold the source's charts and tables.
func dropOrphanRels(f *excelize.File, sheet string) {
	for id, name := range f.GetSheetMap() {
		if name != sheet {
			continue
		}
		part := fmt.Sprintf("xl/worksheets/_rels/sheet%d.xml.rels", id)
		v, ok := f.Pkg.Load(part)
		if !ok {
			return
		}
		if b, ok := v.([]byte); ok {
			f.Relationships.Delete(part)
			f.Pkg.Store(part, droppedByCopy.ReplaceAll(b, nil))
		}
		return
	}
}

func (w *Workbook) RenameSheet(ctx context.Context, from, to string) error {
	f, err := w.excelize()
	if err != nil {
		return err
	}
	if _, err := w.sheetIndex(f, from); err != nil {
		return err
	}
	if idx, _ := f.GetSheetIndex(to); idx >= 0 && !strings.EqualFold(from, to) {
		return fmt.Errorf("a sheet named %q already exists", to)
	}
	// excelize renames the sheet in defined names but not in cell formulas,
	// which Excel does; without this every reference to it would break.
	sheets, err := w.Sheets(ctx)
	if err != nil {
		return err
	}
	rename := func(formula string) (string, bool) {
		next := renameSheetRefs(formula, from, to)
		return next, next != formula
	}
	for _, info := range sheets {
		if info.IsChart || info.UsedRange.IsZero() {
			continue
		}
		sh := &Sheet{wb: w, name: info.Name}
		if _, err := sh.ReplaceFormulas(ctx, info.UsedRange, rename); err != nil {
			return fmt.Errorf("update references to %q on %q: %w", from, info.Name, err)
		}
	}
	if _, err := w.edit(""); err != nil {
		return err
	}
	if err := f.SetSheetName(from, to); err != nil {
		return err
	}
	w.renames = append(w.renames, sheetRename{from, to})
	return nil
}

func (w *Workbook) MoveSheet(ctx context.Context, name string, position int) error {
	f, err := w.edit("")
	if err != nil {
		return err
	}
	list := f.GetSheetList()
	if _, err := w.sheetIndex(f, name); err != nil {
		return err
	}
	if position < 1 || position > len(list) {
		return fmt.Errorf("position %d is outside 1..%d", position, len(list))
	}
	// excelize inserts before its target, so the target is found in the list
	// without the moving sheet. To end up last there is nothing to insert
	// before, so it moves in front of the last sheet, which then moves in
	// front of it.
	rest := slices.DeleteFunc(slices.Clone(list), func(s string) bool { return s == name })
	if position-1 < len(rest) {
		if list[position-1] == name {
			return nil
		}
		return w.reorder(f, func() error { return f.MoveSheet(name, rest[position-1]) })
	}
	last := list[len(list)-1]
	if last == name {
		return nil
	}
	return w.reorder(f, func() error {
		if err := f.MoveSheet(name, last); err != nil {
			return err
		}
		return f.MoveSheet(last, name)
	})
}

// reorder runs move, which changes the tab order, and then repoints each
// sheet-local defined name at its own sheet again: localSheetId is a tab
// index, and excelize leaves it as it was, so a local name (Print_Area,
// _FilterDatabase included) would otherwise belong to whichever sheet took
// its old position.
func (w *Workbook) reorder(f *excelize.File, move func() error) error {
	before := f.GetSheetList()
	if err := move(); err != nil {
		return err
	}
	after := map[string]int{}
	for i, name := range f.GetSheetList() {
		after[name] = i
	}
	if f.WorkBook == nil || f.WorkBook.DefinedNames == nil {
		return nil
	}
	for i := range f.WorkBook.DefinedNames.DefinedName {
		dn := &f.WorkBook.DefinedNames.DefinedName[i]
		if dn.LocalSheetID == nil || *dn.LocalSheetID < 0 || *dn.LocalSheetID >= len(before) {
			continue
		}
		if j, ok := after[before[*dn.LocalSheetID]]; ok {
			dn.LocalSheetID = &j
		}
	}
	return nil
}

// SetVisibility shows or hides a sheet. excelize silently leaves the
// tab-selected sheet visible, so a sheet being hidden first hands the active
// tab to another visible sheet; the result is checked afterwards.
func (w *Workbook) SetVisibility(ctx context.Context, name string, v excel.Visibility) error {
	f, err := w.edit("")
	if err != nil {
		return err
	}
	idx, err := w.sheetIndex(f, name)
	if err != nil {
		return err
	}
	visible := v == excel.Visible
	if !visible {
		other := -1
		for i, n := range f.GetSheetList() {
			if shown, _ := f.GetSheetVisible(n); shown && i != idx {
				other = i
				break
			}
		}
		if other < 0 {
			return fmt.Errorf("cannot hide sheet %q: it is the only visible sheet, and a workbook must keep one", name)
		}
		if f.GetActiveSheetIndex() == idx {
			f.SetActiveSheet(other)
		}
		if err := f.SetSheetVisible(name, false, v == excel.VeryHidden); err != nil {
			return err
		}
		if shown, _ := f.GetSheetVisible(name); shown {
			// Still tab-selected as part of a group selection: select one tab.
			active := f.GetActiveSheetIndex()
			if active == idx {
				active = other
			}
			f.SetActiveSheet(active)
		}
	}
	if err := f.SetSheetVisible(name, visible, v == excel.VeryHidden); err != nil {
		return err
	}
	if shown, err := f.GetSheetVisible(name); err != nil || shown != visible {
		return fmt.Errorf("sheet %q could not be made %s", name, v)
	}
	return nil
}

func (w *Workbook) DeleteSheet(ctx context.Context, name string) error {
	f, err := w.edit("")
	if err != nil {
		return err
	}
	if _, err := w.sheetIndex(f, name); err != nil {
		return err
	}
	if len(f.GetSheetList()) <= 1 {
		return errors.New("cannot delete the only sheet in a workbook")
	}
	return f.DeleteSheet(name)
}

func (w *Workbook) SetName(ctx context.Context, n excel.DefinedName, replace bool) error {
	f, err := w.edit("")
	if err != nil {
		return err
	}
	target := &excelize.DefinedName{Name: n.Name, RefersTo: n.RefersTo, Scope: n.Scope, Comment: n.Comment}
	err = f.SetDefinedName(target)
	if !errors.Is(err, excelize.ErrDefinedNameDuplicate) {
		return err
	}
	if !replace {
		return fmt.Errorf("defined name %q already exists in %s; set replace to repoint it", n.Name, scopeLabel(n.Scope))
	}
	// excelize has no in-place update, so repointing is delete then add.
	if err := f.DeleteDefinedName(&excelize.DefinedName{Name: n.Name, Scope: n.Scope}); err != nil {
		return fmt.Errorf("remove existing %q before repointing: %w", n.Name, err)
	}
	return f.SetDefinedName(target)
}

func (w *Workbook) DeleteName(ctx context.Context, name, scope string) error {
	f, err := w.edit("")
	if err != nil {
		return err
	}
	for _, dn := range f.GetDefinedName() {
		if dn.Name == name && (dn.Scope == scope || (scope == "" && dn.Scope == "Workbook")) {
			return f.DeleteDefinedName(&excelize.DefinedName{Name: name, Scope: scope})
		}
	}
	return fmt.Errorf("defined name %q in %s: %w", name, scopeLabel(scope), excel.ErrNotFound)
}

func scopeLabel(scope string) string {
	if scope == "" {
		return "workbook scope"
	}
	return "sheet " + scope
}

// Save writes the workbook atomically: to a temporary file beside the
// original, then renamed over it, so a failure part-way through never leaves
// a truncated workbook behind.
func (w *Workbook) Save(ctx context.Context) error {
	if w.file == nil || !w.unsaved {
		return nil
	}
	if w.formulasWritten {
		if err := w.recalculateOnOpen(); err != nil {
			return err
		}
	}
	path := w.Path()
	tmp, err := os.CreateTemp(filepath.Dir(path), "."+strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))+"-*"+filepath.Ext(path))
	if err != nil {
		return fmt.Errorf("save %s: %w", filepath.Base(path), err)
	}
	tmpPath := tmp.Name()
	if err := w.write(tmp); err != nil {
		tmp.Close()
		os.Remove(tmpPath)
		return fmt.Errorf("save %s: %w", filepath.Base(path), err)
	}
	if err := tmp.Close(); err != nil {
		os.Remove(tmpPath)
		return fmt.Errorf("save %s: %w", filepath.Base(path), err)
	}
	if err := os.Rename(tmpPath, path); err != nil {
		os.Remove(tmpPath)
		return fmt.Errorf("save %s (is it open in another program?): %w", filepath.Base(path), err)
	}
	w.unsaved, w.renames = false, nil
	return nil
}

// recalculateOnOpen sets calcPr fullCalcOnLoad. excelize's SetCalcProps
// resets every calcPr attribute it is not given, so an existing calcPr is
// changed in place.
func (w *Workbook) recalculateOnOpen() error {
	on := true
	_ = w.file.GetSheetList() // loads the workbook part
	if wb := w.file.WorkBook; wb != nil && wb.CalcPr != nil {
		wb.CalcPr.FullCalcOnLoad = &on
		return nil
	}
	return w.file.SetCalcProps(&excelize.CalcPropsOptions{FullCalcOnLoad: &on})
}

// RecalculateCache marks the workbook so Save injects pure-Go evaluated
// cached formula values (<v>) into the saved .xlsx XML.
func (w *Workbook) RecalculateCache() error {
	if _, err := w.edit(""); err != nil {
		return err
	}
	w.cacheValues = true
	return nil
}

// write serialises the workbook to out, with any sheet renames and (when
// requested) computed cached formula values applied.
func (w *Workbook) write(out io.Writer) error {
	var cached map[string]map[string]cachedCellVal
	if w.cacheValues {
		cached = computeCachedValues(w.file)
	}
	if len(w.renames) == 0 && len(cached) == 0 {
		return w.file.Write(out)
	}
	buf, err := w.file.WriteToBuffer()
	if err != nil {
		return err
	}
	data := buf.Bytes()
	if len(w.renames) > 0 {
		data, err = applyRenames(data, w.renames)
		if err != nil {
			return err
		}
	}
	if len(cached) > 0 {
		data, err = injectCachedValues(data, cached)
		if err != nil {
			return err
		}
	}
	_, err = out.Write(data)
	return err
}
