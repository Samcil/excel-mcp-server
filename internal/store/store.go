// Package store is the one place documents are opened, cached and changed.
//
// Tools never open files themselves. They pass a callback to Read or Edit,
// and the store owns everything around it: choosing a backend, caching the
// opened document, serialising access, saving, and invalidating the cache
// after a change. Because the lifecycle lives here, no tool can forget to
// release a workbook or leave a stale copy behind.
package store

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"sync/atomic"

	"office-mcp/internal/excel"
	"office-mcp/internal/excel/xlsx"
)

// Source chooses which version of a workbook's values a read sees.
type Source string

const (
	// Saved reads the values last saved to disk, without recalculating.
	// Formulas calling add-ins that are not installed still show their saved
	// results. It needs no Excel for .xlsx/.xlsm.
	Saved Source = "saved"
	// Live reads from the user's running Excel when the workbook is open
	// there, so unsaved edits are visible; otherwise it falls back to Saved.
	Live Source = "live"
	// Recalc opens a private copy in Excel and recalculates everything first.
	Recalc Source = "recalc"
)

// ErrNotOpen is returned by Automation.Attach when no running Excel has the
// workbook open.
var ErrNotOpen = errors.New("workbook is not open in a running Excel")

// Match says how sure Automation.Attach must be that a workbook open in
// Excel is the file at path. Excel names a OneDrive or SharePoint workbook
// by its web address, which maps to a local path only through the sync
// client's mappings.
type Match uint8

const (
	// Likely also accepts a web address no mapping resolves when its file
	// and folder names match path's: good enough for reading.
	Likely Match = iota
	// Exact accepts only path itself, or a web address a sync mapping
	// resolves to it, so an edit never lands in another workbook that
	// merely shares its name.
	Exact
)

// OpenMode selects how Automation.Open opens a private Excel instance.
type OpenMode uint8

const (
	ReadOnly    OpenMode = iota // manual calculation, macros disabled, no recalculation
	Recalculate                 // full recalculation after opening; links updated
	Writable                    // opened for editing and saving
)

// Automation drives a real Excel. It is implemented on Windows by
// internal/excel/excelcom; elsewhere, or without Excel, it is nil.
type Automation interface {
	// Attach returns the workbook from the user's running Excel, or
	// ErrNotOpen. Changes made through it are visible to the user at once.
	Attach(ctx context.Context, path string, match Match) (wb excel.Workbook, release func(), err error)
	// Open opens a private, hidden Excel instance on path.
	Open(ctx context.Context, path string, mode OpenMode) (wb excel.Workbook, close func(), err error)
}

// Options configures a Store.
type Options struct {
	// MaxOpen bounds how many documents stay open between calls. Each holds
	// the file in memory, or a hidden Excel process for .xlsb.
	MaxOpen int
	// Excel is the automation backend, or nil when Excel is unavailable.
	Excel Automation
	// PowerPoint renders slides and reads .ppt, or is nil when unavailable.
	PowerPoint PowerPoint
}

// Store opens, caches and edits documents. Safe for concurrent use.
type Store struct {
	cache *cache
	excel Automation
	ppt   PowerPoint
	// edits holds one mutex per file so that two edits of the same workbook
	// run one after the other instead of the second save silently undoing
	// the first.
	edits sync.Map // key(path) -> *sync.Mutex
	// comUnavailable latches when Excel COM cannot launch in this session
	// (CO_E_SERVER_EXEC_FAILURE), avoiding a 30 s retry on every .xlsx recalc.
	comUnavailable atomic.Bool
}

// New returns a Store.
func New(opts Options) *Store {
	if opts.MaxOpen < 1 {
		opts.MaxOpen = 4
	}
	return &Store{cache: newCache(opts.MaxOpen), excel: opts.Excel, ppt: opts.PowerPoint}
}

// Close closes every cached document, quitting any hidden Excel it started.
func (s *Store) Close() { s.cache.closeAll() }

// HasExcel reports whether a real Excel can be driven.
func (s *Store) HasExcel() bool { return s.excel != nil }

// Evict drops any cached copy of path (for external or format-specific writes).
func (s *Store) Evict(path string) { s.cache.evict(path) }

// CreateWorkbook writes a new .xlsx workbook at path with the given sheet names.
// It refuses to overwrite an existing file unless overwrite is true.
func (s *Store) CreateWorkbook(ctx context.Context, path string, sheets []string, overwrite bool) error {
	if format(path) != formatXLSX {
		return fmt.Errorf("can only create .xlsx or .xlsm workbooks, not %s", filepath.Base(path))
	}
	mu, _ := s.edits.LoadOrStore(key(path), &sync.Mutex{})
	mu.(*sync.Mutex).Lock()
	defer mu.(*sync.Mutex).Unlock()
	defer s.cache.evict(path)

	if !overwrite && Exists(path) {
		return fmt.Errorf("%s already exists; pass overwrite=true to replace it", path)
	}
	s.cache.evict(path)
	return xlsx.Create(path, sheets)
}

// ReadWorkbook runs fn on the workbook at path as seen through src.
func (s *Store) ReadWorkbook(ctx context.Context, path string, src Source, fn func(excel.Workbook) error) error {
	if src == "" {
		src = Saved
	}
	switch src {
	case Live:
		if s.excel != nil {
			wb, release, err := s.excel.Attach(ctx, path, Likely)
			if err == nil {
				defer release()
				return fn(wb)
			}
			if !errors.Is(err, ErrNotOpen) {
				return err
			}
		}
		return s.ReadWorkbook(ctx, path, Saved, fn)
	case Recalc:
		if s.excel != nil && !s.comUnavailable.Load() {
			wb, closeFn, err := s.excel.Open(ctx, path, Recalculate)
			if err == nil {
				defer closeFn()
				return fn(wb)
			}
			if strings.Contains(err.Error(), "CO_E_SERVER_EXEC_FAILURE") || strings.Contains(err.Error(), "Server execution failed") {
				s.comUnavailable.Store(true)
			}
			if format(path) != formatXLSX {
				return err
			}
			// Excel COM failed on an .xlsx/.xlsm file; fall back to pure-Go evaluation.
		}
		if format(path) != formatXLSX {
			return fmt.Errorf("recalculating %s needs Microsoft Excel, which is not available here: %w", filepath.Base(path), excel.ErrUnsupported)
		}
		wb, err := xlsx.OpenRecalc(path)
		if err != nil {
			return err
		}
		defer wb.Close()
		return fn(wb)
	case Saved:
		return s.cache.with(ctx, path, func() (any, func(), error) { return s.openSaved(ctx, path) },
			func(v any) error { return fn(v.(excel.Workbook)) })
	}
	return fmt.Errorf("unknown source %q; use saved, live or recalc", src)
}

func (s *Store) openSaved(ctx context.Context, path string) (any, func(), error) {
	switch format(path) {
	case formatXLSX:
		wb, err := xlsx.Open(path)
		if err != nil {
			return nil, nil, err
		}
		return wb, func() { wb.Close() }, nil
	case formatXLSB:
		if s.excel == nil {
			return nil, nil, fmt.Errorf(".xlsb is a binary format only Microsoft Excel can read, and Excel is not available here: %w", excel.ErrUnsupported)
		}
		return s.excel.Open(ctx, path, ReadOnly)
	}
	return nil, nil, fmt.Errorf("%s is not an Excel workbook (.xlsx, .xlsm, .xlsb)", filepath.Base(path))
}

// Edit says where an EditWorkbook change landed.
type Edit struct {
	// Attached is true when the workbook was open in the user's Excel. The
	// change was made in that session and not saved: saving would also
	// commit whatever the user has not saved yet, so that stays their call.
	Attached bool
}

// EditWorkbook runs fn on the workbook at path and saves the result. If fn
// returns an error nothing is saved.
//
// When the workbook is open in the user's running Excel the edit happens
// there, so the user sees it and no copy on disk races their session, and
// it is not saved (see Edit.Attached). Otherwise .xlsx/.xlsm are edited
// without Excel and .xlsb in a private Excel, and saved. Any cached copy is
// discarded afterwards, whatever the outcome.
func (s *Store) EditWorkbook(ctx context.Context, path string, fn func(excel.Workbook) error) (Edit, error) {
	mu, _ := s.edits.LoadOrStore(key(path), &sync.Mutex{})
	mu.(*sync.Mutex).Lock()
	defer mu.(*sync.Mutex).Unlock()
	defer s.cache.evict(path)

	if s.excel != nil {
		wb, release, err := s.excel.Attach(ctx, path, Exact)
		if err == nil {
			defer release()
			return Edit{Attached: true}, editAttached(wb, fn)
		}
		if !errors.Is(err, ErrNotOpen) {
			return Edit{}, err
		}
	}

	switch format(path) {
	case formatXLSX:
		s.cache.evict(path)
		wb, err := xlsx.Open(path)
		if err != nil {
			return Edit{}, err
		}
		defer wb.Close()
		return Edit{}, editAndSave(ctx, wb, fn)
	case formatXLSB:
		if s.excel == nil {
			return Edit{}, fmt.Errorf("editing .xlsb needs Microsoft Excel, which is not available here: %w", excel.ErrUnsupported)
		}
		s.cache.evict(path)
		wb, closeFn, err := s.excel.Open(ctx, path, Writable)
		if err != nil {
			return Edit{}, err
		}
		defer closeFn()
		return Edit{}, editAndSave(ctx, wb, fn)
	}
	return Edit{}, fmt.Errorf("%s is not an Excel workbook (.xlsx, .xlsm, .xlsb)", filepath.Base(path))
}

func editAndSave(ctx context.Context, wb excel.Workbook, fn func(excel.Workbook) error) error {
	ed, ok := wb.(excel.WorkbookEditor)
	if !ok {
		return fmt.Errorf("the %s backend cannot edit workbooks: %w", wb.Backend(), excel.ErrUnsupported)
	}
	if err := fn(wb); err != nil {
		return err
	}
	return ed.Save(ctx)
}

// editAttached runs fn on a workbook in the user's Excel, without saving.
// A failure part-way leaves the steps already taken in their session, which
// nothing here can roll back, so the error says so.
func editAttached(wb excel.Workbook, fn func(excel.Workbook) error) error {
	if _, ok := wb.(excel.WorkbookEditor); !ok {
		return fmt.Errorf("the %s backend cannot edit workbooks: %w", wb.Backend(), excel.ErrUnsupported)
	}
	if err := fn(wb); err != nil {
		return fmt.Errorf("%w (%s is open in Excel: anything this change applied before the error is in your Excel session, not saved; check it there, and save or close without saving)",
			err, filepath.Base(wb.Path()))
	}
	return nil
}

type fileFormat uint8

const (
	formatOther fileFormat = iota
	formatXLSX
	formatXLSB
)

func format(path string) fileFormat {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".xlsx", ".xlsm", ".xltx", ".xltm":
		return formatXLSX
	case ".xlsb", ".xls":
		return formatXLSB
	}
	return formatOther
}

// Exists reports whether path names an existing regular file.
func Exists(path string) bool {
	info, err := os.Stat(path)
	return err == nil && info.Mode().IsRegular()
}
