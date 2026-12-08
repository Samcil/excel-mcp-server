//go:build windows

// Package excelcom is the Excel backend that drives Microsoft Excel through
// COM automation, on Windows with Excel installed.
//
// It serves two cases the pure-Go backend cannot: workbooks the user has open
// in Excel (Attach, so unsaved edits are seen and edits appear at once), and
// files only Excel can read or recalculate (.xlsb, Open). Every COM call for
// one Excel runs on that session's own STA worker thread.
//
// Cells always move in bulk: a read is one Range.Value2 call for the whole
// rectangle (plus one call to tell dates from numbers, and Range.Formula when
// formulas are wanted), and a write is one Range.Formula
// assignment per rectangular block. Display text is the exception; see
// Sheet.Read.
package excelcom

import (
	"context"
	"errors"
	"fmt"
	"os"
	"sync"
	"sync/atomic"
	"syscall"
	"time"
	"unsafe"

	ole "github.com/go-ole/go-ole"
	"golang.org/x/sys/windows/registry"
	"office-mcp/internal/excel"
	"office-mcp/internal/sta"
	"office-mcp/internal/store"
)

// Automation implements store.Automation with the locally installed Excel.
type Automation struct{}

var _ store.Automation = (*Automation)(nil)

// New returns the Excel automation backend. Call Available first: New does
// not check that Excel is installed.
func New() *Automation { return &Automation{} }

// Available reports whether Excel is registered for automation.
func Available() bool {
	k, err := registry.OpenKey(registry.CLASSES_ROOT, `Excel.Application\CLSID`, registry.QUERY_VALUE)
	if err != nil {
		return false
	}
	k.Close()
	return true
}

// Excel enumeration values used when opening.
const (
	xlCalculationManual    = -4135
	xlCalculationAutomatic = -4105
	msoAutomationForceOff  = 3
	updateLinksNever       = 0
	updateLinksAlways      = 3
	noPassword             = "office-mcp: no password supplied"
)

// session is one Excel workbook and the thread that talks to it.
type session struct {
	w     *sta.Worker
	path  string
	mode  store.OpenMode
	match store.Match // for an attached session
	owned bool        // a private instance this package started, and must quit

	// Touched only on the worker thread.
	app, wb  *ole.IDispatch
	date1904 bool

	// proc is the private instance's process handle, kept so close can make
	// sure the process is gone even if a leaked reference keeps it alive.
	proc      syscall.Handle
	pid       uint32
	closeOnce sync.Once
}

func (s *session) do(ctx context.Context, fn func() error) error { return s.w.Do(ctx, fn) }

// Open starts a private, hidden Excel and opens path in it.
func (a *Automation) Open(ctx context.Context, path string, mode store.OpenMode) (excel.Workbook, func(), error) {
	if _, err := os.Stat(path); err != nil {
		return nil, nil, err
	}
	s, err := newSession(path, true)
	if err != nil {
		return nil, nil, err
	}
	s.mode = mode
	if err := s.launch(ctx); err != nil {
		s.closeAfter(ctx)
		return nil, nil, err
	}
	return newWorkbook(s), s.close, nil
}

// Attach finds path among the workbooks open in the user's running Excel,
// as sure of the match as match asks. The release function lets go of it
// without closing or quitting anything.
func (a *Automation) Attach(ctx context.Context, path string, match store.Match) (excel.Workbook, func(), error) {
	s, err := newSession(path, false)
	if err != nil {
		return nil, nil, err
	}
	s.mode, s.match = store.Writable, match
	if err := s.do(ctx, s.attach); err != nil {
		s.closeAfter(ctx)
		return nil, nil, err
	}
	return newWorkbook(s), s.close, nil
}

func newSession(path string, owned bool) (*session, error) {
	w, err := sta.New()
	if err != nil {
		return nil, err
	}
	return &session{w: w, path: path, owned: owned}, nil
}

// closeAfter releases a session whose setup failed. If the caller gave up
// (ctx ended), setup may still be running on the worker, so the cleanup is
// queued behind it in the background rather than waited for.
func (s *session) closeAfter(ctx context.Context) {
	if ctx.Err() != nil {
		go s.close()
		return
	}
	s.close()
}

func (s *session) attach() error {
	wb, err := findOpenWorkbook(s.path, s.match)
	if err != nil {
		return err
	}
	s.wb = wb
	if s.app, err = getObj(wb, "Application"); err != nil {
		return err
	}
	s.date1904, _, _ = getBool(wb, "Date1904")
	return nil
}

// launch starts Excel, waits until it accepts calls, then opens the file.
func (s *session) launch(ctx context.Context) error {
	if err := s.do(ctx, s.create); err != nil {
		return err
	}
	if err := s.waitReady(ctx); err != nil {
		return err
	}
	return s.do(ctx, s.openFile)
}

func (s *session) create() error {
	unk, err := ole.CreateInstance(excelCLSID(), ole.IID_IUnknown)
	if err != nil {
		var oe *ole.OleError
		if errors.As(err, &oe) && oe.Code() == 0x80080005 {
			return fmt.Errorf("start Excel: %w (CO_E_SERVER_EXEC_FAILURE: check for an elevation/session mismatch, an open Excel modal dialog, or Office COM registration; pure-Go calls with source=saved work without Excel)", err)
		}
		return fmt.Errorf("start Excel: %w", err)
	}
	defer unk.Release()
	if s.app, err = unk.QueryInterface(ole.IID_IDispatch); err != nil {
		return err
	}
	// Best effort, so that a launch abandoned before Excel answers can still
	// be ended; openFile retries if Excel was too busy to say.
	_ = s.claimProcess()
	return nil
}

func excelCLSID() *ole.GUID {
	id, err := ole.CLSIDFromProgID("Excel.Application")
	if err != nil {
		return ole.NewGUID("{00024500-0000-0000-C000-000000000046}")
	}
	return id
}

// waitReady polls a new Excel until it stops rejecting calls; it can take a
// few seconds to start. The pauses happen here, off the worker thread.
func (s *session) waitReady(ctx context.Context) error {
	deadline := time.Now().Add(60 * time.Second)
	for {
		err := s.do(ctx, func() error { _, err := getString(s.app, "Version"); return err })
		if err == nil || !errors.Is(err, ErrBusy) || time.Now().After(deadline) {
			return err
		}
		select {
		case <-ctx.Done():
			return ctx.Err()
		case <-time.After(200 * time.Millisecond):
		}
	}
}

func (s *session) openFile() error {
	if user, _, _ := getBool(s.app, "UserControl"); user {
		// Excel always starts a fresh process for automation, but if it ever
		// handed over the user's own instance it must not be quit or killed.
		s.disown()
		return fmt.Errorf("Excel returned an instance the user controls; refusing to automate it privately")
	}
	if s.proc == 0 {
		if err := s.claimProcess(); err != nil {
			return err
		}
	}
	for _, p := range []struct {
		name  string
		value any
	}{
		{"DisplayAlerts", false},
		{"Visible", false},
		// Macros never run: Workbook_Open code would otherwise fire during
		// the open and could do anything.
		{"AutomationSecurity", msoAutomationForceOff},
		{"EnableEvents", false},
		{"ScreenUpdating", false},
	} {
		if err := put(s.app, p.name, p.value); err != nil {
			return err
		}
	}
	books, err := getObj(s.app, "Workbooks")
	if err != nil {
		return err
	}
	defer books.Release()

	updateLinks, readOnly := updateLinksNever, s.mode != store.Writable
	var scratch *ole.IDispatch
	switch s.mode {
	case store.ReadOnly:
		// Manual calculation before the open stops Excel recalculating on
		// load, so the saved values are what is read.
		if scratch, err = setCalculation(s.app, books, xlCalculationManual); err != nil {
			return err
		}
	case store.Recalculate:
		updateLinks = updateLinksAlways
		if scratch, err = setCalculation(s.app, books, xlCalculationAutomatic); err != nil {
			return err
		}
	}
	// Workbooks.Open(FileName, UpdateLinks, ReadOnly, Format, Password,
	// WriteResPassword, IgnoreReadOnlyRecommended, Origin, Delimiter,
	// Editable, Notify, Converter, AddToMru)
	// An open password is always supplied: for a protected file Excel would
	// otherwise show a password dialog in its invisible window and the call
	// would never return. A wrong one raises an error instead, and an
	// unprotected file ignores it. (A write-reservation password cannot be
	// treated the same way: Excel rejects one for a file that has none. A
	// prompt for it is caught by close's deadline instead.)
	s.wb, err = getObj(books, "Open", s.path, updateLinks, readOnly,
		missing, noPassword, missing, true, missing, missing, missing, false, missing, false)
	if scratch != nil {
		_ = call(scratch, "Close", false)
		scratch.Release()
	}
	if err != nil {
		return fmt.Errorf("Excel could not open %s: %w", s.path, err)
	}
	if s.mode == store.Writable {
		if ro, _, _ := getBool(s.wb, "ReadOnly"); ro {
			return fmt.Errorf("%s is open in another program, so Excel opened it read-only; close it there first", s.path)
		}
	}
	if s.mode == store.Recalculate {
		if err := call(s.app, "CalculateFull"); err != nil {
			return err
		}
	}
	s.date1904, _, _ = getBool(s.wb, "Date1904")
	return nil
}

// setCalculation sets the calculation mode. Excel refuses while no workbook
// is open, so a scratch workbook is added first when needed; the caller
// closes it after opening the real one.
func setCalculation(app, books *ole.IDispatch, mode int) (*ole.IDispatch, error) {
	if put(app, "Calculation", mode) == nil {
		return nil, nil
	}
	scratch, err := getObj(books, "Add")
	if err != nil {
		return nil, err
	}
	if err := put(app, "Calculation", mode); err != nil {
		_ = call(scratch, "Close", false)
		scratch.Release()
		return nil, err
	}
	return scratch, nil
}

var (
	user32                       = syscall.NewLazyDLL("user32.dll")
	procGetWindowThreadProcessId = user32.NewProc("GetWindowThreadProcessId")
)

// forcedKills counts private instances that had to be terminated; tests
// assert it stays zero, since a kill means a COM reference leaked.
var forcedKills atomic.Int32

// ownedPIDs are the private Excel processes this package started, so Attach
// never mistakes one of them for the user's Excel.
var ownedPIDs sync.Map // uint32 -> struct{}

func processOf(app *ole.IDispatch) (uint32, error) {
	hwnd, err := getInt(app, "Hwnd")
	if err != nil {
		return 0, err
	}
	var pid uint32
	procGetWindowThreadProcessId.Call(uintptr(hwnd), uintptr(unsafe.Pointer(&pid)))
	if pid == 0 {
		return 0, fmt.Errorf("cannot find the Excel process")
	}
	return pid, nil
}

// claimProcess records the private instance's process, so close can make
// sure it ends and Attach never mistakes it for the user's Excel.
func (s *session) claimProcess() error {
	pid, err := processOf(s.app)
	if err != nil {
		return err
	}
	const access = syscall.SYNCHRONIZE | 0x0001 // PROCESS_TERMINATE
	h, err := syscall.OpenProcess(access, false, pid)
	if err != nil {
		return fmt.Errorf("open Excel process %d: %w", pid, err)
	}
	s.proc, s.pid = h, pid
	ownedPIDs.Store(pid, struct{}{})
	return nil
}

// disown forgets the process, so close neither quits nor kills it.
func (s *session) disown() {
	s.owned = false
	if s.proc != 0 {
		syscall.CloseHandle(s.proc)
		ownedPIDs.Delete(s.pid)
		s.proc, s.pid = 0, 0
	}
}

// closeGrace bounds how long close waits for the worker: a call Excel never
// answers (a hidden dialog, a runaway recalculation) must not hang the caller.
const closeGrace = 30 * time.Second

// close releases everything; for a private instance it also closes the
// workbook without saving and quits Excel, then makes sure the process ends.
func (s *session) close() {
	s.closeOnce.Do(func() {
		ctx, cancel := context.WithTimeout(context.Background(), closeGrace)
		defer cancel()
		err := s.w.Do(ctx, s.shutdown)
		switch {
		case err == nil:
			s.w.Close()
		case s.proc != 0:
			// Ending the process makes the stuck call fail, freeing the worker.
			forcedKills.Add(1)
			_ = syscall.TerminateProcess(s.proc, 1)
			s.w.Close()
		default:
			// The user's Excel is stuck; leave the worker to finish whenever
			// it answers rather than block here.
			go s.w.Close()
		}
		if s.proc != 0 {
			endProcess(s.proc)
			ownedPIDs.Delete(s.pid)
		}
	})
}

func (s *session) shutdown() error {
	if s.wb != nil {
		if s.owned {
			_ = call(s.wb, "Close", false)
		}
		s.wb.Release()
		s.wb = nil
	}
	if s.app != nil {
		if s.owned {
			_ = call(s.app, "Quit")
		}
		s.app.Release()
		s.app = nil
	}
	return nil
}

// endProcess waits for a quit Excel to exit, and terminates it if it has not
// within the grace period (an unreleased reference somewhere keeps it alive).
func endProcess(h syscall.Handle) {
	defer syscall.CloseHandle(h)
	if ev, _ := syscall.WaitForSingleObject(h, 15000); ev == syscall.WAIT_TIMEOUT {
		forcedKills.Add(1)
		_ = syscall.TerminateProcess(h, 1)
		_, _ = syscall.WaitForSingleObject(h, 5000)
	}
}
