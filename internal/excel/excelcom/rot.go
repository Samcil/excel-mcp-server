//go:build windows

package excelcom

import (
	"errors"
	"fmt"
	neturl "net/url"
	"path/filepath"
	"strings"
	"syscall"
	"unsafe"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/paths"
	"office-mcp/internal/store"
)

// Every running Excel registers each open workbook in the COM Running Object
// Table under its full name, so the ROT finds a workbook in any Excel
// instance, unlike GetActiveObject, which only ever returns the first.

var (
	ole32                     = syscall.NewLazyDLL("ole32.dll")
	procGetRunningObjectTable = ole32.NewProc("GetRunningObjectTable")
	procCreateBindCtx         = ole32.NewProc("CreateBindCtx")
	procCoTaskMemFree         = ole32.NewProc("CoTaskMemFree")
)

// vtable indices of the interfaces walked below.
const (
	vtRelease          = 2
	vtROTGetObject     = 6 // IRunningObjectTable
	vtROTEnumRunning   = 9
	vtEnumNext         = 3  // IEnumMoniker
	vtMkGetDisplayName = 20 // IMoniker
)

// method returns entry index of a COM object's vtable. Callers pass it straight
// to syscall.SyscallN with every uintptr(unsafe.Pointer(&out)) conversion
// written in that call expression: only there is the pointee guaranteed to
// stay put (unsafe.Pointer rule 4). Funnelling the arguments through a helper
// would let a stack move strand them.
func method(obj unsafe.Pointer, index int) uintptr {
	return (*(**[32]uintptr)(obj))[index]
}

func release(obj unsafe.Pointer) {
	if obj != nil {
		syscall.SyscallN(method(obj, vtRelease), uintptr(obj))
	}
}

// findOpenWorkbook returns the Workbook object for path from a running Excel
// that this package did not start, or store.ErrNotOpen.
func findOpenWorkbook(path string, match store.Match) (*ole.IDispatch, error) {
	var found *ole.IDispatch
	// A matching entry whose Excel is too busy to answer means the workbook
	// is open; reporting ErrNotOpen would send the caller to the stale file.
	var busy error
	// An entry that only looks like path (see samePath) blocks an edit: it
	// may be this very file, open in Excel, so editing the file on disk
	// would race the user's session, and it may be another workbook.
	var lookalike string
	err := walkROT(func(name string, bind func() (*ole.IDispatch, error)) bool {
		if !samePath(name, path, match) {
			if match == store.Exact && samePath(name, path, store.Likely) {
				lookalike = name
			}
			return false
		}
		wb, err := bind()
		if err == nil {
			var ok bool
			if ok, err = isUsersWorkbook(wb, path, match); ok {
				found = wb
				return true
			}
			wb.Release()
		}
		if isBusy(err) || errors.Is(err, ErrBusy) {
			busy = err
		}
		return false
	})
	switch {
	case err != nil:
		return nil, err
	case found != nil:
		return found, nil
	case busy != nil:
		return nil, fmt.Errorf("%s is open in Excel, which is not answering: %w", filepath.Base(path), busy)
	case lookalike != "":
		return nil, fmt.Errorf("Excel has %s open, which may be %s, but no OneDrive sync mapping confirms it is the same file, so it was not changed in Excel or on disk; close it in Excel to edit the file, or set SHAREPOINT_SYNC_MAPPINGS", lookalike, path)
	}
	return nil, store.ErrNotOpen
}

// isUsersWorkbook confirms a ROT entry is an Excel workbook for path that
// lives in an Excel the user runs, not one of this package's private ones.
func isUsersWorkbook(wb *ole.IDispatch, path string, match store.Match) (bool, error) {
	full, err := getString(wb, "FullName")
	if err != nil || !samePath(full, path, match) {
		return false, err
	}
	app, err := getObj(wb, "Application")
	if err != nil {
		return false, err
	}
	defer app.Release()
	pid, err := processOf(app)
	if err != nil {
		return false, err
	}
	_, private := ownedPIDs.Load(pid)
	return !private, nil
}

// walkROT calls visit with each running object's display name; visit may
// call bind to get the object, and returns true to stop the walk.
func walkROT(visit func(name string, bind func() (*ole.IDispatch, error)) bool) error {
	var rot, enum, bc unsafe.Pointer
	if hr, _, _ := procGetRunningObjectTable.Call(0, uintptr(unsafe.Pointer(&rot))); hr != 0 {
		return fmt.Errorf("GetRunningObjectTable: 0x%08X", hr)
	}
	defer release(rot)
	if hr, _, _ := syscall.SyscallN(method(rot, vtROTEnumRunning), uintptr(rot), uintptr(unsafe.Pointer(&enum))); hr != 0 {
		return fmt.Errorf("IRunningObjectTable.EnumRunning: 0x%08X", hr)
	}
	defer release(enum)
	if hr, _, _ := procCreateBindCtx.Call(0, uintptr(unsafe.Pointer(&bc))); hr != 0 {
		return fmt.Errorf("CreateBindCtx: 0x%08X", hr)
	}
	defer release(bc)

	for {
		var mk unsafe.Pointer
		var fetched uint32
		if hr, _, _ := syscall.SyscallN(method(enum, vtEnumNext), uintptr(enum), 1, uintptr(unsafe.Pointer(&mk)), uintptr(unsafe.Pointer(&fetched))); hr != 0 || fetched == 0 {
			return nil
		}
		name := displayName(mk, bc)
		bind := func() (*ole.IDispatch, error) {
			var unk unsafe.Pointer
			if hr, _, _ := syscall.SyscallN(method(rot, vtROTGetObject), uintptr(rot), uintptr(mk), uintptr(unsafe.Pointer(&unk))); hr != 0 || unk == nil {
				return nil, fmt.Errorf("IRunningObjectTable.GetObject: 0x%08X", hr)
			}
			u := (*ole.IUnknown)(unk)
			defer u.Release()
			return u.QueryInterface(ole.IID_IDispatch)
		}
		stop := name != "" && visit(name, bind)
		release(mk)
		if stop {
			return nil
		}
	}
}

func displayName(mk, bc unsafe.Pointer) string {
	var p *uint16
	if hr, _, _ := syscall.SyscallN(method(mk, vtMkGetDisplayName), uintptr(mk), uintptr(bc), 0, uintptr(unsafe.Pointer(&p))); hr != 0 || p == nil {
		return ""
	}
	defer procCoTaskMemFree.Call(uintptr(unsafe.Pointer(p)))
	n := 0
	for *(*uint16)(unsafe.Add(unsafe.Pointer(p), n*2)) != 0 {
		n++
	}
	return syscall.UTF16ToString(unsafe.Slice(p, n))
}

// samePath reports whether name, a local path or the https URL Excel uses
// for a OneDrive/SharePoint file, refers to the local file path. A URL no
// sync mapping resolves matches on its last two segments only for a Likely
// match: a different workbook of the same name in a same-named folder would
// pass that, which is tolerable for a read and not for an edit.
func samePath(name, path string, match store.Match) bool {
	lower := strings.ToLower(name)
	if !strings.HasPrefix(lower, "https://") && !strings.HasPrefix(lower, "http://") {
		return strings.EqualFold(filepath.Clean(name), filepath.Clean(path))
	}
	if !strings.EqualFold(urlBase(name), filepath.Base(path)) {
		return false // cheap reject before consulting the sync mappings
	}
	if local, err := paths.Resolve(name); err == nil {
		return strings.EqualFold(filepath.Clean(local), filepath.Clean(path))
	}
	return match == store.Likely && strings.EqualFold(urlTail(name, 2), localTail(path, 2))
}

func urlSegments(u string) []string {
	if parsed, err := neturl.Parse(u); err == nil {
		u = parsed.Path
	}
	return strings.Split(strings.Trim(u, "/"), "/")
}

func urlBase(u string) string {
	segs := urlSegments(u)
	return segs[len(segs)-1]
}

func urlTail(u string, n int) string {
	segs := urlSegments(u)
	return strings.Join(segs[max(0, len(segs)-n):], "/")
}

func localTail(p string, n int) string {
	segs := strings.Split(filepath.ToSlash(filepath.Clean(p)), "/")
	return strings.Join(segs[max(0, len(segs)-n):], "/")
}
