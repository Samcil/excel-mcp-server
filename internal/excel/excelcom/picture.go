//go:build windows

package excelcom

import (
	"bytes"
	"context"
	"fmt"
	"image/png"
	"os"
	"path/filepath"
	"sync"
	"syscall"
	"time"
	"unsafe"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
)

// Picture renders r exactly as Excel draws it, as PNG.
//
// Excel has no direct "range to image" call, so the range is copied as a
// picture, pasted into a temporary chart the same size, and the chart is
// exported. That route needs the clipboard. Clipboard use is serialised
// across the process, and text the user had on the clipboard is put back
// afterwards; any other clipboard content (an image, rich cell data) is
// replaced and not restored. For an attached workbook the temporary chart is
// deleted and the workbook's "unsaved changes" flag is restored, so the user
// is not prompted to save a change they never made. If Excel draws nothing
// (it does not draw into a chart that was never active in a hidden or fresh
// window) the sheet and chart are activated for a second attempt, and the
// user's active sheet and selection are put back afterwards.
func (sh *Sheet) Picture(ctx context.Context, r excel.Rect) ([]byte, error) {
	if r.IsZero() {
		return nil, fmt.Errorf("no range to render")
	}
	dir, err := os.MkdirTemp("", "office-mcp-picture-")
	if err != nil {
		return nil, err
	}
	defer os.RemoveAll(dir)
	out := filepath.Join(dir, "range.png")

	err = sh.with(ctx, func(ws *ole.IDispatch) error {
		clipboardMu.Lock()
		defer clipboardMu.Unlock()
		// A clipboard that cannot be read now has unknown content, which is
		// then left alone rather than wiped.
		if text, hasText, readable := clipboardText(); readable {
			defer restoreClipboard(text, hasText)
		}
		return sh.renderToFile(ws, r, out)
	})
	if err != nil {
		return nil, err
	}
	png, err := os.ReadFile(out)
	if err != nil {
		return nil, fmt.Errorf("Excel did not export the picture: %w", err)
	}
	if !bytes.HasPrefix(png, []byte("\x89PNG\r\n\x1a\n")) {
		return nil, fmt.Errorf("Excel exported something other than a PNG")
	}
	return png, nil
}

const (
	xlScreen  = 1
	xlPicture = -4147
	xlNone    = -4142
)

func (sh *Sheet) renderToFile(ws *ole.IDispatch, r excel.Rect, out string) error {
	app, wb := sh.s.app, sh.s.wb
	if saved, known, _ := getBool(wb, "Saved"); known {
		defer put(wb, "Saved", saved)
	}
	if sh.s.owned {
		// A private Excel runs with drawing off; the copy would be blank.
		if err := put(app, "ScreenUpdating", true); err != nil {
			return err
		}
		defer put(app, "ScreenUpdating", false)
		// Nobody sees a private Excel, so activating is harmless, and the
		// first paste into a fresh instance's chart is otherwise blank.
		_ = call(ws, "Activate")
	}
	return withRange(ws, r.String(), func(rng *ole.IDispatch) error {
		var box [4]float64
		for i, p := range []string{"Left", "Top", "Width", "Height"} {
			v, err := getFloat(rng, p)
			if err != nil {
				return err
			}
			box[i] = v
		}
		if err := call(rng, "CopyPicture", xlScreen, xlPicture); err != nil {
			return fmt.Errorf("copy the range as a picture: %w", err)
		}
		defer put(app, "CutCopyMode", false)
		if err := sh.pasteAndExport(ws, box, out, sh.s.owned); err != nil {
			return err
		}
		if !blankPNG(out) {
			return nil
		}
		// Excel draws nothing into a chart that was never active when its
		// window is hidden or freshly started. Retry with the chart activated,
		// then put the user's view back as it was.
		if !sh.s.owned {
			defer keepView(app)()
			_ = call(ws, "Activate")
		}
		return sh.pasteAndExport(ws, box, out, true)
	})
}

// pasteAndExport pastes the clipboard picture into a temporary chart the size
// of the range and exports that chart as PNG.
func (sh *Sheet) pasteAndExport(ws *ole.IDispatch, box [4]float64, out string, activate bool) error {
	return withObj(ws, "ChartObjects", nil, func(objects *ole.IDispatch) error {
		holder, err := getObj(objects, "Add", box[0], box[1], box[2], box[3])
		if err != nil {
			return fmt.Errorf("add a temporary chart (is the sheet protected?): %w", err)
		}
		defer holder.Release()
		defer call(holder, "Delete")
		if activate {
			_ = call(holder, "Activate")
		}
		return withObj(holder, "Chart", nil, func(ch *ole.IDispatch) error {
			_ = withObj(ch, "ChartArea", nil, func(area *ole.IDispatch) error {
				return withObj(area, "Border", nil, func(b *ole.IDispatch) error { return put(b, "LineStyle", xlNone) })
			})
			if err := call(ch, "Paste"); err != nil {
				return fmt.Errorf("paste the picture: %w", err)
			}
			if err := call(ch, "Export", out, "PNG"); err != nil {
				return fmt.Errorf("export the picture: %w", err)
			}
			return nil
		})
	})
}

// keepView records the active sheet and selection, and returns a function
// that restores them.
func keepView(app *ole.IDispatch) func() {
	sheet, _ := getObj(app, "ActiveSheet")
	selection, _ := getObj(app, "Selection")
	return func() {
		if sheet != nil {
			_ = call(sheet, "Activate")
			sheet.Release()
		}
		if selection != nil {
			_ = call(selection, "Select")
			selection.Release()
		}
	}
}

// blankPNG reports an image of a single colour, which is what Excel exports
// when it failed to draw the pasted picture.
func blankPNG(path string) bool {
	f, err := os.Open(path)
	if err != nil {
		return false
	}
	defer f.Close()
	img, err := png.Decode(f)
	if err != nil {
		return false
	}
	b := img.Bounds()
	first := img.At(b.Min.X, b.Min.Y)
	r0, g0, b0, a0 := first.RGBA()
	for y := b.Min.Y; y < b.Max.Y; y++ {
		for x := b.Min.X; x < b.Max.X; x++ {
			r, g, bl, a := img.At(x, y).RGBA()
			if r != r0 || g != g0 || bl != b0 || a != a0 {
				return false
			}
		}
	}
	return true
}

// --- Clipboard --------------------------------------------------------------

// clipboardMu serialises every use of the clipboard in this process, so two
// pictures rendered at once cannot paste each other's image.
var clipboardMu sync.Mutex

var (
	kernel32                       = syscall.NewLazyDLL("kernel32.dll")
	procGlobalAlloc                = kernel32.NewProc("GlobalAlloc")
	procGlobalFree                 = kernel32.NewProc("GlobalFree")
	procGlobalLock                 = kernel32.NewProc("GlobalLock")
	procGlobalUnlock               = kernel32.NewProc("GlobalUnlock")
	procOpenClipboard              = user32.NewProc("OpenClipboard")
	procCloseClipboard             = user32.NewProc("CloseClipboard")
	procEmptyClipboard             = user32.NewProc("EmptyClipboard")
	procGetClipboardData           = user32.NewProc("GetClipboardData")
	procSetClipboardData           = user32.NewProc("SetClipboardData")
	procIsClipboardFormatAvailable = user32.NewProc("IsClipboardFormatAvailable")
)

const (
	cfUnicodeText = 13
	gmemMoveable  = 0x0002
)

// openClipboard retries briefly: another program may hold it for a moment.
func openClipboard() bool {
	for i := 0; i < 10; i++ {
		if ok, _, _ := procOpenClipboard.Call(0); ok != 0 {
			return true
		}
		time.Sleep(20 * time.Millisecond)
	}
	return false
}

// clipboardText returns the clipboard's text, whether it had any, and whether
// the clipboard could be read at all.
func clipboardText() (text string, hasText, readable bool) {
	if !openClipboard() {
		return "", false, false
	}
	defer procCloseClipboard.Call()
	if ok, _, _ := procIsClipboardFormatAvailable.Call(cfUnicodeText); ok == 0 {
		return "", false, true
	}
	h, _, _ := procGetClipboardData.Call(cfUnicodeText)
	if h == 0 {
		return "", false, false
	}
	p, _, _ := procGlobalLock.Call(h)
	if p == 0 {
		return "", false, false
	}
	defer procGlobalUnlock.Call(h)
	return utf16PtrToString(p), true, true
}

// memory turns an address returned by a Win32 call into a pointer. The memory
// is the system's, not Go's; reinterpreting the variable (rather than
// converting the integer) keeps vet's unsafeptr check meaningful elsewhere.
func memory(addr uintptr) unsafe.Pointer { return *(*unsafe.Pointer)(unsafe.Pointer(&addr)) }

func utf16PtrToString(p uintptr) string {
	ptr := (*uint16)(memory(p))
	n := 0
	for *(*uint16)(unsafe.Add(unsafe.Pointer(ptr), n*2)) != 0 {
		n++
	}
	return syscall.UTF16ToString(unsafe.Slice(ptr, n))
}

// restoreClipboard puts back the user's text, or leaves the clipboard empty
// when there was none, so the temporary picture never lingers there.
func restoreClipboard(text string, hadText bool) {
	if !openClipboard() {
		return
	}
	defer procCloseClipboard.Call()
	procEmptyClipboard.Call()
	if !hadText {
		return
	}
	u, err := syscall.UTF16FromString(text)
	if err != nil {
		return
	}
	size := uintptr(len(u) * 2)
	h, _, _ := procGlobalAlloc.Call(gmemMoveable, size)
	if h == 0 {
		return
	}
	p, _, _ := procGlobalLock.Call(h)
	if p == 0 {
		procGlobalFree.Call(h)
		return
	}
	copy(unsafe.Slice((*uint16)(memory(p)), len(u)), u)
	procGlobalUnlock.Call(h)
	if ok, _, _ := procSetClipboardData.Call(cfUnicodeText, h); ok == 0 {
		procGlobalFree.Call(h) // ownership passes to the system only on success
	}
}
