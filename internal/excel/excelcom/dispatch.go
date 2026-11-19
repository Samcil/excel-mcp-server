//go:build windows

package excelcom

import (
	"errors"
	"fmt"
	"math"
	"runtime"
	"strings"
	"syscall"
	"time"
	"unsafe"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
)

// This file is a thin IDispatch layer. go-ole's oleutil cannot pass a raw
// VARIANT (a 2-D SAFEARRAY for bulk writes, or a "missing" optional
// argument), and it retries nothing, so calls are made here directly.
//
// Every function must run on the session's STA worker thread.

const (
	dispatchGet = ole.DISPATCH_METHOD | ole.DISPATCH_PROPERTYGET
	dispatchPut = ole.DISPATCH_PROPERTYPUT

	// en-US, so Excel coerces numbers and dates in strings the same way on
	// every machine; Range.Formula is English whatever the LCID.
	lcidEnglish = 0x0409

	hrDispException   = 0x80020009
	hrParamNotFound   = 0x80020004
	hrCallRejected    = 0x80010001
	hrServerCallRetry = 0x8001010A
	hrExcelBusy       = 0x800AC472
)

// dispidPropertyPut is a package variable, not a local, because DISPPARAMS
// carries its address as a uintptr that the garbage collector cannot track.
var dispidPropertyPut = int32(ole.DISPID_PROPERTYPUT)

// missing is passed for an optional argument that should take its default.
type missingArg struct{}

var missing = missingArg{}

type dispParams struct {
	rgvarg            uintptr
	rgdispidNamedArgs uintptr
	cArgs             uint32
	cNamedArgs        uint32
}

type excepInfo struct {
	wCode             uint16
	wReserved         uint16
	bstrSource        *uint16
	bstrDescription   *uint16
	bstrHelpFile      *uint16
	dwHelpContext     uint32
	pvReserved        uintptr
	pfnDeferredFillIn uintptr
	scode             uint32
}

// comError is a failed IDispatch call.
type comError struct {
	member string
	code   uint32 // the exception's SCODE when the call raised one, else the HRESULT
	desc   string
}

func (e *comError) Error() string {
	if e.desc != "" {
		return fmt.Sprintf("%s: %s (0x%08X)", e.member, e.desc, e.code)
	}
	return fmt.Sprintf("%s: COM error 0x%08X", e.member, e.code)
}

func comCode(err error) uint32 {
	var ce *comError
	if errors.As(err, &ce) {
		return ce.code
	}
	var oe *ole.OleError
	if errors.As(err, &oe) {
		return uint32(oe.Code())
	}
	return 0
}

// isBusy reports a call Excel refused without running: it is starting up,
// showing a dialog, or the user is editing a cell. Retrying is safe.
func isBusy(err error) bool {
	switch comCode(err) {
	case hrCallRejected, hrServerCallRetry, hrExcelBusy:
		return true
	}
	return false
}

// ErrBusy reports that Excel kept refusing calls; it is usually showing a
// dialog or the user is editing a cell.
var ErrBusy = errors.New("Excel is busy (a dialog is open or a cell is being edited); try again")

// busyBackoff keeps every pause short: the worker thread is shared, and a
// caller who gives up must not leave it asleep for long.
var busyBackoff = [...]time.Duration{20 * time.Millisecond, 50 * time.Millisecond, 100 * time.Millisecond, 200 * time.Millisecond, 400 * time.Millisecond}

func retryBusy(fn func() error) error {
	err := fn()
	for _, pause := range busyBackoff {
		if !isBusy(err) {
			return err
		}
		time.Sleep(pause)
		err = fn()
	}
	if isBusy(err) {
		return fmt.Errorf("%w: %v", ErrBusy, err)
	}
	return err
}

func dispID(d *ole.IDispatch, name string) (int32, error) {
	var id int32
	err := retryBusy(func() error {
		ids, err := d.GetIDsOfName([]string{name})
		if err != nil {
			return &comError{member: name, code: comCode(err), desc: "unknown member"}
		}
		id = ids[0]
		return nil
	})
	return id, err
}

// invoke calls a member by name. The caller owns the result and must clear it.
func invoke(d *ole.IDispatch, name string, flags uint16, args ...any) (ole.VARIANT, error) {
	if d == nil {
		return ole.VARIANT{}, fmt.Errorf("%s: object is not available", name)
	}
	id, err := dispID(d, name)
	if err != nil {
		return ole.VARIANT{}, err
	}
	return invokeID(d, id, name, flags, args...)
}

func invokeID(d *ole.IDispatch, id int32, name string, flags uint16, args ...any) (ole.VARIANT, error) {
	vargs, err := toVariants(args)
	if err != nil {
		return ole.VARIANT{}, fmt.Errorf("%s: %w", name, err)
	}
	defer freeVariants(vargs, args)

	params := &dispParams{}
	if len(vargs) > 0 {
		params.rgvarg = uintptr(unsafe.Pointer(&vargs[0]))
		params.cArgs = uint32(len(vargs))
	}
	if flags == dispatchPut {
		params.rgdispidNamedArgs = uintptr(unsafe.Pointer(&dispidPropertyPut))
		params.cNamedArgs = 1
	}
	result := &ole.VARIANT{}
	err = retryBusy(func() error {
		ole.VariantInit(result)
		ex := &excepInfo{}
		hr, _, _ := syscall.SyscallN(d.VTable().Invoke,
			uintptr(unsafe.Pointer(d)),
			uintptr(id),
			uintptr(unsafe.Pointer(ole.IID_NULL)),
			lcidEnglish,
			uintptr(flags),
			uintptr(unsafe.Pointer(params)),
			uintptr(unsafe.Pointer(result)),
			uintptr(unsafe.Pointer(ex)),
			0)
		if hr == 0 {
			return nil
		}
		return newComError(name, uint32(hr), ex)
	})
	// vargs is reachable only through params' uintptr until here.
	runtime.KeepAlive(vargs)
	if err != nil {
		return ole.VARIANT{}, err
	}
	return *result, nil
}

func newComError(name string, hr uint32, ex *excepInfo) *comError {
	e := &comError{member: name, code: hr}
	if hr == hrDispException {
		if ex.scode != 0 {
			e.code = ex.scode
		}
		if ex.bstrDescription != nil {
			e.desc = strings.TrimSpace(ole.BstrToString(ex.bstrDescription))
		}
	}
	for _, b := range []*uint16{ex.bstrSource, ex.bstrDescription, ex.bstrHelpFile} {
		if b != nil {
			ole.SysFreeString((*int16)(unsafe.Pointer(b)))
		}
	}
	return e
}

// toVariants converts Go arguments to VARIANTs in IDispatch's reversed order.
func toVariants(args []any) ([]ole.VARIANT, error) {
	if len(args) == 0 {
		return nil, nil
	}
	out := make([]ole.VARIANT, len(args))
	for i, a := range args {
		v, err := toVariant(a)
		if err != nil {
			freeVariants(out, args)
			return nil, err
		}
		out[len(args)-1-i] = v
	}
	return out, nil
}

func toVariant(a any) (ole.VARIANT, error) {
	switch v := a.(type) {
	case nil:
		return ole.NewVariant(ole.VT_EMPTY, 0), nil
	case missingArg:
		return ole.NewVariant(ole.VT_ERROR, hrParamNotFound), nil
	case bool:
		if v {
			return ole.NewVariant(ole.VT_BOOL, 0xffff), nil
		}
		return ole.NewVariant(ole.VT_BOOL, 0), nil
	case int:
		if v < math.MinInt32 || v > math.MaxInt32 {
			return ole.NewVariant(ole.VT_R8, int64(math.Float64bits(float64(v)))), nil
		}
		return ole.NewVariant(ole.VT_I4, int64(v)), nil
	case int32:
		return ole.NewVariant(ole.VT_I4, int64(v)), nil
	case int64:
		return ole.NewVariant(ole.VT_R8, int64(math.Float64bits(float64(v)))), nil
	case float64:
		return ole.NewVariant(ole.VT_R8, int64(math.Float64bits(v))), nil
	case float32:
		return ole.NewVariant(ole.VT_R8, int64(math.Float64bits(float64(v)))), nil
	case string:
		return ole.NewVariant(ole.VT_BSTR, int64(uintptr(unsafe.Pointer(ole.SysAllocStringLen(v))))), nil
	case *ole.IDispatch:
		return ole.NewVariant(ole.VT_DISPATCH, int64(uintptr(unsafe.Pointer(v)))), nil
	case ole.VARIANT:
		return v, nil
	}
	return ole.VARIANT{}, fmt.Errorf("cannot pass %T to Excel", a)
}

// freeVariants releases the strings toVariants allocated for Go string
// arguments (vs is in reversed order). VARIANTs the caller passed in, and
// IDispatch arguments, stay the caller's to free.
func freeVariants(vs []ole.VARIANT, args []any) {
	for i := range vs {
		if _, ok := args[len(args)-1-i].(string); ok && vs[i].VT == ole.VT_BSTR && vs[i].Val != 0 {
			ole.VariantClear(&vs[i])
		}
	}
}

// --- Typed accessors -------------------------------------------------------

func get(d *ole.IDispatch, name string, args ...any) (ole.VARIANT, error) {
	return invoke(d, name, dispatchGet, args...)
}

func call(d *ole.IDispatch, name string, args ...any) error {
	v, err := invoke(d, name, dispatchGet, args...)
	if err == nil {
		ole.VariantClear(&v)
	}
	return err
}

// put sets a property; the last argument is the value, any before it are
// the property's indices.
func put(d *ole.IDispatch, name string, args ...any) error {
	v, err := invoke(d, name, dispatchPut, args...)
	if err == nil {
		ole.VariantClear(&v)
	}
	return err
}

// getObj returns an object-valued member. The caller must Release it.
func getObj(d *ole.IDispatch, name string, args ...any) (*ole.IDispatch, error) {
	v, err := get(d, name, args...)
	if err != nil {
		return nil, err
	}
	return objectOf(&v, name)
}

func objectOf(v *ole.VARIANT, name string) (*ole.IDispatch, error) {
	if (v.VT == ole.VT_DISPATCH || v.VT == ole.VT_UNKNOWN) && v.Val != 0 {
		// Ownership of the reference moves from the VARIANT to the caller.
		if v.VT == ole.VT_DISPATCH {
			return v.ToIDispatch(), nil
		}
		unk := v.ToIUnknown()
		defer unk.Release()
		return unk.QueryInterface(ole.IID_IDispatch)
	}
	ole.VariantClear(v)
	return nil, fmt.Errorf("%s: no object returned", name)
}

func getString(d *ole.IDispatch, name string, args ...any) (string, error) {
	v, err := get(d, name, args...)
	if err != nil {
		return "", err
	}
	defer ole.VariantClear(&v)
	return scalarString(&v), nil
}

func getInt(d *ole.IDispatch, name string, args ...any) (int, error) {
	v, err := get(d, name, args...)
	if err != nil {
		return 0, err
	}
	defer ole.VariantClear(&v)
	f, ok := scalarFloat(&v)
	if !ok {
		return 0, fmt.Errorf("%s: not a number (VT %d)", name, v.VT)
	}
	return int(f), nil
}

func getFloat(d *ole.IDispatch, name string, args ...any) (float64, error) {
	v, err := get(d, name, args...)
	if err != nil {
		return 0, err
	}
	defer ole.VariantClear(&v)
	f, ok := scalarFloat(&v)
	if !ok {
		return 0, fmt.Errorf("%s: not a number (VT %d)", name, v.VT)
	}
	return f, nil
}

// getBool reads a boolean property; known is false when Excel reports a
// mixed state (VT_NULL), as it does for a range only partly merged.
func getBool(d *ole.IDispatch, name string, args ...any) (value, known bool, err error) {
	v, err := get(d, name, args...)
	if err != nil {
		return false, false, err
	}
	defer ole.VariantClear(&v)
	switch v.VT {
	case ole.VT_BOOL:
		return v.Val != 0, true, nil
	case ole.VT_I2, ole.VT_I4:
		return v.Val != 0, true, nil
	}
	return false, false, nil
}

// count returns a collection's Count, treating a failure as empty.
func count(d *ole.IDispatch) int {
	n, err := getInt(d, "Count")
	if err != nil {
		return 0
	}
	return n
}

// each visits items 1..Count of a collection, releasing each after fn.
func each(coll *ole.IDispatch, fn func(i int, item *ole.IDispatch) error) error {
	n := count(coll)
	for i := 1; i <= n; i++ {
		item, err := getObj(coll, "Item", i)
		if err != nil {
			return err
		}
		err = fn(i, item)
		item.Release()
		if err != nil {
			return err
		}
	}
	return nil
}

// withObj obtains an object, runs fn and releases it.
func withObj(d *ole.IDispatch, name string, args []any, fn func(*ole.IDispatch) error) error {
	o, err := getObj(d, name, args...)
	if err != nil {
		return err
	}
	defer o.Release()
	return fn(o)
}

// address returns a Range's relative A1 address ("B2:D9").
func address(rng *ole.IDispatch) (string, error) {
	return getString(rng, "Address", false, false)
}

func scalarFloat(v *ole.VARIANT) (float64, bool) {
	switch v.VT {
	case ole.VT_R8, ole.VT_DATE:
		return math.Float64frombits(uint64(v.Val)), true
	case ole.VT_R4:
		return float64(math.Float32frombits(uint32(v.Val))), true
	case ole.VT_I1:
		return float64(int8(v.Val)), true
	case ole.VT_I2:
		return float64(int16(v.Val)), true
	case ole.VT_I4, ole.VT_INT:
		return float64(int32(v.Val)), true
	case ole.VT_I8:
		return float64(v.Val), true
	case ole.VT_UI1:
		return float64(uint8(v.Val)), true
	case ole.VT_UI2:
		return float64(uint16(v.Val)), true
	case ole.VT_UI4, ole.VT_UINT:
		return float64(uint32(v.Val)), true
	case ole.VT_CY:
		return float64(v.Val) / 10000, true
	case ole.VT_BOOL:
		if v.Val != 0 {
			return 1, true
		}
		return 0, true
	}
	return 0, false
}

func scalarString(v *ole.VARIANT) string {
	switch v.VT {
	case ole.VT_EMPTY, ole.VT_NULL:
		return ""
	case ole.VT_BSTR:
		if v.Val == 0 {
			return ""
		}
		return v.ToString()
	case ole.VT_BOOL:
		if v.Val != 0 {
			return "TRUE"
		}
		return "FALSE"
	case ole.VT_ERROR:
		return errorText(uint32(v.Val))
	}
	if f, ok := scalarFloat(v); ok {
		return excel.FormatNumber(f)
	}
	return ""
}
