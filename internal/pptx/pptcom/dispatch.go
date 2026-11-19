//go:build windows

package pptcom

import (
	"fmt"
	"strconv"
	"time"
	"unsafe"

	ole "github.com/go-ole/go-ole"
	"github.com/go-ole/go-ole/oleutil"
	"golang.org/x/sys/windows"
)

const (
	msoTrue  = -1
	msoFalse = 0
)

// scope collects the COM objects obtained during one operation and releases
// them together, so no early return can leak a reference.
type scope struct{ objs []*ole.IDispatch }

func (s *scope) keep(v *ole.VARIANT, name string) (*ole.IDispatch, error) {
	o := v.ToIDispatch()
	if o == nil {
		v.Clear()
		return nil, fmt.Errorf("%s returned no object", name)
	}
	s.objs = append(s.objs, o)
	return o, nil
}

// obj reads a property holding an object.
func (s *scope) obj(d *ole.IDispatch, name string, args ...any) (*ole.IDispatch, error) {
	if d == nil {
		return nil, fmt.Errorf("%s: no parent object", name)
	}
	v, err := oleutil.GetProperty(d, name, args...)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", name, err)
	}
	return s.keep(v, name)
}

// call invokes a method returning an object.
func (s *scope) call(d *ole.IDispatch, name string, args ...any) (*ole.IDispatch, error) {
	if d == nil {
		return nil, fmt.Errorf("%s: no parent object", name)
	}
	v, err := oleutil.CallMethod(d, name, args...)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", name, err)
	}
	return s.keep(v, name)
}

func (s *scope) release() {
	for i := len(s.objs) - 1; i >= 0; i-- {
		s.objs[i].Release()
	}
	s.objs = nil
}

// value reads a scalar property; nil when it cannot be read. Arrays come back
// as []any.
func value(d *ole.IDispatch, name string, args ...any) any {
	if d == nil {
		return nil
	}
	v, err := oleutil.GetProperty(d, name, args...)
	if err != nil {
		return nil
	}
	return scalar(v)
}

// methodValue is value for members PowerPoint exposes as methods, such as
// SectionProperties.Name(index).
func methodValue(d *ole.IDispatch, name string, args ...any) any {
	if d == nil {
		return nil
	}
	v, err := oleutil.CallMethod(d, name, args...)
	if err != nil {
		return nil
	}
	return scalar(v)
}

func scalar(v *ole.VARIANT) any {
	defer v.Clear()
	if v.VT&ole.VT_ARRAY != 0 {
		return arrayValues(v)
	}
	if v.VT == ole.VT_DISPATCH || v.VT == ole.VT_UNKNOWN {
		return nil
	}
	return v.Value()
}

var (
	oleaut32       = windows.NewLazySystemDLL("oleaut32.dll")
	procLBound     = oleaut32.NewProc("SafeArrayGetLBound")
	procUBound     = oleaut32.NewProc("SafeArrayGetUBound")
	procGetElement = oleaut32.NewProc("SafeArrayGetElement")
)

// arrayValues flattens a one-dimensional SAFEARRAY. go-ole's ToValueArray
// assumes a lower bound of 0, but PowerPoint's chart arrays start at 1, which
// would shift every value by one and drop the last.
func arrayValues(v *ole.VARIANT) []any {
	sa := uintptr(v.Val)
	if sa == 0 {
		return nil
	}
	var lo, hi int32
	if r, _, _ := procLBound.Call(sa, 1, uintptr(unsafe.Pointer(&lo))); r != 0 {
		return nil
	}
	if r, _, _ := procUBound.Call(sa, 1, uintptr(unsafe.Pointer(&hi))); r != 0 {
		return nil
	}
	elem := v.VT &^ ole.VT_ARRAY &^ ole.VT_BYREF
	out := make([]any, 0, max(0, int(hi-lo+1)))
	for i := lo; i <= hi; i++ {
		idx := i
		get := func(p unsafe.Pointer) bool {
			r, _, _ := procGetElement.Call(sa, uintptr(unsafe.Pointer(&idx)), uintptr(p))
			return r == 0
		}
		var x any
		switch elem {
		case ole.VT_VARIANT:
			var e ole.VARIANT
			if get(unsafe.Pointer(&e)) {
				if e.VT != ole.VT_DISPATCH && e.VT != ole.VT_UNKNOWN {
					x = e.Value()
				}
				e.Clear()
			}
		case ole.VT_R8:
			var f float64
			if get(unsafe.Pointer(&f)) {
				x = f
			}
		case ole.VT_R4:
			var f float32
			if get(unsafe.Pointer(&f)) {
				x = f
			}
		case ole.VT_I4:
			var n int32
			if get(unsafe.Pointer(&n)) {
				x = n
			}
		case ole.VT_BSTR:
			var b *int16
			if get(unsafe.Pointer(&b)) && b != nil {
				x = ole.BstrToString((*uint16)(unsafe.Pointer(b)))
				_ = ole.SysFreeString(b)
			}
		}
		out = append(out, x)
	}
	return out
}

func text(d *ole.IDispatch, name string, args ...any) string {
	return format(value(d, name, args...))
}

func number(d *ole.IDispatch, name string, args ...any) float64 {
	f, _ := toFloat(value(d, name, args...))
	return f
}

func integer(d *ole.IDispatch, name string, args ...any) int {
	return int(number(d, name, args...))
}

// truth reads a Boolean or an msoTriState (msoTrue is -1).
func truth(d *ole.IDispatch, name string, args ...any) bool {
	switch v := value(d, name, args...).(type) {
	case bool:
		return v
	default:
		f, ok := toFloat(v)
		return ok && f != 0
	}
}

// count returns the Count of d's collection property name, or of d itself
// when name is "".
func count(d *ole.IDispatch, name string) int {
	if name == "" {
		return integer(d, "Count")
	}
	s := &scope{}
	defer s.release()
	c, err := s.obj(d, name)
	if err != nil {
		return 0
	}
	return integer(c, "Count")
}

func toFloatOr0(v any) float64 {
	f, _ := toFloat(v)
	return f
}

func toFloat(v any) (float64, bool) {
	switch x := v.(type) {
	case float64:
		return x, true
	case float32:
		return float64(x), true
	case int8:
		return float64(x), true
	case int16:
		return float64(x), true
	case int32:
		return float64(x), true
	case int64:
		return float64(x), true
	case int:
		return float64(x), true
	case uint8:
		return float64(x), true
	case uint16:
		return float64(x), true
	case uint32:
		return float64(x), true
	case uint64:
		return float64(x), true
	}
	return 0, false
}

// format renders a COM value as text: numbers in shortest form, dates as
// ISO-8601, nothing as "".
func format(v any) string {
	switch x := v.(type) {
	case nil:
		return ""
	case string:
		return x
	case bool:
		return strconv.FormatBool(x)
	case float32:
		return strconv.FormatFloat(float64(x), 'f', -1, 32)
	case time.Time:
		if x.IsZero() {
			return ""
		}
		return x.Format("2006-01-02T15:04:05")
	}
	if f, ok := toFloat(v); ok {
		return strconv.FormatFloat(f, 'f', -1, 64)
	}
	return fmt.Sprint(v)
}
