//go:build windows

package excelcom

import (
	"fmt"
	"math"
	"syscall"
	"unsafe"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
)

var (
	oleaut32                  = syscall.NewLazyDLL("oleaut32.dll")
	procSafeArrayCreate       = oleaut32.NewProc("SafeArrayCreate")
	procSafeArrayAccessData   = oleaut32.NewProc("SafeArrayAccessData")
	procSafeArrayUnaccessData = oleaut32.NewProc("SafeArrayUnaccessData")
	procSafeArrayGetLBound    = oleaut32.NewProc("SafeArrayGetLBound")
	procSafeArrayGetUBound    = oleaut32.NewProc("SafeArrayGetUBound")
	procSafeArrayGetDim       = oleaut32.NewProc("SafeArrayGetDim")
)

const variantSize = unsafe.Sizeof(ole.VARIANT{})

// matrix is a 2-D block of VARIANTs as Excel exchanges them with Range.Value2
// and Range.Formula. SAFEARRAYs are column-major: element (r, c) sits at
// c*rows + r.
type matrix struct {
	rows, cols int
	cells      []ole.VARIANT // a view of COM memory, or a Go copy for scalars
	release    func()
}

func (m *matrix) at(r, c int) *ole.VARIANT { return &m.cells[c*m.rows+r] }

// readMatrix takes ownership of v (a Range property result) and exposes it as
// a matrix. A one-cell range yields a scalar, not an array. The caller must
// call release, after which the cells are invalid.
func readMatrix(v ole.VARIANT) (*matrix, error) {
	if v.VT&ole.VT_ARRAY == 0 {
		vv := v
		return &matrix{rows: 1, cols: 1, cells: []ole.VARIANT{vv}, release: func() { ole.VariantClear(&vv) }}, nil
	}
	if v.VT != ole.VT_ARRAY|ole.VT_VARIANT {
		ole.VariantClear(&v)
		return nil, fmt.Errorf("unexpected array type 0x%X from Excel", v.VT)
	}
	psa := uintptr(v.Val)
	dims, _, _ := procSafeArrayGetDim.Call(psa)
	rows, err := extent(psa, 1)
	if err != nil {
		ole.VariantClear(&v)
		return nil, err
	}
	cols := 1
	if dims >= 2 {
		if cols, err = extent(psa, 2); err != nil {
			ole.VariantClear(&v)
			return nil, err
		}
	}
	var data unsafe.Pointer
	if hr, _, _ := procSafeArrayAccessData.Call(psa, uintptr(unsafe.Pointer(&data))); hr != 0 {
		ole.VariantClear(&v)
		return nil, fmt.Errorf("SafeArrayAccessData: 0x%08X", hr)
	}
	cells := unsafe.Slice((*ole.VARIANT)(data), rows*cols)
	return &matrix{rows: rows, cols: cols, cells: cells, release: func() {
		procSafeArrayUnaccessData.Call(psa)
		ole.VariantClear(&v)
	}}, nil
}

func extent(psa uintptr, dim int) (int, error) {
	var lo, hi int32
	if hr, _, _ := procSafeArrayGetLBound.Call(psa, uintptr(dim), uintptr(unsafe.Pointer(&lo))); hr != 0 {
		return 0, fmt.Errorf("SafeArrayGetLBound: 0x%08X", hr)
	}
	if hr, _, _ := procSafeArrayGetUBound.Call(psa, uintptr(dim), uintptr(unsafe.Pointer(&hi))); hr != 0 {
		return 0, fmt.Errorf("SafeArrayGetUBound: 0x%08X", hr)
	}
	return int(hi - lo + 1), nil
}

// newMatrix allocates a rows×cols SAFEARRAY of VARIANTs (1-based, as Excel
// expects) for a bulk write. fill sets each element; it may store BSTRs,
// which the array then owns. The returned VARIANT must be cleared after use.
func newMatrix(rows, cols int, fill func(r, c int) (ole.VARIANT, error)) (ole.VARIANT, error) {
	bounds := [2]struct {
		elements uint32
		lbound   int32
	}{{uint32(rows), 1}, {uint32(cols), 1}}
	psa, _, _ := procSafeArrayCreate.Call(uintptr(ole.VT_VARIANT), 2, uintptr(unsafe.Pointer(&bounds[0])))
	if psa == 0 {
		return ole.VARIANT{}, fmt.Errorf("SafeArrayCreate failed for %d×%d cells", rows, cols)
	}
	arr := ole.NewVariant(ole.VT_ARRAY|ole.VT_VARIANT, int64(psa))
	var data unsafe.Pointer
	if hr, _, _ := procSafeArrayAccessData.Call(psa, uintptr(unsafe.Pointer(&data))); hr != 0 {
		ole.VariantClear(&arr)
		return ole.VARIANT{}, fmt.Errorf("SafeArrayAccessData: 0x%08X", hr)
	}
	cells := unsafe.Slice((*ole.VARIANT)(data), rows*cols)
	var fillErr error
	for c := 0; c < cols && fillErr == nil; c++ {
		for r := 0; r < rows; r++ {
			v, err := fill(r, c)
			if err != nil {
				fillErr = err
				break
			}
			cells[c*rows+r] = v
		}
	}
	procSafeArrayUnaccessData.Call(psa)
	if fillErr != nil {
		ole.VariantClear(&arr)
		return ole.VARIANT{}, fillErr
	}
	return arr, nil
}

// readStrings flattens a 1-D or 2-D array result (LinkSources, a header
// row) into strings, in reading order. An empty result gives nil.
func readStrings(v ole.VARIANT) ([]string, error) {
	if v.VT == ole.VT_EMPTY || v.VT == ole.VT_NULL {
		return nil, nil
	}
	if v.VT == ole.VT_ARRAY|ole.VT_BSTR {
		return readBSTRs(v)
	}
	m, err := readMatrix(v)
	if err != nil {
		return nil, err
	}
	defer m.release()
	out := make([]string, 0, m.rows*m.cols)
	for r := 0; r < m.rows; r++ {
		for c := 0; c < m.cols; c++ {
			out = append(out, scalarString(m.at(r, c)))
		}
	}
	return out, nil
}

// readBSTRs reads a 1-D typed string array. LinkSources returns one based at
// 1, which go-ole's ToStringArray would misread from index 0.
func readBSTRs(v ole.VARIANT) ([]string, error) {
	defer ole.VariantClear(&v)
	psa := uintptr(v.Val)
	n, err := extent(psa, 1)
	if err != nil {
		return nil, err
	}
	var data unsafe.Pointer
	if hr, _, _ := procSafeArrayAccessData.Call(psa, uintptr(unsafe.Pointer(&data))); hr != 0 {
		return nil, fmt.Errorf("SafeArrayAccessData: 0x%08X", hr)
	}
	defer procSafeArrayUnaccessData.Call(psa)
	out := make([]string, 0, n)
	for _, b := range unsafe.Slice((**uint16)(data), n) {
		if b == nil {
			out = append(out, "")
			continue
		}
		out = append(out, ole.BstrToString(b))
	}
	return out, nil
}

// cellValue converts one Value2 element to the domain's text and kind. isDate
// says whether Excel itself treats the cell as a date (Range.Value returned
// VT_DATE), so dates match the xlsx backend's number-format test.
func cellValue(v *ole.VARIANT, isDate, date1904 bool) (string, excel.Kind) {
	switch v.VT {
	case ole.VT_EMPTY, ole.VT_NULL:
		return "", excel.Empty
	case ole.VT_BSTR:
		s := scalarString(v)
		if s == "" {
			// A formula returning "" is saved as an empty value; the xlsx
			// reader reports it as Empty too.
			return "", excel.Empty
		}
		return s, excel.Text
	case ole.VT_BOOL:
		return scalarString(v), excel.Bool
	case ole.VT_ERROR:
		return errorText(uint32(v.Val)), excel.Error
	}
	f, ok := scalarFloat(v)
	if !ok {
		return "", excel.Empty
	}
	if isDate || v.VT == ole.VT_DATE {
		return excel.FormatSerialISO(f, date1904), excel.Date
	}
	return excel.FormatNumber(f), excel.Number
}

// errorText maps an Excel CVErr code (the low word of the VT_ERROR SCODE,
// e.g. 0x800A07E7 → 2023) to its literal.
func errorText(scode uint32) string {
	switch scode & 0xFFFF {
	case 2000:
		return "#NULL!"
	case 2007:
		return "#DIV/0!"
	case 2015:
		return "#VALUE!"
	case 2023:
		return "#REF!"
	case 2029:
		return "#NAME?"
	case 2036:
		return "#NUM!"
	case 2042:
		return "#N/A"
	case 2043:
		return "#GETTING_DATA"
	case 2045:
		return "#SPILL!"
	case 2046:
		return "#CONNECT!"
	case 2047:
		return "#BLOCKED!"
	case 2048:
		return "#UNKNOWN!"
	case 2049:
		return "#FIELD!"
	case 2050:
		return "#CALC!"
	}
	return fmt.Sprintf("#ERROR(%d)", scode&0xFFFF)
}

// writeVariant converts a value given to SheetEditor.Write into what
// Range.Formula should receive so that Excel stores exactly that value.
func writeVariant(v any) (ole.VARIANT, error) {
	switch x := v.(type) {
	case nil:
		return ole.NewVariant(ole.VT_EMPTY, 0), nil
	case string:
		if len(x) > 1 && x[0] == '=' {
			return toVariant(x)
		}
		return toVariant(protectText(x))
	case bool, int, int32, int64, float32, float64:
		return toVariant(x)
	case uint8, uint16, uint32, uint64, int8, int16, uint:
		f, _ := toFloat(x)
		return toVariant(f)
	}
	return ole.VARIANT{}, fmt.Errorf("cannot write a %T to a cell", v)
}

func toFloat(v any) (float64, bool) {
	switch x := v.(type) {
	case uint8:
		return float64(x), true
	case uint16:
		return float64(x), true
	case uint32:
		return float64(x), true
	case uint64:
		return float64(x), true
	case uint:
		return float64(x), true
	case int8:
		return float64(x), true
	case int16:
		return float64(x), true
	}
	return math.NaN(), false
}

// protectText prefixes an apostrophe to text Excel would otherwise parse
// into something else when entered: "00123" would become the number 123,
// "TRUE" a boolean, "1/2" a date. The apostrophe is not part of the stored
// value; it only marks the entry as text, as typing it in Excel does.
func protectText(s string) string {
	if s == "" {
		return s
	}
	switch s[0] {
	case '\'', '+', '-', '=', '@', '.', '(', '$', '#':
		return "'" + s
	}
	if excel.IsErrorValue(s) || equalFoldASCII(s, "TRUE") || equalFoldASCII(s, "FALSE") {
		return "'" + s
	}
	for i := 0; i < len(s); i++ {
		if s[i] >= '0' && s[i] <= '9' {
			return "'" + s
		}
	}
	return s
}

func equalFoldASCII(a, b string) bool {
	if len(a) != len(b) {
		return false
	}
	for i := 0; i < len(a); i++ {
		ca, cb := a[i], b[i]
		if ca >= 'a' && ca <= 'z' {
			ca -= 'a' - 'A'
		}
		if ca != cb {
			return false
		}
	}
	return true
}
