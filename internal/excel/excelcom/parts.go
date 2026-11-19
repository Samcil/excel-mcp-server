//go:build windows

package excelcom

import (
	"archive/zip"
	"context"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	ole "github.com/go-ole/go-ole"
	"office-mcp/internal/excel"
	"office-mcp/internal/ooxml"
)

// VBA and charts are read from the file's package rather than through Excel:
// the VBA object model needs "Trust access to the VBA project" switched on,
// and the package gives the same chart description as the xlsx backend. Both
// reflect the file as last saved, not unsaved changes in an attached Excel.

// VBA extracts module source from the saved file. Only the VBA project part is
// decompressed, so a 260 MB .xlsb costs a zip directory read and one part.
func (w *Workbook) VBA(ctx context.Context) (map[string]string, error) {
	if strings.EqualFold(filepath.Ext(w.s.path), ".xls") {
		return nil, fmt.Errorf("VBA in legacy .xls files: %w", excel.ErrUnsupported)
	}
	data, err := zipPart(w.s.path, "xl/vbaProject.bin")
	if err != nil {
		return nil, err
	}
	if data == nil {
		return nil, ooxml.ErrNoVBA
	}
	return ooxml.VBAFromCFB(data)
}

// zipPart reads one part of the package at path, or nil if it is absent.
func zipPart(path, name string) ([]byte, error) {
	f, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer f.Close()
	info, err := f.Stat()
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(f, info.Size())
	if err != nil {
		return nil, fmt.Errorf("%s is not a zip-based workbook: %w", filepath.Base(path), err)
	}
	for _, zf := range zr.File {
		if strings.EqualFold(strings.ReplaceAll(zf.Name, `\`, "/"), name) {
			rc, err := zf.Open()
			if err != nil {
				return nil, err
			}
			defer rc.Close()
			return io.ReadAll(rc)
		}
	}
	return nil, nil
}

// Charts lists the workbook's charts. XML workbooks are read from the package;
// .xlsb keeps its sheet list in binary records the package reader does not
// parse, so there Excel is asked instead.
func (w *Workbook) Charts(ctx context.Context) ([]excel.Chart, error) {
	switch strings.ToLower(filepath.Ext(w.s.path)) {
	case ".xlsx", ".xlsm", ".xltx", ".xltm":
		pkg, err := ooxml.Open(w.s.path)
		if err != nil {
			return nil, err
		}
		return pkg.Charts()
	}
	var out []excel.Chart
	err := w.s.do(ctx, func() error {
		var err error
		out, err = w.comCharts()
		return err
	})
	return out, err
}

func (w *Workbook) comCharts() ([]excel.Chart, error) {
	chartSheets, err := w.chartSheetNames()
	if err != nil {
		return nil, err
	}
	var out []excel.Chart
	err = withObj(w.s.wb, "Sheets", nil, func(sheets *ole.IDispatch) error {
		return each(sheets, func(_ int, sh *ole.IDispatch) error {
			name, err := getString(sh, "Name")
			if err != nil {
				return err
			}
			if chartSheets[name] {
				c := describeChart(sh)
				c.Sheet, c.OnChartSheet, c.Index = name, true, 1
				out = append(out, c)
				return nil
			}
			return withObj(sh, "ChartObjects", nil, func(objects *ole.IDispatch) error {
				return each(objects, func(i int, co *ole.IDispatch) error {
					return withObj(co, "Chart", nil, func(ch *ole.IDispatch) error {
						c := describeChart(ch)
						c.Sheet, c.Index = name, i
						c.Anchor = objectAnchor(co)
						out = append(out, c)
						return nil
					})
				})
			})
		})
	})
	return out, err
}

func objectAnchor(co *ole.IDispatch) excel.Rect {
	var corners [2]string
	for i, prop := range []string{"TopLeftCell", "BottomRightCell"} {
		_ = withObj(co, prop, nil, func(c *ole.IDispatch) error {
			corners[i], _ = address(c)
			return nil
		})
	}
	r, err := excel.ParseRect(corners[0] + ":" + corners[1])
	if err != nil {
		return excel.Rect{}
	}
	return r
}

// Excel's XlAxisType and XlAxisGroup values.
const (
	xlCategory  = 1
	xlValue     = 2
	xlPrimary   = 1
	xlSecondary = 2
)

func describeChart(ch *ole.IDispatch) excel.Chart {
	var c excel.Chart
	if has, _, _ := getBool(ch, "HasTitle"); has {
		_ = withObj(ch, "ChartTitle", nil, func(t *ole.IDispatch) error {
			c.Title, _ = getString(t, "Text")
			return nil
		})
	}
	c.XAxisTitle = axisTitle(ch, xlCategory, xlPrimary)
	c.YAxisTitle = axisTitle(ch, xlValue, xlPrimary)
	c.Y2AxisTitle = axisTitle(ch, xlValue, xlSecondary)
	_ = withObj(ch, "SeriesCollection", nil, func(list *ole.IDispatch) error {
		return each(list, func(_ int, s *ole.IDispatch) error {
			kind, _ := getInt(s, "ChartType")
			family := chartFamily(kind)
			c.Type = joinType(c.Type, family)
			formula, _ := getString(s, "Formula")
			series := seriesFromFormula(formula, family == "scatter" || family == "bubble")
			series.Name, _ = getString(s, "Name")
			c.Series = append(c.Series, series)
			return nil
		})
	})
	if c.Type == "" {
		kind, _ := getInt(ch, "ChartType")
		c.Type = chartFamily(kind)
	}
	return c
}

func axisTitle(ch *ole.IDispatch, axisType, group int) string {
	var title string
	_ = withObj(ch, "Axes", []any{axisType, group}, func(ax *ole.IDispatch) error {
		if has, _, _ := getBool(ax, "HasTitle"); has {
			return withObj(ax, "AxisTitle", nil, func(t *ole.IDispatch) error {
				title, _ = getString(t, "Text")
				return nil
			})
		}
		return nil
	})
	return title
}

// joinType names a combo chart "bar+line", as the package reader does.
func joinType(existing, next string) string {
	switch {
	case existing == "":
		return next
	case strings.Contains(existing, next):
		return existing
	}
	return existing + "+" + next
}

// chartFamily maps an XlChartType to the package reader's chart type names.
func chartFamily(t int) string {
	switch t {
	case 51, 52, 53:
		return "column"
	case 57, 58, 59:
		return "bar"
	case -4100, 54, 55, 56, 92, 93, 94, 95, 99, 100, 101, 102, 106, 107, 108, 109:
		return "column3D"
	case 60, 61, 62, 96, 97, 98, 103, 104, 105, 110, 111, 112:
		return "bar3D"
	case 4, 63, 64, 65, 66, 67:
		return "line"
	case -4101:
		return "line3D"
	case 5, 68, 69, 71:
		return "pie"
	case -4102, 70:
		return "pie3D"
	case -4120, 80:
		return "doughnut"
	case 1, 76, 77:
		return "area"
	case -4098, 78, 79:
		return "area3D"
	case -4169, 72, 73, 74, 75:
		return "scatter"
	case 15, 87:
		return "bubble"
	case -4151, 81, 82:
		return "radar"
	case 88, 89, 90, 91:
		return "stock"
	case 83, 84:
		return "surface3D"
	case 85, 86:
		return "surface"
	}
	return fmt.Sprintf("type %d", t)
}

// seriesFromFormula reads the ranges out of a series formula,
// =SERIES(name, categories or x, values or y, order[, bubble sizes]).
func seriesFromFormula(formula string, xy bool) excel.ChartSeries {
	var s excel.ChartSeries
	body, ok := strings.CutPrefix(strings.TrimSpace(formula), "=SERIES(")
	if !ok {
		return s
	}
	args := splitArgs(strings.TrimSuffix(body, ")"))
	arg := func(i int) string {
		if i < len(args) {
			return strings.TrimSpace(args[i])
		}
		return ""
	}
	if name := arg(0); name != "" && !strings.HasPrefix(name, `"`) {
		s.NameRef = name
	}
	if xy {
		s.XValuesRef = arg(1)
	} else {
		s.CategoriesRef = arg(1)
	}
	s.ValuesRef = arg(2)
	s.BubbleSizeRef = arg(4)
	return s
}

// splitArgs splits at commas outside quotes and brackets.
func splitArgs(s string) []string {
	var out []string
	depth, start := 0, 0
	var quote byte
	for i := 0; i < len(s); i++ {
		c := s[i]
		switch {
		case quote != 0:
			if c == quote {
				quote = 0
			}
		case c == '\'' || c == '"':
			quote = c
		case c == '(' || c == '{':
			depth++
		case c == ')' || c == '}':
			depth--
		case c == ',' && depth == 0:
			out = append(out, s[start:i])
			start = i + 1
		}
	}
	return append(out, s[start:])
}
