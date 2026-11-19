package excel

// Chart describes one chart embedded in a workbook.
type Chart struct {
	// Sheet is the sheet the chart sits on.
	Sheet string
	// OnChartSheet is true when the chart fills its own chart sheet.
	OnChartSheet bool
	// Index is the 1-based position of the chart within its sheet.
	Index  int
	Title  string
	Type   string // human-readable: "line", "bar", "scatter", ...
	Series []ChartSeries
	// XAxisTitle, YAxisTitle and Y2AxisTitle are empty when absent.
	XAxisTitle, YAxisTitle, Y2AxisTitle string
	// Anchor is the cell range the chart is drawn over, when known.
	Anchor Rect
}

// ChartSeries is one data series and the cell ranges it plots.
type ChartSeries struct {
	Name          string // literal text, or the text of NameRef
	NameRef       string // e.g. "Sheet1!$B$1"
	CategoriesRef string // category (X) axis range
	ValuesRef     string // value (Y) axis range
	XValuesRef    string // scatter and bubble charts
	BubbleSizeRef string // bubble charts
}

// Appearance is everything needed to draw a range as a person sees it in
// Excel, apart from the cell text (which comes from Sheet.Read with Display).
//
// Cell formats are interned: Formats holds each distinct format once and
// Styles holds, per cell in row-major order, an index into it. Whole columns
// usually share one format, so this is far smaller than a format per cell.
type Appearance struct {
	Rect Rect
	// ColWidths are in Excel character units, one per column of Rect; 0 means
	// the column is hidden.
	ColWidths []float64
	// RowHeights are in points, one per row of Rect; 0 means hidden.
	RowHeights []float64
	Styles     []uint32
	Formats    []CellFormat // Formats[0] is the workbook default
	Merges     []Rect
	// FrozenRows and FrozenCols are the panes frozen at the top and left.
	FrozenRows, FrozenCols int
	// ShowGridlines mirrors the sheet's view setting.
	ShowGridlines bool
}

// FormatAt returns the format of the cell at absolute (col, row).
func (a *Appearance) FormatAt(col, row int) *CellFormat {
	i := (row-a.Rect.Row1)*a.Rect.Cols() + (col - a.Rect.Col1)
	return &a.Formats[a.Styles[i]]
}

// CellFormat is the visual format of a cell, reduced to what a renderer needs.
// Colours are "#RRGGBB"; "" means none or the default.
type CellFormat struct {
	Fill      string
	FontName  string
	FontSize  float64 // points
	FontColor string
	Bold      bool
	Italic    bool
	Underline bool
	Strike    bool
	// HAlign is "general", "left", "center", "right", "fill" or "justify";
	// "general" aligns numbers right and text left, as Excel does.
	HAlign string
	// VAlign is "top", "center" or "bottom".
	VAlign string
	Wrap   bool
	Indent int
	// Borders are left, top, right, bottom.
	Borders [4]Edge
}

// Edge is one side of a cell border.
type Edge struct {
	// Style is an Excel border style name ("thin", "medium", "thick",
	// "dashed", "dotted", "double", "hair", ...) or "" for none.
	Style string
	Color string
}
