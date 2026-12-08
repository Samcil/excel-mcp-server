package excel

import (
	"context"
	"errors"
)

// ErrUnsupported reports that a backend cannot perform an operation, as
// opposed to having performed it and found nothing. Callers must surface it:
// an empty result from an unsupported operation is not evidence of absence.
var ErrUnsupported = errors.New("not supported by this backend")

// ErrNotFound reports that a named sheet, name or table does not exist.
var ErrNotFound = errors.New("not found")

// Workbook is the read-only core every backend provides. Further abilities are
// separate interfaces (below) that a backend implements only when it can;
// callers discover them with a type assertion or the As helpers. Keeping the
// core this small is what lets a pure-Go backend and an Excel-automation
// backend sit behind one API without either faking the other's features.
//
// Implementations are not safe for concurrent use; the store serialises access
// per workbook.
type Workbook interface {
	// Path is the absolute path of the file on disk.
	Path() string
	// Backend names the implementation, e.g. "xlsx" or "excel".
	Backend() string
	// Sheets lists every sheet, hidden ones included, in tab order.
	Sheets(ctx context.Context) ([]SheetInfo, error)
	// Sheet returns the named sheet, or an error wrapping ErrNotFound.
	Sheet(ctx context.Context, name string) (Sheet, error)
	// Names lists defined names (named ranges and named formulas).
	Names(ctx context.Context) ([]DefinedName, error)
}

// Sheet is the read-only core of one worksheet.
type Sheet interface {
	Name() string
	// UsedRange is the smallest rectangle holding every non-empty cell; zero
	// for an empty sheet.
	UsedRange(ctx context.Context) (Rect, error)
	// Read fills the parts of each cell selected by want, in one pass.
	Read(ctx context.Context, r Rect, want Want) (*Grid, error)
}

// --- Optional workbook capabilities --------------------------------------

// MetadataReader reports workbook-scope facts: protection, external links,
// slicers.
type MetadataReader interface {
	Metadata(ctx context.Context) (*WorkbookMetadata, error)
}

// VBAReader returns VBA source keyed by component name ("Module1",
// "ThisWorkbook").
type VBAReader interface {
	VBA(ctx context.Context) (map[string]string, error)
}

// ChartReader lists the charts embedded in the workbook.
type ChartReader interface {
	Charts(ctx context.Context) ([]Chart, error)
}

// WorkbookEditor changes workbook structure. Changes reach disk only on Save.
type WorkbookEditor interface {
	// AddSheet inserts an empty sheet before the sheet named before, or at
	// the end when before is "".
	AddSheet(ctx context.Context, name, before string) error
	CopySheet(ctx context.Context, src, dst string) error
	RenameSheet(ctx context.Context, from, to string) error
	// MoveSheet moves a sheet to a 1-based tab position.
	MoveSheet(ctx context.Context, name string, position int) error
	SetVisibility(ctx context.Context, name string, v Visibility) error
	DeleteSheet(ctx context.Context, name string) error
	// SetName creates a defined name, or repoints an existing one only when
	// replace is true, so a name other formulas rely on is never rebound by
	// accident. An empty Scope means workbook scope.
	SetName(ctx context.Context, n DefinedName, replace bool) error
	DeleteName(ctx context.Context, name, scope string) error
	Save(ctx context.Context) error
}

// ConcurrentReader is implemented by workbooks whose sheets may be read from
// several goroutines at once. Callers read sheets one at a time otherwise.
type ConcurrentReader interface {
	ConcurrentReads() bool
}

// Memoizer caches results derived from a workbook for as long as it stays
// open, so repeating an analysis of an unchanged file costs nothing. The
// store reopens the workbook, and so drops the cache, when the file changes.
// compute runs at most once per key; concurrent callers of one key wait for
// it. A failed computation is not cached.
type Memoizer interface {
	Memo(key string, compute func() (any, error)) (any, error)
}

// --- Optional sheet capabilities -----------------------------------------

// FeatureReader reports a sheet's non-value features: merges, comments,
// hyperlinks, validation, conditional formats, pictures, panes, protection.
type FeatureReader interface {
	Features(ctx context.Context) (*SheetFeatures, error)
}

// AppearanceReader reports how a range looks, for rendering it as a picture.
type AppearanceReader interface {
	Appearance(ctx context.Context, r Rect) (*Appearance, error)
}

// PictureTaker renders a range exactly as the spreadsheet application draws
// it. Only an automation backend with a real Excel can do this.
type PictureTaker interface {
	Picture(ctx context.Context, r Rect) (png []byte, err error)
}

// SheetEditor changes a sheet's cells, layout and objects.
type SheetEditor interface {
	// Write sets a block of cells whose top-left corner is (col, row). A string
	// starting with "=" is a formula; nil clears the cell.
	Write(ctx context.Context, col, row int, values [][]any) error
	// Clear empties r. With formats false only contents are cleared.
	Clear(ctx context.Context, r Rect, formats bool) error
	InsertRows(ctx context.Context, at, count int) error
	DeleteRows(ctx context.Context, at, count int) error
	InsertCols(ctx context.Context, at, count int) error
	DeleteCols(ctx context.Context, at, count int) error
	// ReplaceFormulas calls edit for every formula in r and writes back each
	// one it changes, returning the cells changed.
	ReplaceFormulas(ctx context.Context, r Rect, edit func(formula string) (string, bool)) ([]string, error)
	// SetStyle overlays s on every cell of r: the parts s sets replace the
	// cell's own, the rest of each cell's format is kept.
	SetStyle(ctx context.Context, r Rect, s *CellStyle) error
	// SetColumnWidth sets columns col1..col2 to width characters.
	SetColumnWidth(ctx context.Context, col1, col2 int, width float64) error
	// SetRowHeight sets rows row1..row2 to height points.
	SetRowHeight(ctx context.Context, row1, row2 int, height float64) error
	AddTable(ctx context.Context, r Rect, name string) error
	DeleteTable(ctx context.Context, name string) error
}

// TableResizer moves a table's last row, keeping its header row, columns,
// style and every other table setting.
type TableResizer interface {
	ResizeTable(ctx context.Context, name string, r Rect) error
}

// ValidationSpec describes a cell data validation rule to apply.
type ValidationSpec struct {
	Type     string   // list, whole, decimal, date, textLength, custom
	Operator string   // between, notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual
	Values   []string // dropdown items for Type="list" (or formula1/formula2 otherwise)
	Formula1 string
	Formula2 string
	Prompt   string
	ErrorMsg string
}

// ChartSeriesSpec describes one data series in a new chart.
type ChartSeriesSpec struct {
	Name       string // optional series name or cell ref (e.g. "Projection!$B$1")
	Categories string // optional category axis range (e.g. "Projection!$A$2:$A$11")
	Values     string // required values range (e.g. "Projection!$B$2:$B$11")
}

// ChartSpec describes an embedded chart to add to a worksheet.
type ChartSpec struct {
	AnchorCell string // top-left cell where the chart sits (e.g. "I2")
	Type       string // col, bar, line, area, pie, scatter
	Title      string
	Width      uint
	Height     uint
	Series     []ChartSeriesSpec
}

// ConditionalFormatSpec describes a conditional formatting rule to add.
type ConditionalFormatSpec struct {
	Kind      string   // color_scale, data_bar, highlight
	Operator  string   // for highlight: greaterThan, lessThan, between, equal, errors, duplicates, top10
	Formula1  string   // threshold value/formula
	Formula2  string   // upper bound for between
	Colors    []string // hex colors (#RRGGBB): 2 or 3 for color_scale, 1 for data_bar, fill color for highlight
	FontColor string   // optional #RRGGBB font color for highlight
	Bold      bool     // optional bold font for highlight
}

// FeatureEditor modifies sheet-level features: merges, comments, frozen panes,
// data validation, conditional formatting, embedded charts, gridlines, print
// fit, and auto-fit column widths.
type FeatureEditor interface {
	MergeCells(ctx context.Context, r Rect) error
	UnmergeCells(ctx context.Context, r Rect) error
	SetComment(ctx context.Context, col, row int, author, text string) error
	DeleteComment(ctx context.Context, col, row int) error
	SetFreezePanes(ctx context.Context, col, row int) error
	SetValidation(ctx context.Context, r Rect, spec ValidationSpec) error
	ClearValidation(ctx context.Context, r Rect) error
	AddChart(ctx context.Context, spec ChartSpec) error
	DeleteChart(ctx context.Context, anchorCell string) error
	AddConditionalFormat(ctx context.Context, r Rect, spec ConditionalFormatSpec) error
	SetGridLines(ctx context.Context, show bool) error
	SetPrintFit(ctx context.Context, landscape bool, fitWidth, fitHeight int) error
	AutoFitColumns(ctx context.Context, r Rect, minWidth, maxWidth float64) error
}
