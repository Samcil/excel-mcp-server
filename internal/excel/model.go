package excel

// Visibility is a sheet's tab state.
type Visibility uint8

const (
	Visible Visibility = iota
	Hidden
	// VeryHidden sheets are hidden via VBA (xlSheetVeryHidden) and cannot be
	// unhidden through the Excel UI at all.
	VeryHidden
)

func (v Visibility) String() string { return [...]string{"visible", "hidden", "veryHidden"}[v] }

// SheetInfo is what is known about a sheet without reading its cells.
//
// Hidden sheets frequently hold the real calculation engine or stale working
// data, so they are always listed rather than silently omitted.
type SheetInfo struct {
	Index      int // 1-based tab position
	Name       string
	UsedRange  Rect // zero for an empty sheet or a chart sheet
	Visibility Visibility
	// IsChart is true for a dedicated chart sheet, which has no cells.
	IsChart     bool
	Tables      []Table
	PivotTables []PivotTable
}

// DefinedName represents a workbook-level or sheet-level named range/formula.
type DefinedName struct {
	// Name is the name identifier (e.g. "alpha", "y0AAA").
	Name string
	// RefersTo is the formula or cell reference (e.g. "Calibration!$D$5").
	RefersTo string
	// Scope is empty for workbook-scoped names, or the sheet name for sheet-scoped names.
	Scope string
	// Comment is the optional description attached to the name.
	Comment string
	// Hidden names are invisible in Excel's Name Manager; add-ins and Solver
	// use them for their own state (e.g. "solver_opt").
	Hidden bool
}

type Table struct {
	Name  string
	Range string
	// Columns are the table's column header names, in order. May be empty when
	// the backend cannot resolve them.
	Columns []string
}

type PivotTable struct {
	Name  string
	Range string
	// RowFields, ColumnFields, FilterFields and DataFields describe how the
	// pivot table is laid out. May be empty when the backend cannot resolve them.
	RowFields    []string
	ColumnFields []string
	FilterFields []string
	DataFields   []string
	// SourceRange is the pivot cache's source data range, when resolvable.
	SourceRange string
}

// ─────────────────────────────────────────────────────────────────────────────
// Sheet feature inspection
//
// These types describe worksheet content that is invisible to the value/formula
// reading tools but materially changes how a workbook should be interpreted:
// merged cells, author comments, hyperlinks, validation rules, conditional
// formatting, embedded images, frozen panes and protection.
// ─────────────────────────────────────────────────────────────────────────────

// MergedCell is one merged cell region.
type MergedCell struct {
	// Range is the merged region (e.g. "A1:C1").
	Range string
	// Value is the content of the region's top-left (anchor) cell.
	Value string
}

// CellComment is a note/comment attached to a cell by an author. This is
// distinct from DefinedName.Comment, which describes a named range.
type CellComment struct {
	// Cell is the cell the comment is anchored to (e.g. "B7").
	Cell string
	// Author is the comment author, when recorded.
	Author string
	// Text is the comment body.
	Text string
	// Threaded is true for modern threaded comments, false for legacy notes.
	Threaded bool
}

// Hyperlink is a link attached to a cell.
type Hyperlink struct {
	// Cell is the cell (or range) carrying the link.
	Cell string
	// Address is the external target (URL, file path, mailto:). Empty for
	// purely internal links.
	Address string
	// SubAddress is the in-workbook target (e.g. "Sheet2!A1" or a defined name).
	SubAddress string
	// DisplayText is the text shown in the cell, when available.
	DisplayText string
	// ScreenTip is the hover tooltip, when set.
	ScreenTip string
}

// DataValidationRule describes an input restriction applied to a range,
// including dropdown lists.
type DataValidationRule struct {
	// Range is the range the rule applies to.
	Range string
	// Type is the validation type (e.g. "list", "whole", "decimal", "date").
	Type string
	// Operator is the comparison operator (e.g. "between", "greaterThan").
	Operator string
	// Formula1 and Formula2 are the rule's bounds or, for list validation,
	// the allowed values / source range.
	Formula1 string
	Formula2 string
	// InputMessage and ErrorMessage are the prompts shown to the user.
	InputMessage string
	ErrorMessage string
}

// ConditionalFormatRule describes one conditional formatting rule.
type ConditionalFormatRule struct {
	// Range is the range the rule applies to.
	Range string
	// Type is the rule type (e.g. "cellIs", "colorScale", "dataBar", "iconSet",
	// "expression", "top10", "duplicateValues").
	Type string
	// Operator is the comparison operator for cellIs rules.
	Operator string
	// Formula is the rule's driving formula or threshold, when applicable.
	Formula string
}

// PictureInfo describes an image embedded on a worksheet. This is unrelated to
// CapturePicture, which renders a range to a PNG screenshot.
type PictureInfo struct {
	// Name is the shape/picture name.
	Name string
	// AnchorCell is the cell the picture is anchored to.
	AnchorCell string
	// Extension is the image format (e.g. ".png", ".jpeg").
	Extension string
	// AltText is the picture's alternative text / description, when set.
	AltText string
}

// FreezePanes describes frozen rows/columns on a worksheet.
type FreezePanes struct {
	// FrozenRows is the number of rows frozen at the top.
	FrozenRows int
	// FrozenCols is the number of columns frozen at the left.
	FrozenCols int
	// TopLeftCell is the first unfrozen cell (e.g. "B5").
	TopLeftCell string
}

// SheetProtection describes worksheet-level protection.
type SheetProtection struct {
	// Protected is true when sheet protection is enabled.
	Protected bool
	// PasswordProtected is true when the protection is backed by a password.
	PasswordProtected bool
}

// WorkbookProtection describes workbook-level protection.
type WorkbookProtection struct {
	// StructureLocked prevents adding/deleting/renaming sheets.
	StructureLocked bool
	// WindowsLocked prevents moving/resizing workbook windows.
	WindowsLocked bool
	// PasswordProtected is true when the protection is backed by a password.
	PasswordProtected bool
}

// ExternalLink is a link from this workbook to another workbook.
type ExternalLink struct {
	// Index is the 1-based external link index. Formulas refer to external
	// workbooks by this number, e.g. "=[3]Sheet1!A1".
	Index int
	// Target is the referenced workbook path or URL.
	Target string
	// SheetNames are the sheets referenced within the target workbook, when known.
	SheetNames []string
}

// SlicerInfo describes a slicer control (an interactive filter attached to a
// table or pivot table).
type SlicerInfo struct {
	// Name is the slicer name.
	Name string
	// Caption is the slicer's displayed caption.
	Caption string
	// SourceName is the table or pivot table the slicer filters.
	SourceName string
	// Sheet is the sheet the slicer control sits on.
	Sheet string
}

// SheetFeatures aggregates every "non-value" feature of a worksheet in one
// result, so a caller can inspect a sheet's full character in a single pass.
//
// Truncated and Unsupported are essential to interpreting the other fields
// correctly: an empty slice alone is ambiguous, because it could mean either
// "this sheet genuinely has none of these" or "this backend could not check".
// Callers MUST surface these so an agent is never misled.
type SheetFeatures struct {
	MergedCells        []MergedCell
	Comments           []CellComment
	Hyperlinks         []Hyperlink
	DataValidations    []DataValidationRule
	ConditionalFormats []ConditionalFormatRule
	Pictures           []PictureInfo
	FreezePanes        *FreezePanes
	Protection         SheetProtection

	// Truncated names the features whose lists were capped/sampled rather than
	// enumerated exhaustively (e.g. "comments" on a very large OLE-backed sheet).
	Truncated []string
	// Unsupported names the features this backend could not inspect at all.
	// A feature listed here has an empty result that means "not checked",
	// NOT "none present".
	Unsupported []string
}

// WorkbookMetadata aggregates workbook-scope features that are not tied to a
// single worksheet. See SheetFeatures for the meaning of Unsupported.
type WorkbookMetadata struct {
	Protection    WorkbookProtection
	ExternalLinks []ExternalLink
	Slicers       []SlicerInfo

	Unsupported []string
}

// CellStyle is a partial cell format: nil or empty parts mean "leave as is",
// so applying one overlays it on what a cell already has.
type CellStyle struct {
	Border        []Border   `yaml:"border,omitempty"`
	Font          *FontStyle `yaml:"font,omitempty"`
	Fill          *FillStyle `yaml:"fill,omitempty"`
	NumFmt        *string    `yaml:"numFmt,omitempty"`
	DecimalPlaces *int       `yaml:"decimalPlaces,omitempty"`
	Alignment     *Alignment `yaml:"alignment,omitempty"`
}

// Alignment positions text in a cell. Nil fields are left as they are.
type Alignment struct {
	Horizontal *string `yaml:"horizontal,omitempty"` // left, center, right, fill, justify, centerContinuous, distributed, general
	Vertical   *string `yaml:"vertical,omitempty"`   // top, center, bottom, justify, distributed
	WrapText   *bool   `yaml:"wrapText,omitempty"`
	Indent     *int    `yaml:"indent,omitempty"`
}

type Border struct {
	Type  BorderType  `yaml:"type"`
	Style BorderStyle `yaml:"style,omitempty"`
	Color string      `yaml:"color,omitempty"`
}

type FontStyle struct {
	Family    *string        `yaml:"family,omitempty"`
	Bold      *bool          `yaml:"bold,omitempty"`
	Italic    *bool          `yaml:"italic,omitempty"`
	Underline *FontUnderline `yaml:"underline,omitempty"`
	Size      *int           `yaml:"size,omitempty"`
	Strike    *bool          `yaml:"strike,omitempty"`
	Color     *string        `yaml:"color,omitempty"`
	VertAlign *FontVertAlign `yaml:"vertAlign,omitempty"`
}

type FillStyle struct {
	Type    FillType     `yaml:"type,omitempty"`
	Pattern FillPattern  `yaml:"pattern,omitempty"`
	Color   []string     `yaml:"color,omitempty"`
	Shading *FillShading `yaml:"shading,omitempty"`
}
