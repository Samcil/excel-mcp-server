package tool

import (
	"fmt"
	"strings"

	"office-mcp/internal/paths"
)

// The argument structs below are embedded in tool arguments so that a concept
// is named and described identically in every tool.

// Workbook names an Excel file.
type Workbook struct {
	Path string `json:"path" jsonschema:"Absolute path of the workbook (.xlsx .xlsm .xlsb), or the https:// URL of one in a SharePoint or OneDrive library synced to this computer"`
}

// ResolvePath replaces Path with the checked local path.
func (w *Workbook) ResolvePath() error {
	p, err := paths.Resolve(w.Path, ".xlsx", ".xlsm", ".xlsb", ".xls", ".xltx", ".xltm")
	if err != nil {
		return err
	}
	w.Path = p
	return nil
}

// Presentation names a PowerPoint file.
type Presentation struct {
	Path string `json:"path" jsonschema:"Absolute path of the presentation (.pptx .pptm .ppt), or the https:// URL of one in a SharePoint or OneDrive library synced to this computer"`
}

// ResolvePath replaces Path with the checked local path.
func (p *Presentation) ResolvePath() error {
	local, err := paths.Resolve(p.Path, ".pptx", ".pptm", ".ppt", ".potx", ".ppsx")
	if err != nil {
		return err
	}
	p.Path = local
	return nil
}

// Document names a Word file.
type Document struct {
	Path string `json:"path" jsonschema:"Absolute path of the Word document (.docx), or the https:// URL of one in a SharePoint or OneDrive library synced to this computer"`
}

// ResolvePath replaces Path with the checked local path.
func (d *Document) ResolvePath() error {
	local, err := paths.Resolve(d.Path, ".docx")
	if err != nil {
		return err
	}
	d.Path = local
	return nil
}

// Format selects Markdown (for reading) or JSON (for programs). The field is
// not called Format: a promoted field named like its embedding struct is
// hidden by reflect.VisibleFields, and the schema generator would drop it.
type Format struct {
	Value string `json:"format,omitempty" jsonschema:"markdown (default) for reading, or json for structured output,enum=markdown,enum=json"`
}

// JSON reports whether JSON output was asked for.
func (f Format) JSON() bool { return f.Value == "json" }

// Check validates the format value.
func (f Format) Check() error { return OneOf("format", f.Value, "markdown", "json") }

// OneOf checks that value is empty or one of allowed.
func OneOf(arg, value string, allowed ...string) error {
	if value == "" {
		return nil
	}
	for _, a := range allowed {
		if value == a {
			return nil
		}
	}
	return fmt.Errorf("%s must be one of %s, not %q", arg, strings.Join(allowed, ", "), value)
}

// First returns the first non-nil error, for chaining Normalize checks.
func First(errs ...error) error {
	for _, err := range errs {
		if err != nil {
			return err
		}
	}
	return nil
}
