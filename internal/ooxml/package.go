// Package ooxml reads facts straight out of an Office Open XML package (the
// zip behind .xlsx, .xlsm and .xlsb): charts, VBA, external links, slicers,
// tables, pivots, protection and sheet visibility. These are things excelize
// either has no getter for or would parse every worksheet to answer.
package ooxml

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"strings"
	"sync"

	"office-mcp/internal/excel"
)

// ErrNoVBA reports a workbook without a VBA project.
var ErrNoVBA = errors.New("workbook has no VBA project")

// Package is an opened OOXML package. Its bytes are read once and the zip
// directory indexed once; derived facts are memoised. Safe for concurrent use.
type Package struct {
	path  string
	data  []byte
	files map[string]*zip.File

	sheetsOnce sync.Once
	sheets     []SheetEntry
	sheetsErr  error

	dec    cellDecoding
	styles styleCache

	cacheMu     sync.Mutex
	sheetCache  map[string]*loadedSheet
	cachedCells int

	lastCells sync.Map // sheet -> cellPos
}

// SheetEntry is one <sheet> of workbook.xml resolved to its package part.
type SheetEntry struct {
	Name       string
	Part       string // e.g. "xl/worksheets/sheet3.xml"
	Visibility excel.Visibility
	IsChart    bool
}

// Open reads the file at path (sharing it with Excel or OneDrive if they hold
// it open) and indexes the package.
func Open(path string) (*Package, error) {
	data, err := ReadFileShared(path)
	if err != nil {
		return nil, err
	}
	return FromBytes(path, data)
}

// FromBytes indexes an already-read package. data must not be modified after.
func FromBytes(path string, data []byte) (*Package, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, fmt.Errorf("%s is not an Office Open XML package: %w", path, err)
	}
	files := make(map[string]*zip.File, len(zr.File))
	for _, zf := range zr.File {
		files[strings.ReplaceAll(zf.Name, "\\", "/")] = zf
	}
	return &Package{path: path, data: data, files: files}, nil
}

// Path is the file the package was read from.
func (p *Package) Path() string { return p.path }

// Bytes returns the raw file. Callers must not modify it.
func (p *Package) Bytes() []byte { return p.data }

// Size is the file size in bytes.
func (p *Package) Size() int { return len(p.data) }

// Sheets lists the workbook's sheets in tab order, resolved to their parts.
func (p *Package) Sheets() ([]SheetEntry, error) {
	p.sheetsOnce.Do(func() { p.sheets, p.sheetsErr = p.readSheets() })
	return p.sheets, p.sheetsErr
}

// Sheet returns one sheet's entry by name.
func (p *Package) Sheet(name string) (SheetEntry, error) {
	sheets, err := p.Sheets()
	if err != nil {
		return SheetEntry{}, err
	}
	for _, s := range sheets {
		if s.Name == name {
			return s, nil
		}
	}
	return SheetEntry{}, fmt.Errorf("sheet %q: %w", name, excel.ErrNotFound)
}

func (p *Package) readSheets() ([]SheetEntry, error) {
	refs, err := readWorkbookSheets(p.files)
	if err != nil {
		return nil, err
	}
	rels, err := readRels(p.files, "xl/_rels/workbook.xml.rels")
	if err != nil {
		return nil, err
	}
	type target struct {
		part    string
		isChart bool
	}
	byID := make(map[string]target, len(rels))
	for _, r := range rels {
		part := r.Target
		if strings.HasPrefix(part, "/") {
			part = part[1:]
		} else if !strings.HasPrefix(part, "xl/") {
			part = "xl/" + part
		}
		byID[r.ID] = target{part, strings.HasSuffix(r.Type, "/chartsheet")}
	}
	states, _ := readSheetVisibilityStatesIn(p.files)
	out := make([]SheetEntry, 0, len(refs))
	for _, ref := range refs {
		t := byID[ref.rID]
		e := SheetEntry{Name: ref.name, Part: t.part, IsChart: t.isChart}
		switch states[ref.name] {
		case "hidden":
			e.Visibility = excel.Hidden
		case "veryHidden":
			e.Visibility = excel.VeryHidden
		}
		out = append(out, e)
	}
	return out, nil
}

// Dimension is the <dimension> a sheet part records: Excel's own used range,
// readable without parsing the sheet's cells.
func (p *Package) Dimension(sheet string) (excel.Rect, error) {
	e, err := p.Sheet(sheet)
	if err != nil {
		return excel.Rect{}, err
	}
	ref, err := readSheetDimensionIn(p.files, e.Part)
	if err != nil || ref == "" {
		return excel.Rect{}, err
	}
	return excel.ParseRect(ref)
}

// Tables lists the Excel Tables on a sheet, with their column headers.
func (p *Package) Tables(sheet string) ([]excel.Table, error) {
	e, err := p.Sheet(sheet)
	if err != nil {
		return nil, err
	}
	return readSheetTablesIn(p.files, e.Part)
}

// PivotTables lists the pivot tables on a sheet.
func (p *Package) PivotTables(sheet string) ([]excel.PivotTable, error) {
	e, err := p.Sheet(sheet)
	if err != nil {
		return nil, err
	}
	return readSheetPivotTablesIn(p.files, e.Part)
}

// SheetProtectionAndLinks reads a sheet's protection state and hyperlinks.
func (p *Package) SheetProtectionAndLinks(sheet string) (excel.SheetProtection, []excel.Hyperlink, error) {
	info, err := readSheetPart(p.files, sheet)
	if err != nil {
		return excel.SheetProtection{}, nil, err
	}
	return info.Protection, info.Hyperlinks, nil
}

// Metadata reads workbook protection, external links and slicers.
func (p *Package) Metadata() (*excel.WorkbookMetadata, error) {
	prot, err := readWorkbookProtection(p.files)
	if err != nil {
		return nil, err
	}
	links, err := externalLinksIn(p.files)
	if err != nil {
		return nil, err
	}
	sheets, err := p.Sheets()
	if err != nil {
		return nil, err
	}
	names := make([]string, len(sheets))
	for i, s := range sheets {
		names[i] = s.Name
	}
	slicers, err := readSlicersIn(p.files, names)
	if err != nil {
		return nil, err
	}
	return &excel.WorkbookMetadata{Protection: prot, ExternalLinks: links, Slicers: slicers}, nil
}

// VBA extracts VBA module source, keyed by component name. It returns
// ErrNoVBA for a workbook without macros.
func (p *Package) VBA() (map[string]string, error) { return vbaIn(p.files) }

// Charts lists every chart in the workbook with the ranges it plots.
func (p *Package) Charts() ([]excel.Chart, error) {
	infos, err := chartsIn(p.files)
	if err != nil {
		return nil, err
	}
	out := make([]excel.Chart, len(infos))
	for i, c := range infos {
		ch := excel.Chart{
			Sheet:        c.Sheet,
			OnChartSheet: c.SheetType == "chartsheet",
			Index:        c.ChartIndex,
			Title:        c.Title,
			Type:         c.ChartType,
			XAxisTitle:   c.XAxisTitle,
			YAxisTitle:   c.YAxisTitle,
			Y2AxisTitle:  c.SecondaryYAxisTitle,
		}
		for _, s := range c.Series {
			ch.Series = append(ch.Series, excel.ChartSeries{
				Name:          s.Name,
				NameRef:       s.NameRef,
				CategoriesRef: s.CategoriesRef,
				ValuesRef:     s.ValuesRef,
				XValuesRef:    s.XValuesRef,
				BubbleSizeRef: s.BubbleSizeRef,
			})
		}
		out[i] = ch
	}
	return out, nil
}

// DefinedNames lists the workbook's defined names from workbook.xml. A
// sheet-scoped name carries its sheet's name in Scope; workbook scope is "".
func (p *Package) DefinedNames() ([]excel.DefinedName, error) {
	var doc struct {
		Names struct {
			Name []struct {
				Name    string `xml:"name,attr"`
				Local   *int   `xml:"localSheetId,attr"`
				Comment string `xml:"comment,attr"`
				Hidden  string `xml:"hidden,attr"`
				Text    string `xml:",chardata"`
			} `xml:"definedName"`
		} `xml:"definedNames"`
	}
	if err := unmarshalPart(p.files, "xl/workbook.xml", &doc); err != nil {
		return nil, err
	}
	sheets, err := p.Sheets()
	if err != nil {
		return nil, err
	}
	out := make([]excel.DefinedName, 0, len(doc.Names.Name))
	for _, n := range doc.Names.Name {
		dn := excel.DefinedName{Name: n.Name, RefersTo: n.Text, Comment: n.Comment, Hidden: attrTrue(n.Hidden)}
		if n.Local != nil && *n.Local >= 0 && *n.Local < len(sheets) {
			dn.Scope = sheets[*n.Local].Name
		}
		out = append(out, dn)
	}
	return out, nil
}
