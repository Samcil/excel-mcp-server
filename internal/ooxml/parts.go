package ooxml

import (
	"office-mcp/internal/excel"

	"archive/zip"
	"encoding/xml"
	"fmt"
	"io"
	"sort"
	"strings"
)

// This file reads workbook facts straight out of the OOXML package for the
// things excelize exposes no public getter for. excelize's protection APIs
// (ProtectSheet/ProtectWorkbook) are write-only and it has no external-links
// listing API, so the underlying XML is parsed here instead. The zip+XML
// technique mirrors chart_reader.go.

// --- XML shapes we care about ------------------------------------------------

type xmlSheetPartDoc struct {
	SheetProtection *xmlSheetProtectionEl `xml:"sheetProtection"`
	Hyperlinks      *xmlHyperlinksEl      `xml:"hyperlinks"`
}

type xmlSheetProtectionEl struct {
	Password      string `xml:"password,attr"`
	HashValue     string `xml:"hashValue,attr"`
	AlgorithmName string `xml:"algorithmName,attr"`
	Sheet         string `xml:"sheet,attr"`
}

type xmlHyperlinksEl struct {
	Hyperlink []xmlHyperlinkEl `xml:"hyperlink"`
}

type xmlHyperlinkEl struct {
	Ref      string `xml:"ref,attr"`
	RID      string `xml:"id,attr"`
	Location string `xml:"location,attr"`
	Display  string `xml:"display,attr"`
	Tooltip  string `xml:"tooltip,attr"`
}

type xmlWorkbookProtectionDoc struct {
	WorkbookProtection *xmlWorkbookProtectionEl `xml:"workbookProtection"`
	ExternalReferences *xmlExternalRefsEl       `xml:"externalReferences"`
}

type xmlWorkbookProtectionEl struct {
	LockStructure         string `xml:"lockStructure,attr"`
	LockWindows           string `xml:"lockWindows,attr"`
	WorkbookPassword      string `xml:"workbookPassword,attr"`
	WorkbookHashValue     string `xml:"workbookHashValue,attr"`
	WorkbookAlgorithmName string `xml:"workbookAlgorithmName,attr"`
}

type xmlExternalRefsEl struct {
	ExternalReference []xmlExternalRefEl `xml:"externalReference"`
}

// xmlTableDoc is an xl/tables/tableN.xml part — the definition of one Excel
// Table, including its column headers.
type xmlTableDoc struct {
	Name         string `xml:"name,attr"`
	DisplayName  string `xml:"displayName,attr"`
	Ref          string `xml:"ref,attr"`
	TableColumns struct {
		Column []struct {
			Name string `xml:"name,attr"`
		} `xml:"tableColumn"`
	} `xml:"tableColumns"`
}

// xmlPivotTableDoc is an xl/pivotTables/pivotTableN.xml part. Its <pivotFields>
// are positional and carry only the axis each field sits on; the human-readable
// field names live in the associated cache definition.
type xmlPivotTableDoc struct {
	Name     string `xml:"name,attr"`
	Location struct {
		Ref string `xml:"ref,attr"`
	} `xml:"location"`
	PivotFields struct {
		Field []struct {
			Axis      string `xml:"axis,attr"`
			DataField string `xml:"dataField,attr"`
		} `xml:"pivotField"`
	} `xml:"pivotFields"`
	DataFields struct {
		Field []struct {
			Name string `xml:"name,attr"`
			Fld  int    `xml:"fld,attr"`
		} `xml:"dataField"`
	} `xml:"dataFields"`
}

// xmlPivotCacheDoc is an xl/pivotCache/pivotCacheDefinitionN.xml part, which
// names the pivot's fields and records where its source data came from.
type xmlPivotCacheDoc struct {
	CacheSource struct {
		WorksheetSource struct {
			Ref   string `xml:"ref,attr"`
			Sheet string `xml:"sheet,attr"`
			Name  string `xml:"name,attr"`
		} `xml:"worksheetSource"`
	} `xml:"cacheSource"`
	CacheFields struct {
		Field []struct {
			Name string `xml:"name,attr"`
		} `xml:"cacheField"`
	} `xml:"cacheFields"`
}

// xmlSlicersDoc is an xl/slicers/slicerN.xml part — the slicer controls placed
// on one worksheet.
type xmlSlicersDoc struct {
	Slicer []struct {
		Name    string `xml:"name,attr"`
		Cache   string `xml:"cache,attr"`
		Caption string `xml:"caption,attr"`
	} `xml:"slicer"`
}

// xmlSlicerCacheDoc is an xl/slicerCaches/slicerCacheN.xml part, which records
// the field a slicer filters on.
type xmlSlicerCacheDoc struct {
	Name       string `xml:"name,attr"`
	SourceName string `xml:"sourceName,attr"`
}

type xmlExternalRefEl struct {
	RID string `xml:"id,attr"`
}

type xmlExternalLinkDoc struct {
	ExternalBook *xmlExternalBookEl `xml:"externalBook"`
}

type xmlExternalBookEl struct {
	RID        string `xml:"id,attr"`
	SheetNames *struct {
		SheetName []struct {
			Val string `xml:"val,attr"`
		} `xml:"sheetName"`
	} `xml:"sheetNames"`
}

// xmlSheetVisibility is the <sheet> element of workbook.xml, which carries the
// exact visibility state ("visible"/"hidden"/"veryHidden").
type xmlSheetVisibilityDoc struct {
	Sheets struct {
		Sheet []struct {
			Name  string `xml:"name,attr"`
			State string `xml:"state,attr"`
		} `xml:"sheet"`
	} `xml:"sheets"`
}

// --- Helpers -----------------------------------------------------------------

// sheetPartName resolves a sheet name to its zip part path (e.g.
// "xl/worksheets/sheet3.xml") using the workbook's relationship table.
func sheetPartName(files map[string]*zip.File, sheetName string) (string, error) {
	sheets, err := readWorkbookSheets(files)
	if err != nil {
		return "", err
	}
	rels, err := readRels(files, "xl/_rels/workbook.xml.rels")
	if err != nil {
		return "", err
	}
	rIDToTarget := make(map[string]string, len(rels))
	for _, r := range rels {
		target := r.Target
		if !strings.HasPrefix(target, "/") && !strings.HasPrefix(target, "xl/") {
			target = "xl/" + target
		}
		rIDToTarget[r.ID] = target
	}
	for _, s := range sheets {
		if s.name == sheetName {
			if t, ok := rIDToTarget[s.rID]; ok {
				return t, nil
			}
		}
	}
	return "", fmt.Errorf("sheet %q not found in workbook package", sheetName)
}

func unmarshalPart(files map[string]*zip.File, name string, out any) error {
	f, ok := files[name]
	if !ok {
		return fmt.Errorf("part %s not found", name)
	}
	rc, err := f.Open()
	if err != nil {
		return err
	}
	defer rc.Close()
	data, err := io.ReadAll(rc)
	if err != nil {
		return err
	}
	return xml.Unmarshal(data, out)
}

// attrTrue interprets an OOXML boolean attribute ("1"/"true"/"on").
func attrTrue(v string) bool {
	switch strings.ToLower(strings.TrimSpace(v)) {
	case "1", "true", "on":
		return true
	}
	return false
}

// --- Readers -----------------------------------------------------------------

// readSlicersIn returns every slicer in the workbook, tagged with the sheet it
// sits on.
//
// excelize's GetSlicers is per-sheet and parses the whole sheet to find them,
// which makes describing a large workbook needlessly expensive. The slicer
// definitions live in their own small parts, reached from each sheet's
// relationships.
func readSlicersIn(files map[string]*zip.File, sheetNames []string) ([]excel.SlicerInfo, error) {
	// Cache name → the field the slicer filters on.
	sourceByCache := make(map[string]string)
	if wbRels, err := readRels(files, "xl/_rels/workbook.xml.rels"); err == nil {
		for _, r := range wbRels {
			if !strings.HasSuffix(r.Type, "/slicerCache") {
				continue
			}
			var cache xmlSlicerCacheDoc
			if unmarshalPart(files, resolveRelativePath("xl/workbook.xml", r.Target), &cache) == nil {
				sourceByCache[cache.Name] = cache.SourceName
			}
		}
	}

	var slicers []excel.SlicerInfo
	for _, sheetName := range sheetNames {
		sheetPart, err := sheetPartName(files, sheetName)
		if err != nil {
			continue
		}
		rels, err := readRels(files, relsPathFor(sheetPart))
		if err != nil {
			continue
		}
		for _, r := range rels {
			if !strings.HasSuffix(r.Type, "/slicer") {
				continue
			}
			var doc xmlSlicersDoc
			if unmarshalPart(files, resolveRelativePath(sheetPart, r.Target), &doc) != nil {
				continue
			}
			for _, s := range doc.Slicer {
				slicers = append(slicers, excel.SlicerInfo{
					Name:       s.Name,
					Caption:    s.Caption,
					SourceName: sourceByCache[s.Cache],
					Sheet:      sheetName,
				})
			}
		}
	}
	return slicers, nil
}

// readSheetDimensionIn returns a worksheet's stored <dimension ref>.
//
// excelize's GetSheetDimension triggers its lazy worksheet parser, which builds
// an in-memory DOM of every cell on the sheet — tens of seconds and gigabytes of
// memory across a large workbook, just to learn the used range. <dimension> is
// declared before <sheetData>, so streaming the part and stopping at the first
// interesting element reads only the head of it.
//
// An empty string is returned when the sheet declares no dimension, which is
// legal; callers should fall back to another source in that case.
func readSheetDimensionIn(files map[string]*zip.File, sheetPart string) (string, error) {
	f, ok := files[sheetPart]
	if !ok {
		return "", fmt.Errorf("part %s not found", sheetPart)
	}
	rc, err := f.Open()
	if err != nil {
		return "", err
	}
	defer rc.Close()

	dec := xml.NewDecoder(rc)
	for {
		tok, err := dec.Token()
		if err != nil {
			if err == io.EOF {
				return "", nil
			}
			return "", err
		}
		se, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch se.Name.Local {
		case "dimension":
			for _, a := range se.Attr {
				if a.Name.Local == "ref" {
					return a.Value, nil
				}
			}
			return "", nil
		case "sheetData":
			// <dimension> precedes <sheetData>; reaching cell data means the
			// sheet declares none. Stop rather than stream the whole sheet.
			return "", nil
		}
	}
}

// readSheetTablesIn returns the Excel Tables defined on a worksheet.
//
// excelize's GetTables reads the worksheet part, which forces its lazy parser to
// build a DOM of every cell on the sheet — seconds and gigabytes on a large
// workbook. The table definitions actually live in their own tiny parts, so they
// are read from there instead. As a bonus the column headers come with them,
// rather than having to be probed cell by cell.
func readSheetTablesIn(files map[string]*zip.File, sheetPart string) ([]excel.Table, error) {
	rels, err := readRels(files, relsPathFor(sheetPart))
	if err != nil {
		return nil, err
	}
	var tables []excel.Table
	for _, r := range rels {
		if !strings.HasSuffix(r.Type, "/table") {
			continue
		}
		partName := resolveRelativePath(sheetPart, r.Target)
		var doc xmlTableDoc
		if err := unmarshalPart(files, partName, &doc); err != nil {
			continue
		}
		name := doc.DisplayName
		if name == "" {
			name = doc.Name
		}
		columns := make([]string, 0, len(doc.TableColumns.Column))
		for _, c := range doc.TableColumns.Column {
			columns = append(columns, c.Name)
		}
		tables = append(tables, excel.Table{
			Name:    name,
			Range:   normalizeRange(doc.Ref),
			Columns: columns,
		})
	}
	return tables, nil
}

// readSheetPivotTablesIn returns the PivotTables placed on a worksheet, together
// with the fields on each axis and the source range they summarise.
//
// As with tables, this avoids excelize's GetPivotTables so that describing a
// workbook never has to parse whole worksheets.
func readSheetPivotTablesIn(files map[string]*zip.File, sheetPart string) ([]excel.PivotTable, error) {
	rels, err := readRels(files, relsPathFor(sheetPart))
	if err != nil {
		return nil, err
	}
	var pivots []excel.PivotTable
	for _, r := range rels {
		if !strings.HasSuffix(r.Type, "/pivotTable") {
			continue
		}
		partName := resolveRelativePath(sheetPart, r.Target)
		var doc xmlPivotTableDoc
		if err := unmarshalPart(files, partName, &doc); err != nil {
			continue
		}

		p := excel.PivotTable{
			Name:  doc.Name,
			Range: normalizeRange(doc.Location.Ref),
		}

		// The cache definition supplies the field names and the source range.
		var cache xmlPivotCacheDoc
		haveCache := false
		if cacheRels, cErr := readRels(files, relsPathFor(partName)); cErr == nil {
			for _, cr := range cacheRels {
				if !strings.HasSuffix(cr.Type, "/pivotCacheDefinition") {
					continue
				}
				if unmarshalPart(files, resolveRelativePath(partName, cr.Target), &cache) == nil {
					haveCache = true
				}
				break
			}
		}
		if haveCache {
			src := cache.CacheSource.WorksheetSource
			switch {
			case src.Sheet != "" && src.Ref != "":
				p.SourceRange = "'" + src.Sheet + "'!" + src.Ref
			case src.Name != "":
				p.SourceRange = src.Name
			default:
				p.SourceRange = src.Ref
			}
		}

		fieldName := func(i int) string {
			if haveCache && i >= 0 && i < len(cache.CacheFields.Field) {
				if n := cache.CacheFields.Field[i].Name; n != "" {
					return n
				}
			}
			return fmt.Sprintf("field %d", i+1)
		}

		for i, pf := range doc.PivotFields.Field {
			switch pf.Axis {
			case "axisRow":
				p.RowFields = append(p.RowFields, fieldName(i))
			case "axisCol":
				p.ColumnFields = append(p.ColumnFields, fieldName(i))
			case "axisPage":
				p.FilterFields = append(p.FilterFields, fieldName(i))
			}
		}
		for _, df := range doc.DataFields.Field {
			name := df.Name
			if name == "" {
				name = fieldName(df.Fld)
			}
			p.DataFields = append(p.DataFields, name)
		}

		pivots = append(pivots, p)
	}
	return pivots, nil
}

// sheetPartInfo holds everything read out of a single worksheet XML part.
// Worksheet parts are by far the largest thing in a workbook, so they are
// parsed exactly once and every fact needed from them is collected in that
// one pass.
type sheetPartInfo struct {
	Protection excel.SheetProtection
	Hyperlinks []excel.Hyperlink
}

// readSheetPart parses one worksheet part and returns the facts excelize has no
// public getter for.
func readSheetPart(files map[string]*zip.File, sheetName string) (*sheetPartInfo, error) {
	partName, err := sheetPartName(files, sheetName)
	if err != nil {
		return nil, err
	}
	var doc xmlSheetPartDoc
	if err := unmarshalPart(files, partName, &doc); err != nil {
		return nil, err
	}

	info := &sheetPartInfo{}

	if doc.SheetProtection != nil {
		info.Protection = excel.SheetProtection{
			Protected:         true,
			PasswordProtected: doc.SheetProtection.Password != "" || doc.SheetProtection.HashValue != "",
		}
	}

	if doc.Hyperlinks != nil && len(doc.Hyperlinks.Hyperlink) > 0 {
		// External targets live in the sheet's own relationship part.
		relTargets := make(map[string]string)
		if rels, rErr := readRels(files, relsPathFor(partName)); rErr == nil {
			for _, r := range rels {
				if strings.HasSuffix(r.Type, "/hyperlink") {
					relTargets[r.ID] = r.Target
				}
			}
		}
		for _, h := range doc.Hyperlinks.Hyperlink {
			link := excel.Hyperlink{
				// h.Ref is already a cell or range reference; NormalizeRange
				// would expand a single cell such as "B278" into "B278:B278".
				Cell:        h.Ref,
				SubAddress:  h.Location,
				DisplayText: h.Display,
				ScreenTip:   h.Tooltip,
			}
			if h.RID != "" {
				link.Address = relTargets[h.RID]
			}
			info.Hyperlinks = append(info.Hyperlinks, link)
		}
	}

	return info, nil
}

// readWorkbookProtection reports workbook-level protection state.
func readWorkbookProtection(files map[string]*zip.File) (excel.WorkbookProtection, error) {
	var doc xmlWorkbookProtectionDoc
	if err := unmarshalPart(files, "xl/workbook.xml", &doc); err != nil {
		return excel.WorkbookProtection{}, err
	}
	if doc.WorkbookProtection == nil {
		return excel.WorkbookProtection{}, nil
	}
	p := doc.WorkbookProtection
	return excel.WorkbookProtection{
		StructureLocked:   attrTrue(p.LockStructure),
		WindowsLocked:     attrTrue(p.LockWindows),
		PasswordProtected: p.WorkbookPassword != "" || p.WorkbookHashValue != "",
	}, nil
}

// readSheetVisibilityStatesIn maps sheet name → visibility state
// ("visible", "hidden" or "veryHidden"). excelize's GetSheetVisible returns only
// a bool and so cannot distinguish hidden from very hidden.
func readSheetVisibilityStatesIn(files map[string]*zip.File) (map[string]string, error) {
	var doc xmlSheetVisibilityDoc
	if err := unmarshalPart(files, "xl/workbook.xml", &doc); err != nil {
		return nil, err
	}
	states := make(map[string]string, len(doc.Sheets.Sheet))
	for _, s := range doc.Sheets.Sheet {
		state := s.State
		if state == "" {
			state = "visible"
		}
		states[s.Name] = state
	}
	return states, nil
}

// readChartSheetNamesIn returns the set of sheets that are dedicated chart
// sheets rather than worksheets. Such a sheet has no cells at all, so reporting
// an empty dimension for it would be misleading.
func readChartSheetNamesIn(files map[string]*zip.File) (map[string]bool, error) {
	sheets, err := readWorkbookSheets(files)
	if err != nil {
		return nil, err
	}
	rels, err := readRels(files, "xl/_rels/workbook.xml.rels")
	if err != nil {
		return nil, err
	}
	chartRIDs := make(map[string]bool)
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/chartsheet") {
			chartRIDs[r.ID] = true
		}
	}
	result := make(map[string]bool)
	for _, s := range sheets {
		if chartRIDs[s.rID] {
			result[s.name] = true
		}
	}
	return result, nil
}

// ReadExternalLinksFromFile returns the workbook's inventory of links to other
// workbooks. Formulas reference these by their 1-based index, e.g. "=[3]Sheet1!A1",
// so the index is what lets a caller resolve such a reference to a real path.
// externalLinksIn lists links to other workbooks, in the order formulas index
// them ("=[3]Sheet1!A1" is link 3).
func externalLinksIn(files map[string]*zip.File) ([]excel.ExternalLink, error) {
	// The order of <externalReference> elements in workbook.xml defines the
	// numeric index used by formulas.
	var wb xmlWorkbookProtectionDoc
	if err := unmarshalPart(files, "xl/workbook.xml", &wb); err != nil {
		return nil, err
	}
	if wb.ExternalReferences == nil || len(wb.ExternalReferences.ExternalReference) == 0 {
		return nil, nil
	}

	wbRels, err := readRels(files, "xl/_rels/workbook.xml.rels")
	if err != nil {
		return nil, err
	}
	rIDToTarget := make(map[string]string, len(wbRels))
	for _, r := range wbRels {
		rIDToTarget[r.ID] = r.Target
	}

	var links []excel.ExternalLink
	for i, ref := range wb.ExternalReferences.ExternalReference {
		link := excel.ExternalLink{Index: i + 1}

		target, ok := rIDToTarget[ref.RID]
		if !ok {
			links = append(links, link)
			continue
		}
		linkPart := target
		if !strings.HasPrefix(linkPart, "/") && !strings.HasPrefix(linkPart, "xl/") {
			linkPart = "xl/" + linkPart
		}

		var doc xmlExternalLinkDoc
		if uErr := unmarshalPartWithout(files, linkPart, "sheetDataSet", &doc); uErr != nil || doc.ExternalBook == nil {
			links = append(links, link)
			continue
		}
		if doc.ExternalBook.SheetNames != nil {
			for _, sn := range doc.ExternalBook.SheetNames.SheetName {
				link.SheetNames = append(link.SheetNames, sn.Val)
			}
		}
		// The actual workbook path sits in the external link part's own rels.
		if elRels, rErr := readRels(files, relsPathFor(linkPart)); rErr == nil {
			for _, r := range elRels {
				if r.ID == doc.ExternalBook.RID || strings.HasSuffix(r.Type, "/externalLinkPath") {
					link.Target = r.Target
					break
				}
			}
		}
		links = append(links, link)
	}

	sort.Slice(links, func(i, j int) bool { return links[i].Index < links[j].Index })
	return links, nil
}

// normalizeRange canonicalises an A1 range ("$A$1:$C$3" → "A1:C3"), returning
// the input unchanged when it does not parse.
func normalizeRange(ref string) string {
	r, err := excel.ParseRect(ref)
	if err != nil {
		return ref
	}
	return r.String()
}
