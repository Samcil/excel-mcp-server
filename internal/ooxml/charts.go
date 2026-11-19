package ooxml

import (
	"archive/zip"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"regexp"
	"sort"
	"strings"
)

// ─────────────────────────────────────────────────────────────────────────────
// Public types returned by ReadChartsFromFile
// ─────────────────────────────────────────────────────────────────────────────

// ChartInfo describes one chart embedded in a workbook.
type ChartInfo struct {
	// Sheet is the worksheet the chart sits on.
	Sheet string
	// SheetType is "worksheet" for a chart floating on a normal worksheet,
	// "chartsheet" for a chart occupying its own dedicated chart sheet, or
	// "unlinked" when the chart part exists in the package but could not be
	// traced back to a sheet via the drawing relationship chain.
	SheetType string
	// ChartIndex is the 1-based index of the chart within the sheet.
	ChartIndex int
	// ChartPath is the internal zip path (e.g. xl/charts/chart1.xml).
	ChartPath string
	// Title is the chart title text (empty if none).
	Title string
	// ChartType is a human-readable chart type (e.g. "line", "bar", "scatter").
	ChartType string
	// Series contains every data series in the chart.
	Series []ChartSeriesInfo
	// XAxisTitle is the X-axis title text (empty if none).
	XAxisTitle string
	// YAxisTitle is the Y-axis title text (empty if none).
	YAxisTitle string
	// SecondaryYAxisTitle is the secondary Y-axis title (empty if none).
	SecondaryYAxisTitle string
	// Style describes visual attributes (legend position, data label settings).
	Style ChartStyleInfo
}

// ChartSeriesInfo describes one data series in a chart.
type ChartSeriesInfo struct {
	// Index is the 0-based series index within the chart.
	Index int
	// Name is the series name/label text or cell ref (e.g. "Revenue" or "Sheet1!$B$1").
	Name string
	// NameRef is the cell reference for the series name (e.g. "Sheet1!$B$1").
	NameRef string
	// CategoriesRef is the cell range for the category (X) axis (e.g. "Sheet1!$A$2:$A$100").
	CategoriesRef string
	// ValuesRef is the cell range for the values (Y) axis (e.g. "Sheet1!$B$2:$B$100").
	ValuesRef string
	// XValuesRef is the cell range for X values in scatter/bubble charts.
	XValuesRef string
	// BubbleSizeRef is the cell range for bubble sizes (bubble charts only).
	BubbleSizeRef string
}

// ChartStyleInfo describes visual/layout info.
type ChartStyleInfo struct {
	LegendPosition string // "bottom", "right", "top", "left", "none"
	HasDataLabels  bool
}

// ─────────────────────────────────────────────────────────────────────────────
// Entry point
// ─────────────────────────────────────────────────────────────────────────────

// ─────────────────────────────────────────────────────────────────────────────
// Internal XML structures for the bits of OOXML we care about
// ─────────────────────────────────────────────────────────────────────────────

// --- Relationships (.rels files) ---

type xmlRelationships struct {
	Rels []xmlRelationship `xml:"Relationship"`
}

type xmlRelationship struct {
	ID     string `xml:"Id,attr"`
	Type   string `xml:"Type,attr"`
	Target string `xml:"Target,attr"`
}

// --- Workbook (sheet→rId mapping) ---

type xmlWorkbook struct {
	Sheets xmlSheets `xml:"sheets"`
}

type xmlSheets struct {
	Sheet []xmlSheet `xml:"sheet"`
}

type xmlSheet struct {
	Name    string `xml:"name,attr"`
	SheetID string `xml:"sheetId,attr"`
	RID     string `xml:"id,attr"`
}

// --- Drawing reference in the worksheet XML ---

type xmlWorksheet struct {
	Drawing *xmlDrawingRef `xml:"drawing"`
}

type xmlDrawingRef struct {
	RID string `xml:"id,attr"`
}

// --- Drawing XML (wsDr:twoCellAnchor etc.) ---

type xmlDrawing struct {
	TwoCellAnchors []xmlTwoCellAnchor `xml:"twoCellAnchor"`
	OneCellAnchors []xmlOneCellAnchor `xml:"oneCellAnchor"`
	AbsAnchors     []xmlAbsAnchor     `xml:"absoluteAnchor"`
}

type xmlTwoCellAnchor struct {
	GraphicFrame *xmlGraphicFrame `xml:"graphicFrame"`
}

type xmlOneCellAnchor struct {
	GraphicFrame *xmlGraphicFrame `xml:"graphicFrame"`
}

type xmlAbsAnchor struct {
	GraphicFrame *xmlGraphicFrame `xml:"graphicFrame"`
}

type xmlGraphicFrame struct {
	Graphic *xmlGraphic `xml:"graphic"`
}

type xmlGraphic struct {
	GraphicData *xmlGraphicData `xml:"graphicData"`
}

type xmlGraphicData struct {
	Chart *xmlChartRef `xml:"chart"`
}

type xmlChartRef struct {
	RID string `xml:"id,attr"`
}

// --- Chart XML (c:chartSpace / c:chart) ---

type xmlChartSpace struct {
	Chart xmlChart `xml:"chart"`
}

type xmlChart struct {
	Title    *xmlChartTitle `xml:"title"`
	PlotArea xmlPlotArea    `xml:"plotArea"`
	Legend   *xmlLegend     `xml:"legend"`
}

type xmlChartTitle struct {
	Tx *xmlTx `xml:"tx"`
}

type xmlTx struct {
	Rich   *xmlRich   `xml:"rich"`
	StrRef *xmlStrRef `xml:"strRef"`
}

type xmlRich struct {
	Paragraphs []xmlParagraph `xml:"p"`
}

type xmlParagraph struct {
	Runs []xmlRun `xml:"r"`
}

type xmlRun struct {
	T string `xml:"t"`
}

// --- Axis titles ---

type xmlAxisTitle struct {
	Tx *xmlTx `xml:"tx"`
}

// --- Plot area: all chart subtypes ---

type xmlPlotArea struct {
	// Each chart type element can appear once (or more for combos).
	BarCharts       []xmlBarChart     `xml:"barChart"`
	Bar3DCharts     []xmlBarChart     `xml:"bar3DChart"`
	LineCharts      []xmlLineChart    `xml:"lineChart"`
	Line3DCharts    []xmlLineChart    `xml:"line3DChart"`
	PieCharts       []xmlPieChart     `xml:"pieChart"`
	Pie3DCharts     []xmlPieChart     `xml:"pie3DChart"`
	DoughnutCharts  []xmlPieChart     `xml:"doughnutChart"`
	AreaCharts      []xmlAreaChart    `xml:"areaChart"`
	Area3DCharts    []xmlAreaChart    `xml:"area3DChart"`
	ScatterCharts   []xmlScatterChart `xml:"scatterChart"`
	BubbleCharts    []xmlBubbleChart  `xml:"bubbleChart"`
	RadarCharts     []xmlRadarChart   `xml:"radarChart"`
	StockCharts     []xmlStockChart   `xml:"stockChart"`
	SurfaceCharts   []xmlSurfaceChart `xml:"surfaceChart"`
	Surface3DCharts []xmlSurfaceChart `xml:"surface3DChart"`

	// Axes
	CatAxes  []xmlCatAx `xml:"catAx"`
	ValAxes  []xmlValAx `xml:"valAx"`
	DateAxes []xmlCatAx `xml:"dateAx"`
}

type xmlCatAx struct {
	Title  *xmlAxisTitle `xml:"title"`
	AxID   xmlAxIDVal    `xml:"axId"`
	Delete *xmlBoolVal   `xml:"delete"`
}

type xmlValAx struct {
	Title   *xmlAxisTitle `xml:"title"`
	AxID    xmlAxIDVal    `xml:"axId"`
	CrossAx xmlAxIDVal    `xml:"crossAx"`
	Delete  *xmlBoolVal   `xml:"delete"`
}

type xmlAxIDVal struct {
	Val string `xml:"val,attr"`
}

type xmlBoolVal struct {
	Val string `xml:"val,attr"`
}

// --- Shared series structures ---

type xmlSeriesBase struct {
	Idx   xmlIdxVal   `xml:"idx"`
	Order xmlIdxVal   `xml:"order"`
	Tx    *xmlSerTx   `xml:"tx"`
	Cat   *xmlSerData `xml:"cat"`
	Val   *xmlSerData `xml:"val"`
	DLbls *xmlDLbls   `xml:"dLbls"`
}

type xmlIdxVal struct {
	Val int `xml:"val,attr"`
}

type xmlSerTx struct {
	StrRef *xmlStrRef `xml:"strRef"`
	V      string     `xml:"v"`
}

type xmlStrRef struct {
	F     string       `xml:"f"`
	Cache *xmlStrCache `xml:"strCache"`
}

type xmlStrCache struct {
	Pts []xmlStrPt `xml:"pt"`
}

type xmlStrPt struct {
	V string `xml:"v"`
}

type xmlSerData struct {
	NumRef *xmlNumRef `xml:"numRef"`
	StrRef *xmlStrRef `xml:"strRef"`
}

type xmlNumRef struct {
	F string `xml:"f"`
}

type xmlDLbls struct {
	ShowVal *xmlBoolVal `xml:"showVal"`
}

// --- Per chart-type containers ---

type xmlBarChart struct {
	BarDir *xmlBoolVal  `xml:"barDir"`
	Series []xmlBarSer  `xml:"ser"`
	AxID   []xmlAxIDVal `xml:"axId"`
}

type xmlBarSer struct {
	xmlSeriesBase
}

type xmlLineChart struct {
	Series []xmlLineSer `xml:"ser"`
	AxID   []xmlAxIDVal `xml:"axId"`
}

type xmlLineSer struct {
	xmlSeriesBase
}

type xmlPieChart struct {
	Series []xmlPieSer `xml:"ser"`
}

type xmlPieSer struct {
	xmlSeriesBase
}

type xmlAreaChart struct {
	Series []xmlAreaSer `xml:"ser"`
	AxID   []xmlAxIDVal `xml:"axId"`
}

type xmlAreaSer struct {
	xmlSeriesBase
}

type xmlScatterChart struct {
	Series []xmlScatterSer `xml:"ser"`
	AxID   []xmlAxIDVal    `xml:"axId"`
}

type xmlScatterSer struct {
	Idx   xmlIdxVal   `xml:"idx"`
	Order xmlIdxVal   `xml:"order"`
	Tx    *xmlSerTx   `xml:"tx"`
	XVal  *xmlSerData `xml:"xVal"`
	YVal  *xmlSerData `xml:"yVal"`
	DLbls *xmlDLbls   `xml:"dLbls"`
}

type xmlBubbleChart struct {
	Series []xmlBubbleSer `xml:"ser"`
	AxID   []xmlAxIDVal   `xml:"axId"`
}

type xmlBubbleSer struct {
	Idx        xmlIdxVal   `xml:"idx"`
	Order      xmlIdxVal   `xml:"order"`
	Tx         *xmlSerTx   `xml:"tx"`
	XVal       *xmlSerData `xml:"xVal"`
	YVal       *xmlSerData `xml:"yVal"`
	BubbleSize *xmlSerData `xml:"bubbleSize"`
	DLbls      *xmlDLbls   `xml:"dLbls"`
}

type xmlRadarChart struct {
	Series []xmlRadarSer `xml:"ser"`
	AxID   []xmlAxIDVal  `xml:"axId"`
}

type xmlRadarSer struct {
	xmlSeriesBase
}

type xmlStockChart struct {
	Series []xmlStockSer `xml:"ser"`
	AxID   []xmlAxIDVal  `xml:"axId"`
}

type xmlStockSer struct {
	xmlSeriesBase
}

type xmlSurfaceChart struct {
	Series []xmlSurfaceSer `xml:"ser"`
	AxID   []xmlAxIDVal    `xml:"axId"`
}

type xmlSurfaceSer struct {
	xmlSeriesBase
}

type xmlLegend struct {
	LegendPos *xmlBoolVal `xml:"legendPos"`
}

// ─────────────────────────────────────────────────────────────────────────────
// Core extraction logic
// ─────────────────────────────────────────────────────────────────────────────

func chartsIn(files map[string]*zip.File) ([]ChartInfo, error) {

	// 1. Read workbook.xml to get sheet name → rId mapping.
	sheetRIDs, err := readWorkbookSheets(files)
	if err != nil {
		return nil, err
	}

	// 2. Read xl/_rels/workbook.xml.rels to map rId → sheet part path.
	//    Both regular worksheets and dedicated chart sheets can host charts, so
	//    map both relationship types. Note that the chartsheet relationship type
	//    is ".../relationships/chartsheet", which does NOT contain the substring
	//    "worksheet" — matching only on "worksheet" silently skipped every chart
	//    living on its own chart sheet.
	wbRels, err := readRels(files, "xl/_rels/workbook.xml.rels")
	if err != nil {
		return nil, err
	}
	rIDToSheetPath := make(map[string]string)
	rIDToSheetType := make(map[string]string)
	for _, r := range wbRels {
		var sheetType string
		switch {
		case strings.HasSuffix(r.Type, "/chartsheet"):
			sheetType = "chartsheet"
		case strings.HasSuffix(r.Type, "/worksheet"):
			sheetType = "worksheet"
		default:
			continue
		}
		target := r.Target
		if !strings.HasPrefix(target, "/") && !strings.HasPrefix(target, "xl/") {
			target = "xl/" + target
		}
		rIDToSheetPath[r.ID] = target
		rIDToSheetType[r.ID] = sheetType
	}

	// 3. For each sheet, find drawing references and then chart references.
	var results []ChartInfo
	assignedCharts := make(map[string]bool) // track charts found via proper drawing chain

	for _, s := range sheetRIDs {
		sheetPath, ok := rIDToSheetPath[s.rID]
		if !ok {
			continue
		}

		// Read the sheet's .rels to find drawing references.
		sheetRelsPath := relsPathFor(sheetPath)
		sheetRels, _ := readRels(files, sheetRelsPath)

		// A sheet's drawings are its relationships of type drawing; reading
		// the worksheet XML for <drawing r:id> would tokenise every cell.
		var drawingRIDs []string
		for _, r := range sheetRels {
			if strings.HasSuffix(r.Type, "/drawing") {
				drawingRIDs = append(drawingRIDs, r.ID)
			}
		}

		// Collect chart paths from drawing files (no fallback).
		chartPaths := findChartPathsViaDrawings(files, sheetPath, sheetRels, drawingRIDs)

		// Parse each chart.
		sheetChartIdx := 0
		for _, cp := range chartPaths {
			ci, err := parseChart(files, cp)
			if err != nil {
				continue // skip unparseable charts
			}
			sheetChartIdx++
			ci.Sheet = s.name
			ci.SheetType = rIDToSheetType[s.rID]
			ci.ChartIndex = sheetChartIdx
			ci.ChartPath = cp
			results = append(results, *ci)
			assignedCharts[cp] = true
		}
	}

	// 4. Report any chart parts in xl/charts/ that were not reachable through the
	//    drawing relationship chain (orphaned charts or unusual packaging) so
	//    they are never silently dropped. This must run whenever ANY chart is
	//    unassigned — previously it only ran when zero charts had been resolved,
	//    which meant a workbook mixing traceable and untraceable charts would
	//    omit the untraceable ones entirely.
	var orphanPaths []string
	for name := range files {
		if strings.HasPrefix(name, "xl/charts/chart") && strings.HasSuffix(name, ".xml") {
			if !assignedCharts[name] {
				orphanPaths = append(orphanPaths, name)
			}
		}
	}
	sort.Strings(orphanPaths)
	for idx, cp := range orphanPaths {
		ci, err := parseChart(files, cp)
		if err != nil {
			continue
		}
		ci.Sheet = "(unlinked)"
		ci.SheetType = "unlinked"
		ci.ChartIndex = idx + 1
		ci.ChartPath = cp
		results = append(results, *ci)
	}

	return results, nil
}

type sheetRef struct {
	name string
	rID  string
}

func readWorkbookSheets(files map[string]*zip.File) ([]sheetRef, error) {
	f, ok := files["xl/workbook.xml"]
	if !ok {
		return nil, fmt.Errorf("xl/workbook.xml not found in archive")
	}
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	defer rc.Close()

	// Parse with namespace-agnostic approach.
	d := xml.NewDecoder(rc)
	var refs []sheetRef
	for {
		tok, err := d.Token()
		if err != nil {
			break
		}
		if se, ok := tok.(xml.StartElement); ok && se.Name.Local == "sheet" {
			var name, rid string
			for _, a := range se.Attr {
				switch a.Name.Local {
				case "name":
					name = a.Value
				case "id":
					rid = a.Value
				}
			}
			if name != "" && rid != "" {
				refs = append(refs, sheetRef{name: name, rID: rid})
			}
		}
	}
	return refs, nil
}

func readRels(files map[string]*zip.File, relPath string) ([]xmlRelationship, error) {
	// Try exact path first, then normalised variants.
	relPath = strings.ReplaceAll(relPath, "\\", "/")
	f, ok := files[relPath]
	if !ok {
		// Try without leading xl/ or with it.
		alt := strings.TrimPrefix(relPath, "xl/")
		f, ok = files[alt]
		if !ok {
			return nil, fmt.Errorf("rels file not found: %s", relPath)
		}
	}
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	var rels xmlRelationships
	if err := xml.NewDecoder(rc).Decode(&rels); err != nil {
		return nil, err
	}
	return rels.Rels, nil
}

func relsPathFor(filePath string) string {
	dir := path.Dir(filePath)
	base := path.Base(filePath)
	return dir + "/_rels/" + base + ".rels"
}

func findChartPathsViaDrawings(
	files map[string]*zip.File,
	sheetPath string,
	sheetRels []xmlRelationship,
	drawingRIDs []string,
) []string {
	// Build rID → target map from sheet rels.
	rIDMap := make(map[string]string)
	for _, r := range sheetRels {
		rIDMap[r.ID] = r.Target
	}

	var chartPaths []string
	seen := make(map[string]bool)

	for _, dRID := range drawingRIDs {
		drawTarget, ok := rIDMap[dRID]
		if !ok {
			continue
		}
		// Resolve relative path.
		drawPath := resolveRelativePath(sheetPath, drawTarget)

		// Read the drawing's .rels to find chart references.
		drawRelsPath := relsPathFor(drawPath)
		drawRels, err := readRels(files, drawRelsPath)
		if err != nil {
			continue
		}
		drawRIDMap := make(map[string]string)
		for _, r := range drawRels {
			drawRIDMap[r.ID] = r.Target
		}

		// Parse the drawing XML to find graphicFrame → chart rId references.
		chartRIDs := findChartRIDsInDrawing(files, drawPath)
		for _, cRID := range chartRIDs {
			target, ok := drawRIDMap[cRID]
			if !ok {
				continue
			}
			chartPath := resolveRelativePath(drawPath, target)
			if !seen[chartPath] {
				seen[chartPath] = true
				chartPaths = append(chartPaths, chartPath)
			}
		}
	}

	sort.Strings(chartPaths)
	return chartPaths
}

func findChartRIDsInDrawing(files map[string]*zip.File, drawPath string) []string {
	f, ok := files[drawPath]
	if !ok {
		return nil
	}
	rc, err := f.Open()
	if err != nil {
		return nil
	}
	defer rc.Close()

	// Scan for <c:chart r:id="rId1"/> elements inside graphicData.
	d := xml.NewDecoder(rc)
	var rids []string
	for {
		tok, err := d.Token()
		if err != nil {
			break
		}
		if se, ok := tok.(xml.StartElement); ok && se.Name.Local == "chart" {
			// This is likely c:chart inside a:graphicData.
			for _, a := range se.Attr {
				if a.Name.Local == "id" {
					rids = append(rids, a.Value)
				}
			}
		}
	}
	return rids
}

func resolveRelativePath(base, target string) string {
	if strings.HasPrefix(target, "/") {
		return strings.TrimPrefix(target, "/")
	}
	dir := path.Dir(base)
	resolved := path.Join(dir, target)
	// Clean up ../ components.
	return path.Clean(resolved)
}

// ─────────────────────────────────────────────────────────────────────────────
// Chart XML parsing
// ─────────────────────────────────────────────────────────────────────────────

func parseChart(files map[string]*zip.File, chartPath string) (*ChartInfo, error) {
	f, ok := files[chartPath]
	if !ok {
		return nil, fmt.Errorf("chart file not found: %s", chartPath)
	}
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	data, err := io.ReadAll(rc)
	rc.Close()
	if err != nil {
		return nil, err
	}

	// Cached plotted values are most of a chart part and are never used here.
	var cs xmlChartSpace
	if err := xml.Unmarshal(withoutElements(data, "numCache"), &cs); err != nil {
		return nil, err
	}

	ci := &ChartInfo{}

	// Title
	ci.Title = extractTitleText(cs.Chart.Title)

	// Legend
	if cs.Chart.Legend != nil && cs.Chart.Legend.LegendPos != nil {
		ci.Style.LegendPosition = mapLegendPos(cs.Chart.Legend.LegendPos.Val)
	}

	// Axes
	pa := cs.Chart.PlotArea
	catAxTitles, valAxTitles := extractAxisTitles(&pa)
	if len(catAxTitles) > 0 {
		ci.XAxisTitle = catAxTitles[0]
	}
	if len(valAxTitles) > 0 {
		ci.YAxisTitle = valAxTitles[0]
	}
	if len(valAxTitles) > 1 {
		ci.SecondaryYAxisTitle = valAxTitles[1]
	}

	// Collect all series from every chart subtype.
	var typeName string
	var allSeries []ChartSeriesInfo

	// Bar/Column
	for _, bc := range pa.BarCharts {
		dir := "column"
		if bc.BarDir != nil && bc.BarDir.Val == "bar" {
			dir = "bar"
		}
		typeName = appendTypeName(typeName, dir)
		for _, s := range bc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
			ci.Style.HasDataLabels = ci.Style.HasDataLabels || hasDataLabels(s.DLbls)
		}
	}
	for _, bc := range pa.Bar3DCharts {
		dir := "column3D"
		if bc.BarDir != nil && bc.BarDir.Val == "bar" {
			dir = "bar3D"
		}
		typeName = appendTypeName(typeName, dir)
		for _, s := range bc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}

	// Line
	for _, lc := range pa.LineCharts {
		typeName = appendTypeName(typeName, "line")
		for _, s := range lc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
			ci.Style.HasDataLabels = ci.Style.HasDataLabels || hasDataLabels(s.DLbls)
		}
	}
	for _, lc := range pa.Line3DCharts {
		typeName = appendTypeName(typeName, "line3D")
		for _, s := range lc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}

	// Pie / Doughnut
	for _, pc := range pa.PieCharts {
		typeName = appendTypeName(typeName, "pie")
		for _, s := range pc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}
	for _, pc := range pa.Pie3DCharts {
		typeName = appendTypeName(typeName, "pie3D")
		for _, s := range pc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}
	for _, pc := range pa.DoughnutCharts {
		typeName = appendTypeName(typeName, "doughnut")
		for _, s := range pc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}

	// Area
	for _, ac := range pa.AreaCharts {
		typeName = appendTypeName(typeName, "area")
		for _, s := range ac.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}
	for _, ac := range pa.Area3DCharts {
		typeName = appendTypeName(typeName, "area3D")
		for _, s := range ac.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}

	// Scatter
	for _, sc := range pa.ScatterCharts {
		typeName = appendTypeName(typeName, "scatter")
		for _, s := range sc.Series {
			allSeries = append(allSeries, makeScatterSeriesInfo(s))
			ci.Style.HasDataLabels = ci.Style.HasDataLabels || hasDataLabels(s.DLbls)
		}
	}

	// Bubble
	for _, bc := range pa.BubbleCharts {
		typeName = appendTypeName(typeName, "bubble")
		for _, s := range bc.Series {
			allSeries = append(allSeries, makeBubbleSeriesInfo(s))
		}
	}

	// Radar
	for _, rc := range pa.RadarCharts {
		typeName = appendTypeName(typeName, "radar")
		for _, s := range rc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}

	// Stock
	for _, sc := range pa.StockCharts {
		typeName = appendTypeName(typeName, "stock")
		for _, s := range sc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}

	// Surface
	for _, sc := range pa.SurfaceCharts {
		typeName = appendTypeName(typeName, "surface")
		for _, s := range sc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}
	for _, sc := range pa.Surface3DCharts {
		typeName = appendTypeName(typeName, "surface3D")
		for _, s := range sc.Series {
			allSeries = append(allSeries, makeSeriesInfo(s.xmlSeriesBase))
		}
	}

	if typeName == "" {
		typeName = "unknown"
	}
	ci.ChartType = typeName
	ci.Series = allSeries

	return ci, nil
}

// ─────────────────────────────────────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────────────────────────────────────

func extractTitleText(t *xmlChartTitle) string {
	if t == nil || t.Tx == nil {
		return ""
	}
	if t.Tx.Rich != nil {
		var parts []string
		for _, p := range t.Tx.Rich.Paragraphs {
			for _, r := range p.Runs {
				parts = append(parts, r.T)
			}
		}
		return strings.Join(parts, " ")
	}
	if t.Tx.StrRef != nil {
		// Title from a cell reference — return cached value if available.
		if t.Tx.StrRef.Cache != nil && len(t.Tx.StrRef.Cache.Pts) > 0 {
			return t.Tx.StrRef.Cache.Pts[0].V
		}
		return t.Tx.StrRef.F
	}
	return ""
}

func extractAxisTitles(pa *xmlPlotArea) (catTitles, valTitles []string) {
	for _, ax := range pa.CatAxes {
		if ax.Title != nil {
			catTitles = append(catTitles, extractTitleText((*xmlChartTitle)(convertAxisTitle(ax.Title))))
		}
	}
	for _, ax := range pa.DateAxes {
		if ax.Title != nil {
			catTitles = append(catTitles, extractTitleText((*xmlChartTitle)(convertAxisTitle(ax.Title))))
		}
	}
	for _, ax := range pa.ValAxes {
		if ax.Delete != nil && ax.Delete.Val == "1" {
			continue
		}
		if ax.Title != nil {
			valTitles = append(valTitles, extractTitleText((*xmlChartTitle)(convertAxisTitle(ax.Title))))
		}
	}
	return
}

// convertAxisTitle converts an xmlAxisTitle to an xmlChartTitle-compatible struct.
func convertAxisTitle(at *xmlAxisTitle) *xmlChartTitle {
	if at == nil || at.Tx == nil {
		return nil
	}
	return &xmlChartTitle{Tx: at.Tx}
}

func makeSeriesInfo(sb xmlSeriesBase) ChartSeriesInfo {
	si := ChartSeriesInfo{Index: sb.Idx.Val}
	if sb.Tx != nil {
		if sb.Tx.StrRef != nil {
			si.NameRef = sb.Tx.StrRef.F
			if sb.Tx.StrRef.Cache != nil && len(sb.Tx.StrRef.Cache.Pts) > 0 {
				si.Name = sb.Tx.StrRef.Cache.Pts[0].V
			} else {
				si.Name = sb.Tx.StrRef.F
			}
		} else if sb.Tx.V != "" {
			si.Name = sb.Tx.V
		}
	}
	if sb.Cat != nil {
		si.CategoriesRef = extractDataRef(sb.Cat)
	}
	if sb.Val != nil {
		si.ValuesRef = extractDataRef(sb.Val)
	}
	return si
}

func makeScatterSeriesInfo(s xmlScatterSer) ChartSeriesInfo {
	si := ChartSeriesInfo{Index: s.Idx.Val}
	if s.Tx != nil {
		if s.Tx.StrRef != nil {
			si.NameRef = s.Tx.StrRef.F
			if s.Tx.StrRef.Cache != nil && len(s.Tx.StrRef.Cache.Pts) > 0 {
				si.Name = s.Tx.StrRef.Cache.Pts[0].V
			} else {
				si.Name = s.Tx.StrRef.F
			}
		} else if s.Tx.V != "" {
			si.Name = s.Tx.V
		}
	}
	if s.XVal != nil {
		si.XValuesRef = extractDataRef(s.XVal)
	}
	if s.YVal != nil {
		si.ValuesRef = extractDataRef(s.YVal)
	}
	return si
}

func makeBubbleSeriesInfo(s xmlBubbleSer) ChartSeriesInfo {
	si := ChartSeriesInfo{Index: s.Idx.Val}
	if s.Tx != nil {
		if s.Tx.StrRef != nil {
			si.NameRef = s.Tx.StrRef.F
			if s.Tx.StrRef.Cache != nil && len(s.Tx.StrRef.Cache.Pts) > 0 {
				si.Name = s.Tx.StrRef.Cache.Pts[0].V
			} else {
				si.Name = s.Tx.StrRef.F
			}
		} else if s.Tx.V != "" {
			si.Name = s.Tx.V
		}
	}
	if s.XVal != nil {
		si.XValuesRef = extractDataRef(s.XVal)
	}
	if s.YVal != nil {
		si.ValuesRef = extractDataRef(s.YVal)
	}
	if s.BubbleSize != nil {
		si.BubbleSizeRef = extractDataRef(s.BubbleSize)
	}
	return si
}

func extractDataRef(d *xmlSerData) string {
	if d.NumRef != nil {
		return d.NumRef.F
	}
	if d.StrRef != nil {
		return d.StrRef.F
	}
	return ""
}

func hasDataLabels(dl *xmlDLbls) bool {
	return dl != nil && dl.ShowVal != nil && dl.ShowVal.Val != "0"
}

func mapLegendPos(v string) string {
	switch strings.ToLower(v) {
	case "b":
		return "bottom"
	case "t":
		return "top"
	case "l":
		return "left"
	case "r":
		return "right"
	case "tr":
		return "top-right"
	default:
		return v
	}
}

func appendTypeName(existing, newType string) string {
	if existing == "" {
		return newType
	}
	if existing == newType || strings.Contains(existing, newType) {
		return existing
	}
	return existing + "+" + newType // combo chart: e.g. "bar+line"
}

// cleanRef strips the sheet name from a cell reference for display purposes.
// e.g. "Sheet1!$B$1:$B$100" → "B1:B100" (for display)
var dollarStripper = regexp.MustCompile(`\$`)

func CleanRef(ref string) string {
	return dollarStripper.ReplaceAllString(ref, "")
}
