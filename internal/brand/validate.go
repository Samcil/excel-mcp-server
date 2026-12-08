package brand

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"math"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

// ValidationIssue describes one structural, relationship, formula, or geometry defect.
type ValidationIssue struct {
	Severity string `json:"severity"` // "error" or "warning"
	Category string `json:"category"` // "xml", "rels", "clipping", "overlap", "id_collision", "formula_error"
	Location string `json:"location"`
	Detail   string `json:"detail"`
}

// ValidationReport summarizes strict OOXML & geometry verification of an Office document.
type ValidationReport struct {
	Path                 string            `json:"path"`
	Format               string            `json:"format"`
	Valid                bool              `json:"valid"`
	Score                int               `json:"score"`
	XMLPartsChecked      int               `json:"xmlPartsChecked"`
	RelationshipsChecked int               `json:"relationshipsChecked"`
	SlidesOrSheets       int               `json:"slidesOrSheets"`
	UnfilledPlaceholders []string          `json:"unfilledPlaceholders,omitempty"`
	Issues               []ValidationIssue `json:"issues,omitempty"`
}

var (
	reRelTag = regexp.MustCompile(`<Relationship\b([^>]*)/?>`)
	reRelID  = regexp.MustCompile(`\bId="([^"]+)"`)
	reRelTgt = regexp.MustCompile(`\bTarget="([^"]+)"`)
	reRelMod = regexp.MustCompile(`\bTargetMode="([^"]+)"`)
)

// ValidateOOXML runs strict XML, OPC relationship, formula, and 2D bounding-box
// collision/clipping checks on any .pptx, .potx, .docx, .dotx, .xlsx, or .xltx file.
func ValidateOOXML(filePath string) (*ValidationReport, error) {
	raw, err := os.ReadFile(filePath)
	if err != nil {
		return nil, err
	}
	ext := strings.ToLower(filepath.Ext(filePath))
	rep := &ValidationReport{
		Path:   filePath,
		Format: strings.TrimPrefix(ext, "."),
		Valid:  true,
		Score:  100,
	}

	zr, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
	if err != nil {
		return nil, fmt.Errorf("invalid zip archive %s: %w", filepath.Base(filePath), err)
	}

	parts := make(map[string][]byte, len(zr.File))
	for _, f := range zr.File {
		if f.FileInfo().IsDir() {
			continue
		}
		rc, err := f.Open()
		if err != nil {
			continue
		}
		b, _ := io.ReadAll(rc)
		rc.Close()
		parts[strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")] = b
	}

	addIssue := func(sev, cat, loc, detail string) {
		rep.Issues = append(rep.Issues, ValidationIssue{
			Severity: sev, Category: cat, Location: loc, Detail: detail,
		})
		if sev == "error" {
			rep.Valid = false
			rep.Score = max(0, rep.Score-15)
		} else {
			rep.Score = max(0, rep.Score-4)
		}
	}

	if _, ok := parts["[Content_Types].xml"]; !ok {
		addIssue("error", "opc", "[Content_Types].xml", "Missing [Content_Types].xml")
	}
	if _, ok := parts["_rels/.rels"]; !ok {
		addIssue("error", "opc", "_rels/.rels", "Missing root _rels/.rels")
	}

	// 1. Strict XML well-formedness across every .xml and .rels entry.
	names := make([]string, 0, len(parts))
	for n := range parts {
		names = append(names, n)
	}
	slices.Sort(names)

	phSet := map[string]bool{}
	for _, name := range names {
		data := parts[name]
		if strings.HasSuffix(name, ".xml") || strings.HasSuffix(name, ".rels") {
			rep.XMLPartsChecked++
			if err := checkStrictXML(data); err != nil {
				addIssue("error", "xml", name, fmt.Sprintf("Malformed XML: %v", err))
			}
		}
		if strings.HasSuffix(name, ".rels") {
			baseDir := path.Dir(path.Dir(name))
			if name == "_rels/.rels" {
				baseDir = ""
			}
			seenIDs := map[string]bool{}
			for _, m := range reRelTag.FindAllSubmatch(data, -1) {
				attrs := string(m[1])
				rep.RelationshipsChecked++
				if idm := reRelID.FindStringSubmatch(attrs); idm != nil {
					if seenIDs[idm[1]] {
						addIssue("error", "rels", name, fmt.Sprintf("Duplicate Relationship Id %q", idm[1]))
					}
					seenIDs[idm[1]] = true
				}
				if mm := reRelMod.FindStringSubmatch(attrs); mm != nil && strings.EqualFold(mm[1], "External") {
					continue
				}
				tm := reRelTgt.FindStringSubmatch(attrs)
				if tm == nil {
					continue
				}
				tgt := tm[1]
				if strings.HasPrefix(tgt, "http://") || strings.HasPrefix(tgt, "https://") || strings.HasPrefix(tgt, "mailto:") {
					continue
				}
				var resolved string
				if strings.HasPrefix(tgt, "/") {
					resolved = strings.TrimPrefix(tgt, "/")
				} else if baseDir == "" || baseDir == "." {
					resolved = path.Clean(tgt)
				} else {
					resolved = path.Clean(baseDir + "/" + tgt)
				}
				if _, exists := parts[resolved]; !exists {
					addIssue("error", "rels", name, fmt.Sprintf("Broken relationship target %q (resolved %q not in archive)", tgt, resolved))
				}
			}
		}
	}

	// 2. Format-specific structural & geometric checks.
	switch ext {
	case ".pptx", ".potx", ".pptm", ".ppsx":
		validatePPTXGeometry(parts, rep, phSet, addIssue)
	case ".docx", ".dotx":
		validateDOCXStructure(parts, rep, phSet, addIssue)
	case ".xlsx", ".xltx", ".xlsm":
		validateXLSXFormulas(raw, rep, phSet, addIssue)
	}

	for k := range phSet {
		rep.UnfilledPlaceholders = append(rep.UnfilledPlaceholders, k)
	}
	slices.Sort(rep.UnfilledPlaceholders)
	return rep, nil
}

func checkStrictXML(data []byte) error {
	dec := xml.NewDecoder(bytes.NewReader(data))
	for {
		_, err := dec.Token()
		if err == io.EOF {
			return nil
		}
		if err != nil {
			return err
		}
	}
}

type shapeBox struct {
	name         string
	kind         string
	x, y, w, h   float64 // in points
	isBackground bool
	textLen      int
	maxFontPt    float64
}

var (
	reTopShapes = regexp.MustCompile(`(?s)<p:(sp|pic|graphicFrame)\b[^>]*>.*?</p:(?:sp|pic|graphicFrame)>`)
	reCNvIDName = regexp.MustCompile(`<p:cNvPr\b[^>]*\bid="(\d+)"[^>]*\bname="([^"]*)"`)
	reRunSz     = regexp.MustCompile(`\bsz="(\d+)"`)
)

func validatePPTXGeometry(parts map[string][]byte, rep *ValidationReport, phSet map[string]bool, addIssue func(sev, cat, loc, detail string)) {
	slideW, slideH := 960.0, 540.0
	if pres, ok := parts["ppt/presentation.xml"]; ok {
		if m := reSldSz.FindSubmatch(pres); m != nil {
			cx, _ := strconv.ParseFloat(string(m[1]), 64)
			cy, _ := strconv.ParseFloat(string(m[2]), 64)
			if cx > 0 && cy > 0 {
				slideW = cx / 12700.0
				slideH = cy / 12700.0
			}
		}
	}

	slideNames := []string{}
	for name := range parts {
		if strings.HasPrefix(name, "ppt/slides/slide") && strings.HasSuffix(name, ".xml") {
			slideNames = append(slideNames, name)
		}
	}
	slices.Sort(slideNames)
	rep.SlidesOrSheets = len(slideNames)

	isBgShapeName := func(name string, hasText, isPicOrFrame bool) bool {
		if isPicOrFrame || hasText {
			low := strings.ToLower(name)
			if strings.Contains(low, "watermark") {
				return true
			}
			return false
		}
		// Pure geometry shape without text (rules, accent bars, card backgrounds, ledger spines).
		return true
	}

	for _, sName := range slideNames {
		data := parts[sName]
		for _, tok := range extractJoinedPlaceholders(data, ".pptx") {
			phSet[tok] = true
		}

		seenIDs := map[string]string{}
		var fgBoxes []shapeBox

		for _, rawBlock := range reTopShapes.FindAll(data, -1) {
			blk := string(rawBlock)
			kind := "sp"
			if strings.HasPrefix(blk, "<p:pic") {
				kind = "pic"
			} else if strings.HasPrefix(blk, "<p:graphicFrame") {
				kind = "graphicFrame"
			}
			shName := kind
			if idm := reCNvIDName.FindStringSubmatch(blk); idm != nil {
				id, nm := idm[1], idm[2]
				shName = nm
				if prev, dup := seenIDs[id]; dup {
					addIssue("error", "id_collision", sName, fmt.Sprintf("Duplicate cNvPr id=%s (%q and %q)", id, prev, nm))
				}
				seenIDs[id] = nm
			}

			xm := reXfrmBox.FindStringSubmatch(blk)
			if xm == nil {
				continue
			}
			xEmu, _ := strconv.ParseFloat(xm[1], 64)
			yEmu, _ := strconv.ParseFloat(xm[2], 64)
			wEmu, _ := strconv.ParseFloat(xm[3], 64)
			hEmu, _ := strconv.ParseFloat(xm[4], 64)
			x, y, w, h := xEmu/12700.0, yEmu/12700.0, wEmu/12700.0, hEmu/12700.0

			var textBuf strings.Builder
			for _, tm := range reRunPPTX.FindAllStringSubmatch(blk, -1) {
				textBuf.WriteString(unescapeXML(tm[2]))
			}
			txt := strings.TrimSpace(textBuf.String())
			maxPt := 12.0
			for _, sm := range reRunSz.FindAllStringSubmatch(blk, -1) {
				if v, err := strconv.ParseFloat(sm[1], 64); err == nil && v/100.0 > maxPt {
					maxPt = v / 100.0
				}
			}

			isBg := isBgShapeName(shName, txt != "", kind != "sp")
			if isBg {
				continue
			}

			// Boundary clipping check (2.5 pt tolerance).
			if x < -2.5 || y < -2.5 || x+w > slideW+2.5 || y+h > slideH+2.5 {
				addIssue("error", "clipping", sName, fmt.Sprintf("Shape %q [%.1f, %.1f, %.1f×%.1f pt] exceeds slide canvas %.0f×%.0f pt", shName, x, y, w, h, slideW, slideH))
			}

			// Text box overflow check for plain text boxes (computed per paragraph <a:p> using that paragraph's own font size).
			if kind == "sp" && txt != "" && w > 20 && h > 8 {
				estLines := 0.0
				reqH := 0.0
				for _, para := range reParaPPTX.FindAllString(blk, -1) {
					var pTxt strings.Builder
					for _, tm := range reRunPPTX.FindAllStringSubmatch(para, -1) {
						pTxt.WriteString(unescapeXML(tm[2]))
					}
					runes := float64(len([]rune(strings.TrimSpace(pTxt.String()))))
					if runes == 0 {
						continue
					}
					pPt := 0.0
					for _, sm := range reRunSz.FindAllStringSubmatch(para, -1) {
						if v, err := strconv.ParseFloat(sm[1], 64); err == nil && v/100.0 > pPt {
							pPt = v / 100.0
						}
					}
					if pPt <= 0 {
						pPt = 11.0
					}
					avgCharW := pPt * 0.48
					charsPerLine := max(1.0, math.Floor(w/avgCharW))
					pLines := math.Ceil(runes / charsPerLine)
					estLines += pLines
					reqH += pLines * pPt * 1.18
				}
				if reqH > h*1.28 && estLines >= 2 {
					addIssue("warning", "text_overflow", sName, fmt.Sprintf("Shape %q estimated text height %.0f pt exceeds box height %.0f pt (%.0f est lines)", shName, reqH, h, estLines))
				}
			}

			fgBoxes = append(fgBoxes, shapeBox{name: shName, kind: kind, x: x, y: y, w: w, h: h, textLen: len([]rune(txt)), maxFontPt: maxPt})
		}

		// Pairwise foreground collision check.
		for i := 0; i < len(fgBoxes); i++ {
			for j := i + 1; j < len(fgBoxes); j++ {
				a, b := fgBoxes[i], fgBoxes[j]
				ix0 := math.Max(a.x, b.x)
				iy0 := math.Max(a.y, b.y)
				ix1 := math.Min(a.x+a.w, b.x+b.w)
				iy1 := math.Min(a.y+a.h, b.y+b.h)
				if ix1 > ix0+2.0 && iy1 > iy0+2.0 {
					inter := (ix1 - ix0) * (iy1 - iy0)
					minArea := math.Min(a.w*a.h, b.w*b.h)
					if minArea > 0 && inter/minArea > 0.03 {
						addIssue("error", "overlap", sName, fmt.Sprintf("Foreground overlap between %q and %q (%.0f%% of smaller shape)", a.name, b.name, (inter/minArea)*100))
					}
				}
			}
		}
	}
}

func validateDOCXStructure(parts map[string][]byte, rep *ValidationReport, phSet map[string]bool, addIssue func(sev, cat, loc, detail string)) {
	docBytes, ok := parts["word/document.xml"]
	if !ok {
		addIssue("error", "docx", "word/document.xml", "Missing word/document.xml")
		return
	}
	rep.SlidesOrSheets = 1
	for _, tok := range extractJoinedPlaceholders(docBytes, ".docx") {
		phSet[tok] = true
	}
	seenDocPr := map[string]bool{}
	for _, m := range regexp.MustCompile(`<wp:docPr\b[^>]*\bid="(\d+)"`).FindAllSubmatch(docBytes, -1) {
		id := string(m[1])
		if seenDocPr[id] {
			addIssue("error", "id_collision", "word/document.xml", fmt.Sprintf("Duplicate wp:docPr id=%s", id))
		}
		seenDocPr[id] = true
	}
}

func validateXLSXFormulas(raw []byte, rep *ValidationReport, phSet map[string]bool, addIssue func(sev, cat, loc, detail string)) {
	f, err := excelize.OpenReader(bytes.NewReader(raw))
	if err != nil {
		addIssue("error", "xlsx", "workbook", fmt.Sprintf("excelize open failed: %v", err))
		return
	}
	defer f.Close()

	sheets := f.GetSheetList()
	rep.SlidesOrSheets = len(sheets)
	errPrefixes := []string{"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}

	for _, sh := range sheets {
		rows, _ := f.GetRows(sh)
		for rIdx, row := range rows {
			for cIdx := 0; cIdx < len(row)+2; cIdx++ {
				cell, _ := excelize.CoordinatesToCellName(cIdx+1, rIdx+1)
				if cIdx < len(row) {
					for _, tok := range rePlaceholder.FindAllString(row[cIdx], -1) {
						phSet[tok] = true
					}
				}
				formula, _ := f.GetCellFormula(sh, cell)
				if formula != "" {
					val, calcErr := f.CalcCellValue(sh, cell)
					if calcErr != nil {
						addIssue("error", "formula_error", sh+"!"+cell, fmt.Sprintf("Formula %q eval error: %v", formula, calcErr))
						continue
					}
					for _, ep := range errPrefixes {
						if strings.HasPrefix(strings.TrimSpace(val), ep) {
							addIssue("error", "formula_error", sh+"!"+cell, fmt.Sprintf("Formula %q evaluated to %s", formula, val))
						}
					}
				}
			}
		}
	}
}
