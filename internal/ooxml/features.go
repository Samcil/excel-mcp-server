package ooxml

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"slices"
	"strconv"
	"strings"

	"office-mcp/internal/excel"
)

// Sheet features (merges, validation, conditional formats, panes, protection,
// hyperlinks) live in the worksheet part around <sheetData>, which is nearly
// all of the part's size. The part is decompressed once, <sheetData> is cut
// out by byte search, and only the small remainder is parsed as XML.
// Comments and pictures come from their own parts, reached through the
// sheet's relationships.

type xmlSheetFeatures struct {
	SheetViews struct {
		View []struct {
			Pane *struct {
				XSplit      float64 `xml:"xSplit,attr"`
				YSplit      float64 `xml:"ySplit,attr"`
				TopLeftCell string  `xml:"topLeftCell,attr"`
				State       string  `xml:"state,attr"`
			} `xml:"pane"`
		} `xml:"sheetView"`
	} `xml:"sheetViews"`
	SheetProtection *xmlSheetProtectionEl `xml:"sheetProtection"`
	MergeCells      struct {
		Cells []struct {
			Ref string `xml:"ref,attr"`
		} `xml:"mergeCell"`
	} `xml:"mergeCells"`
	Hyperlinks      *xmlHyperlinksEl `xml:"hyperlinks"`
	DataValidations struct {
		Rules []xmlDataValidation `xml:"dataValidation"`
	} `xml:"dataValidations"`
	Conditional []struct {
		Sqref string `xml:"sqref,attr"`
		Rules []struct {
			Type     string   `xml:"type,attr"`
			Operator string   `xml:"operator,attr"`
			Formula  []string `xml:"formula"`
			ExtIDs   []string `xml:"extLst>ext>id"`
		} `xml:"cfRule"`
	} `xml:"conditionalFormatting"`
	Drawing *struct {
		RID string `xml:"id,attr"`
	} `xml:"drawing"`
	ExtLst struct {
		Ext []struct {
			DataValidations struct {
				Rules []xmlDataValidation `xml:"dataValidation"`
			} `xml:"dataValidations"`
			// x14 conditional formats: rules reading other sheets, and the
			// extended half of data bars and icon sets (matched by id).
			Conditional []struct {
				Sqref string `xml:"sqref"`
				Rules []struct {
					ID       string   `xml:"id,attr"`
					Type     string   `xml:"type,attr"`
					Operator string   `xml:"operator,attr"`
					Formula  []string `xml:"f"`
				} `xml:"cfRule"`
			} `xml:"conditionalFormattings>conditionalFormatting"`
		} `xml:"ext"`
	} `xml:"extLst"`
}

// xmlDataValidation covers both the classic form (sqref attribute, formula1
// text) and the x14 extension form (xm:sqref element, x14:formula1/xm:f),
// which Excel uses when a list points at another sheet.
type xmlDataValidation struct {
	Type     string       `xml:"type,attr"`
	Operator string       `xml:"operator,attr"`
	Sqref    string       `xml:"sqref,attr"`
	Prompt   string       `xml:"prompt,attr"`
	Error    string       `xml:"error,attr"`
	SqrefEl  string       `xml:"sqref"`
	Formula1 xmlDVFormula `xml:"formula1"`
	Formula2 xmlDVFormula `xml:"formula2"`
}

// xmlDVFormula is a validation bound: text in the classic form, an <xm:f>
// child in the extension form.
type xmlDVFormula struct {
	Text string `xml:",chardata"`
	F    string `xml:"f"`
}

func (f xmlDVFormula) String() string { return firstNonEmpty(f.F, strings.TrimSpace(f.Text)) }

// SheetFeatures reads a worksheet's non-value features.
func (p *Package) SheetFeatures(sheet string) (*excel.SheetFeatures, error) {
	entry, err := p.Sheet(sheet)
	if err != nil {
		return nil, err
	}
	if entry.IsChart {
		return nil, fmt.Errorf("%q is a chart sheet and has no cells", sheet)
	}
	rc, err := p.open(entry.Part)
	if err != nil {
		return nil, err
	}
	data, err := io.ReadAll(rc)
	rc.Close()
	if err != nil {
		return nil, fmt.Errorf("%s: %w", entry.Part, err)
	}
	var doc xmlSheetFeatures
	if err := xml.Unmarshal(withoutSheetData(data), &doc); err != nil {
		return nil, fmt.Errorf("%s: %w", entry.Part, err)
	}
	rels, _ := readRels(p.files, relsPathFor(entry.Part))
	target := func(rid string) string {
		for _, r := range rels {
			if r.ID == rid {
				return resolveRelativePath(entry.Part, r.Target)
			}
		}
		return ""
	}

	out := &excel.SheetFeatures{}
	for _, v := range doc.SheetViews.View {
		if v.Pane != nil && (v.Pane.State == "frozen" || v.Pane.State == "frozenSplit") {
			out.FreezePanes = &excel.FreezePanes{FrozenRows: int(v.Pane.YSplit), FrozenCols: int(v.Pane.XSplit), TopLeftCell: v.Pane.TopLeftCell}
			break
		}
	}
	if sp := doc.SheetProtection; sp != nil && attrTrueDefault(sp.Sheet, false) {
		out.Protection = excel.SheetProtection{Protected: true, PasswordProtected: sp.Password != "" || sp.HashValue != ""}
	}
	if err := p.addMerges(sheet, doc, out); err != nil {
		return nil, err
	}
	if doc.Hyperlinks != nil {
		for _, h := range doc.Hyperlinks.Hyperlink {
			link := excel.Hyperlink{Cell: h.Ref, SubAddress: h.Location, DisplayText: h.Display, ScreenTip: h.Tooltip}
			for _, r := range rels {
				if r.ID == h.RID && h.RID != "" {
					link.Address = r.Target
				}
			}
			out.Hyperlinks = append(out.Hyperlinks, link)
		}
	}
	rules := doc.DataValidations.Rules
	for _, e := range doc.ExtLst.Ext {
		rules = append(rules, e.DataValidations.Rules...)
	}
	for _, dv := range rules {
		out.DataValidations = append(out.DataValidations, excel.DataValidationRule{
			Range:        strings.TrimSpace(firstNonEmpty(dv.Sqref, dv.SqrefEl)),
			Type:         firstNonEmpty(dv.Type, "any"),
			Operator:     dv.Operator,
			Formula1:     dv.Formula1.String(),
			Formula2:     dv.Formula2.String(),
			InputMessage: dv.Prompt,
			ErrorMessage: dv.Error,
		})
	}
	extended := map[string]bool{} // x14 ids already reported through their classic rule
	for _, cf := range doc.Conditional {
		for _, r := range cf.Rules {
			for _, id := range r.ExtIDs {
				extended[id] = true
			}
			out.ConditionalFormats = append(out.ConditionalFormats, excel.ConditionalFormatRule{
				Range: cf.Sqref, Type: r.Type, Operator: r.Operator, Formula: strings.Join(r.Formula, "; "),
			})
		}
	}
	for _, e := range doc.ExtLst.Ext {
		for _, cf := range e.Conditional {
			for _, r := range cf.Rules {
				if r.ID != "" && extended[r.ID] {
					continue
				}
				out.ConditionalFormats = append(out.ConditionalFormats, excel.ConditionalFormatRule{
					Range: strings.TrimSpace(cf.Sqref), Type: r.Type, Operator: r.Operator, Formula: strings.Join(r.Formula, "; "),
				})
			}
		}
	}
	threaded := map[string]bool{}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/threadedComment") {
			cs, err := p.threadedComments(resolveRelativePath(entry.Part, r.Target))
			if err != nil {
				out.Unsupported = append(out.Unsupported, "threaded comments ("+err.Error()+")")
				continue
			}
			for _, c := range cs {
				threaded[c.Cell] = true
			}
			out.Comments = append(out.Comments, cs...)
		}
	}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/comments") {
			cs, err := p.legacyComments(resolveRelativePath(entry.Part, r.Target))
			if err != nil {
				out.Unsupported = append(out.Unsupported, "comments ("+err.Error()+")")
				continue
			}
			for _, c := range cs {
				if !threaded[c.Cell] { // Excel writes a placeholder note beside each threaded comment
					out.Comments = append(out.Comments, c)
				}
			}
		}
	}
	if doc.Drawing != nil {
		if part := target(doc.Drawing.RID); part != "" {
			pics, err := p.pictures(part)
			if err != nil {
				out.Unsupported = append(out.Unsupported, "pictures ("+err.Error()+")")
			}
			out.Pictures = pics
		}
	}
	return out, nil
}

// withoutSheetData returns the worksheet XML with its <sheetData> element
// removed.
func withoutSheetData(data []byte) []byte { return withoutElements(data, "sheetData") }

// withoutElements removes every element with the given local name (in any
// namespace prefix) and its content, by byte search: for bulky caches that
// would otherwise be parsed only to be thrown away.
func withoutElements(data []byte, local string) []byte {
	var out []byte
	rest := data
	for {
		start, prefix := findOpenTag(rest, local)
		if start < 0 {
			break
		}
		end := elementEnd(rest, start, prefix+local)
		if end < 0 {
			break
		}
		out = append(out, rest[:start]...)
		rest = rest[end:]
	}
	if out == nil {
		return data
	}
	return append(out, rest...)
}

// findOpenTag finds "<local" or "<prefix:local" followed by a delimiter.
func findOpenTag(data []byte, local string) (int, string) {
	from := 0
	for {
		i := bytes.Index(data[from:], []byte(local))
		if i < 0 {
			return -1, ""
		}
		i += from
		after := i + len(local)
		if after < len(data) && bytes.IndexByte([]byte("> /\t\n\r"), data[after]) >= 0 {
			j := i - 1
			for j >= 0 && data[j] != '<' && data[j] != '>' && data[j] != ' ' && data[j] != '/' {
				j--
			}
			if j >= 0 && data[j] == '<' {
				prefix := string(data[j+1 : i])
				if prefix == "" || strings.HasSuffix(prefix, ":") {
					return j, prefix
				}
			}
		}
		from = after
	}
}

// elementEnd returns the index just past the element named qname starting at
// start: its closing tag, or the end of a self-closing open tag.
func elementEnd(data []byte, start int, qname string) int {
	gt := bytes.IndexByte(data[start:], '>')
	if gt < 0 {
		return -1
	}
	gt += start
	if data[gt-1] == '/' {
		return gt + 1
	}
	closeTag := []byte("</" + qname + ">")
	end := bytes.Index(data[gt:], closeTag)
	if end < 0 {
		return -1
	}
	return gt + end + len(closeTag)
}

// unmarshalPartWithout parses a part after removing the named elements.
func unmarshalPartWithout(files map[string]*zip.File, name, local string, out any) error {
	f, ok := files[name]
	if !ok {
		return fmt.Errorf("part %s not found", name)
	}
	rc, err := f.Open()
	if err != nil {
		return err
	}
	data, err := io.ReadAll(rc)
	rc.Close()
	if err != nil {
		return err
	}
	return xml.Unmarshal(withoutElements(data, local), out)
}

// maxAnchorGridCells bounds the grid read to fetch merge anchor values.
const maxAnchorGridCells = 2_000_000

func (p *Package) addMerges(sheet string, doc xmlSheetFeatures, out *excel.SheetFeatures) error {
	var anchors excel.Rect
	var rects []excel.Rect
	for _, mc := range doc.MergeCells.Cells {
		r, err := excel.ParseRect(mc.Ref)
		if err != nil {
			continue
		}
		rects = append(rects, r)
		anchors = anchors.Union(excel.Rect{Col1: r.Col1, Row1: r.Row1, Col2: r.Col1, Row2: r.Row1})
	}
	if len(rects) == 0 {
		return nil
	}
	values := map[[2]int]string{}
	if anchors.Cells() <= maxAnchorGridCells {
		g, err := p.ReadCells(sheet, anchors, excel.Values)
		if err != nil {
			return err
		}
		for _, r := range rects {
			values[[2]int{r.Col1, r.Row1}] = g.At(r.Col1, r.Row1).Value
		}
	} else { // anchors too far apart to read as one grid
		want := map[[2]int]bool{}
		for _, r := range rects {
			want[[2]int{r.Col1, r.Row1}] = true
		}
		err := p.scan(sheet, anchors.Row2, false, func(col, row int, c excel.Cell) {
			if want[[2]int{col, row}] {
				values[[2]int{col, row}] = c.Value
			}
		})
		if err != nil {
			return err
		}
	}
	for _, r := range rects {
		out.MergedCells = append(out.MergedCells, excel.MergedCell{Range: r.String(), Value: values[[2]int{r.Col1, r.Row1}]})
	}
	return nil
}

func (p *Package) legacyComments(part string) ([]excel.CellComment, error) {
	var doc struct {
		Authors []string `xml:"authors>author"`
		List    []struct {
			Ref      string     `xml:"ref,attr"`
			AuthorID int        `xml:"authorId,attr"`
			Text     xmlRichStr `xml:"text"`
		} `xml:"commentList>comment"`
	}
	if err := unmarshalPart(p.files, part, &doc); err != nil {
		return nil, err
	}
	out := make([]excel.CellComment, 0, len(doc.List))
	for _, c := range doc.List {
		cc := excel.CellComment{Cell: c.Ref, Text: strings.TrimSpace(c.Text.String())}
		if c.AuthorID >= 0 && c.AuthorID < len(doc.Authors) {
			cc.Author = doc.Authors[c.AuthorID]
		}
		out = append(out, cc)
	}
	return out, nil
}

func (p *Package) threadedComments(part string) ([]excel.CellComment, error) {
	var doc struct {
		List []struct {
			Ref      string `xml:"ref,attr"`
			PersonID string `xml:"personId,attr"`
			Text     string `xml:"text"`
		} `xml:"threadedComment"`
	}
	if err := unmarshalPart(p.files, part, &doc); err != nil {
		return nil, err
	}
	people := p.persons()
	out := make([]excel.CellComment, 0, len(doc.List))
	for _, c := range doc.List {
		out = append(out, excel.CellComment{Cell: c.Ref, Author: people[c.PersonID], Text: strings.TrimSpace(c.Text), Threaded: true})
	}
	return out, nil
}

// persons maps threaded-comment person ids to display names.
func (p *Package) persons() map[string]string {
	out := map[string]string{}
	for name := range p.files {
		if !strings.HasPrefix(name, "xl/persons/") || !strings.HasSuffix(name, ".xml") {
			continue
		}
		var doc struct {
			People []struct {
				ID   string `xml:"id,attr"`
				Name string `xml:"displayName,attr"`
			} `xml:"person"`
		}
		if unmarshalPart(p.files, name, &doc) == nil {
			for _, pp := range doc.People {
				out[pp.ID] = pp.Name
			}
		}
	}
	return out
}

func (p *Package) pictures(drawing string) ([]excel.PictureInfo, error) {
	var doc struct {
		Two []xmlPicAnchor `xml:"twoCellAnchor"`
		One []xmlPicAnchor `xml:"oneCellAnchor"`
		Abs []xmlPicAnchor `xml:"absoluteAnchor"`
	}
	if err := unmarshalPart(p.files, drawing, &doc); err != nil {
		return nil, err
	}
	rels, _ := readRels(p.files, relsPathFor(drawing))
	var out []excel.PictureInfo
	for _, a := range slices.Concat(doc.Two, doc.One, doc.Abs) {
		anchor := ""
		if a.From != nil {
			anchor = excel.CellName(a.From.Col+1, a.From.Row+1)
		}
		for _, pic := range a.pics() {
			info := excel.PictureInfo{Name: pic.Props.Name, AltText: pic.Props.Descr, AnchorCell: anchor}
			for _, r := range rels {
				if r.ID == pic.Blip.Embed {
					info.Extension = strings.ToLower(path.Ext(r.Target))
				}
			}
			out = append(out, info)
		}
	}
	return out, nil
}

type xmlPic struct {
	Props struct {
		Name  string `xml:"name,attr"`
		Descr string `xml:"descr,attr"`
	} `xml:"nvPicPr>cNvPr"`
	Blip struct {
		Embed string `xml:"embed,attr"`
	} `xml:"blipFill>blip"`
}

// xmlPicGroup is a drawing group, which may nest further groups.
type xmlPicGroup struct {
	Pics   []xmlPic      `xml:"pic"`
	Groups []xmlPicGroup `xml:"grpSp"`
}

type xmlPicAnchor struct {
	From *struct {
		Col int `xml:"col"`
		Row int `xml:"row"`
	} `xml:"from"`
	xmlPicGroup
}

func (g xmlPicGroup) pics() []xmlPic {
	out := slices.Clone(g.Pics)
	for _, sub := range g.Groups {
		out = append(out, sub.pics()...)
	}
	return out
}

// xmlRichStr is comment text: plain <t> or rich-text runs <r><t>.
type xmlRichStr struct {
	T    string   `xml:"t"`
	Runs []string `xml:"r>t"`
}

func (s xmlRichStr) String() string { return s.T + strings.Join(s.Runs, "") }

func firstNonEmpty(vals ...string) string {
	for _, v := range vals {
		if v != "" {
			return v
		}
	}
	return ""
}

// attrTrueDefault interprets an optional OOXML boolean attribute.
func attrTrueDefault(v string, def bool) bool {
	if v == "" {
		return def
	}
	b, err := strconv.ParseBool(v)
	if err != nil {
		return attrTrue(v)
	}
	return b
}
