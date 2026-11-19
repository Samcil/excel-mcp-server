package pptx

import (
	"math"
	"strconv"
	"strings"
)

// parseChart reads a c:chartSpace part: type, title, and each series' name,
// categories and values from the caches PowerPoint stores beside the
// embedded workbook, so no workbook is opened.
func parseChart(doc *node) *Chart {
	ch := &Chart{}
	chart := doc.child("chart")
	plot := chart.child("plotArea")
	var types []string
	if plot != nil {
		for _, k := range plot.Kids {
			if !strings.HasSuffix(k.Local, "Chart") {
				continue
			}
			types = append(types, chartTypeName(k))
			for _, ser := range k.children("ser") {
				ch.Series = append(ch.Series, series(ser))
			}
		}
	}
	ch.Type = strings.Join(types, " + ")
	if ch.Type == "" {
		ch.Type = "unknown"
	}
	if t := chart.child("title"); t != nil && chart.child("autoTitleDeleted").attr("val") != "1" {
		ch.Title = titleText(t)
		if ch.Title == "" && len(ch.Series) == 1 {
			ch.Title = ch.Series[0].Name // PowerPoint shows the series name as the automatic title
		}
	}
	return ch
}

func chartTypeName(n *node) string {
	base := strings.TrimSuffix(n.Local, "Chart")
	three := strings.HasSuffix(base, "3D")
	base = strings.TrimSuffix(base, "3D")
	switch base {
	case "bar":
		if n.child("barDir").attr("val") != "bar" {
			base = "column"
		}
	case "ofPie":
		base = "pie of pie"
		if n.child("ofPieType").attr("val") == "bar" {
			base = "bar of pie"
		}
	}
	switch g := n.child("grouping").attr("val"); g {
	case "stacked":
		base = "stacked " + base
	case "percentStacked":
		base = "100% stacked " + base
	}
	if n.Local == "scatterChart" {
		if s := n.child("scatterStyle").attr("val"); strings.Contains(s, "line") || strings.Contains(s, "smooth") {
			base = "scatter with lines"
		}
	}
	if three {
		base = "3-D " + base
	}
	return base
}

func series(ser *node) Series {
	s := Series{Name: seriesName(ser.child("tx"))}
	cat := ser.child("cat")
	if cat == nil {
		cat = ser.child("xVal")
	}
	s.Categories = cacheValues(cat)
	val := ser.child("val")
	if val == nil {
		val = ser.child("yVal")
	}
	s.Values = cacheValues(val)
	return s
}

func seriesName(tx *node) string {
	if tx == nil {
		return ""
	}
	if v := tx.value("v"); v != "" {
		return v
	}
	if vals := cacheValues(tx); len(vals) > 0 {
		return strings.Join(vals, " ")
	}
	return ""
}

// cacheValues reads the point cache under a data reference: strRef/strCache,
// numRef/numCache, numLit/strLit, or the last level of a multi-level category.
// Points missing from the cache come back as "".
func cacheValues(ref *node) []string {
	if ref == nil {
		return nil
	}
	var cache *node
	numeric := false
	for _, name := range []string{"numCache", "numLit"} {
		if c := ref.find(name); c != nil {
			cache, numeric = c, true
			break
		}
	}
	if cache == nil {
		for _, name := range []string{"strCache", "strLit"} {
			if c := ref.find(name); c != nil {
				cache = c
				break
			}
		}
	}
	if cache == nil {
		if mc := ref.find("multiLvlStrCache"); mc != nil {
			if lvls := mc.children("lvl"); len(lvls) > 0 {
				// The first level is the innermost, which labels each point;
				// the point count lives on the cache, not the level.
				cache = &node{Kids: lvls[0].Kids}
				if count := mc.child("ptCount"); count != nil {
					cache.Kids = append([]*node{count}, cache.Kids...)
				}
			}
		}
	}
	if cache == nil {
		return nil
	}
	n, _ := strconv.Atoi(cache.child("ptCount").attr("val"))
	pts := cache.children("pt")
	for _, pt := range pts {
		if i, err := strconv.Atoi(pt.attr("idx")); err == nil && i >= n {
			n = i + 1
		}
	}
	out := make([]string, n)
	for _, pt := range pts {
		i, err := strconv.Atoi(pt.attr("idx"))
		if err != nil || i < 0 || i >= n {
			continue
		}
		v := pt.value("v")
		if numeric {
			v = tidyNumber(v)
		}
		out[i] = v
	}
	return out
}

// tidyNumber rewrites a cached double ("4.2000000000000003E-2") in its
// shortest exact form ("0.042").
func tidyNumber(s string) string {
	f, err := strconv.ParseFloat(s, 64)
	if err != nil {
		return s
	}
	if a := math.Abs(f); a != 0 && (a < 1e-6 || a >= 1e15) {
		return strconv.FormatFloat(f, 'g', -1, 64)
	}
	return strconv.FormatFloat(f, 'f', -1, 64)
}

func titleText(t *node) string {
	tx := t.child("tx")
	if tx == nil {
		return ""
	}
	if rich := tx.child("rich"); rich != nil {
		text, _ := textOf(rich, nil)
		return strings.Join(strings.Fields(text), " ")
	}
	return seriesName(tx)
}
