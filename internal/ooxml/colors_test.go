package ooxml

import (
	"strconv"
	"testing"
)

func intp(i int) *int { return &i }

// within1 compares two #RRGGBB colours allowing one step per channel: Excel
// rounds through integer HLS, this code through float64.
func within1(t *testing.T, got, want string) {
	t.Helper()
	if len(got) != 7 || len(want) != 7 {
		t.Fatalf("got %q, want %q", got, want)
	}
	for i := 1; i < 7; i += 2 {
		g, _ := strconv.ParseUint(got[i:i+2], 16, 8)
		w, _ := strconv.ParseUint(want[i:i+2], 16, 8)
		if d := int(g) - int(w); d < -1 || d > 1 {
			t.Fatalf("got %s, want %s", got, want)
		}
	}
}

func TestThemeTintMatchesExcelPalette(t *testing.T) {
	// The Office 2007 theme's accent1 (4F81BD) and the shades Excel's colour
	// picker offers for it, with the tints Excel writes for them.
	pal := &palette{theme: [12]string{"FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD"}, indexed: defaultIndexed}
	cases := []struct {
		tint float64
		want string
	}{
		{0, "#4F81BD"},
		{0.7999816888943144, "#DBE5F1"},
		{0.5999938962981048, "#B8CCE4"},
		{0.3999755851924192, "#95B3D7"},
		{-0.249977111117893, "#366092"},
		{-0.499984740745262, "#244062"},
	}
	for _, c := range cases {
		within1(t, pal.resolve(&xmlColor{Theme: intp(4), Tint: c.tint}), c.want)
	}
	// White darkened 15% and black lightened 50%: the greys of default styles.
	within1(t, pal.resolve(&xmlColor{Theme: intp(0), Tint: -0.1499984740745262}), "#D9D9D9")
	within1(t, pal.resolve(&xmlColor{Theme: intp(1), Tint: 0.499984740745262}), "#808080")
}

func TestThemeIndexSwapsLightAndDark(t *testing.T) {
	theme, err := readTheme([]byte(`<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
<a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>
<a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4>
<a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6>
<a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink>
</a:clrScheme></a:themeElements></a:theme>`))
	if err != nil {
		t.Fatal(err)
	}
	want := [12]string{"FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080"}
	if theme != want {
		t.Fatalf("theme = %v\nwant    %v", theme, want)
	}
}

func TestIndexedAndRGBColours(t *testing.T) {
	pal := &palette{theme: defaultTheme, indexed: defaultIndexed}
	cases := []struct {
		c    *xmlColor
		want string
	}{
		{&xmlColor{RGB: "FFC6EFCE"}, "#C6EFCE"},
		{&xmlColor{RGB: "00ff0000"}, "#FF0000"}, // alpha ignored, case normalised
		{&xmlColor{RGB: "1F497D"}, "#1F497D"},
		{&xmlColor{Indexed: intp(10)}, "#FF0000"},
		{&xmlColor{Indexed: intp(22)}, "#C0C0C0"},
		{&xmlColor{Indexed: intp(64)}, ""}, // system foreground: automatic
		{&xmlColor{Auto: "1"}, ""},
		{nil, ""},
		{&xmlColor{RGB: "FF4F81BD", Tint: 0.7999816888943144}, "#DBE5F1"},
	}
	for _, c := range cases {
		got := pal.resolve(c.c)
		if c.want == "" || got == "" {
			if got != c.want {
				t.Errorf("resolve(%+v) = %q, want %q", c.c, got, c.want)
			}
			continue
		}
		within1(t, got, c.want)
	}
	custom := &palette{theme: defaultTheme, indexed: []string{"123456"}}
	if got := custom.resolve(&xmlColor{Indexed: intp(0)}); got != "#123456" {
		t.Errorf("custom indexed palette: %q", got)
	}
}

func TestPatternFillAveragesWithBackground(t *testing.T) {
	pal := &palette{theme: defaultTheme, indexed: defaultIndexed}
	var f xmlFill
	f.Pattern = &struct {
		Type string    `xml:"patternType,attr"`
		Fg   *xmlColor `xml:"fgColor"`
		Bg   *xmlColor `xml:"bgColor"`
	}{Type: "gray125", Fg: &xmlColor{RGB: "FF000000"}}
	if got := fillColor(&f, pal); got != "#7F7F7F" {
		t.Errorf("gray125 over white = %s, want #7F7F7F", got)
	}
	f.Pattern.Type = "solid"
	if got := fillColor(&f, pal); got != "#000000" {
		t.Errorf("solid = %s", got)
	}
	f.Pattern.Type = "none"
	if got := fillColor(&f, pal); got != "" {
		t.Errorf("none = %q", got)
	}
}
