package ppttools_test

import (
	"context"
	"encoding/base64"
	"encoding/json"
	"path/filepath"
	"strings"
	"testing"

	"github.com/mark3labs/mcp-go/client"
	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/pptx/pptxtest"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
	"office-mcp/internal/tools/ppttools"
)

var ctx = context.Background()

// newClient serves the PowerPoint tools in process, so calls go through the
// same argument decoding and result encoding a real client sees.
func newClient(t *testing.T, opts store.Options) *client.Client {
	t.Helper()
	st := store.New(opts)
	t.Cleanup(st.Close)
	s := server.NewMCPServer("test", "0", server.WithToolCapabilities(false))
	ppttools.Register(s, &tool.Env{Store: st})
	c, err := client.NewInProcessClient(s)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { c.Close() })
	if err := c.Start(ctx); err != nil {
		t.Fatal(err)
	}
	if _, err := c.Initialize(ctx, mcp.InitializeRequest{}); err != nil {
		t.Fatal(err)
	}
	return c
}

func fixture(t *testing.T) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), "fixture deck.pptx")
	if err := pptxtest.Write(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func call(t *testing.T, c *client.Client, name string, args map[string]any) *mcp.CallToolResult {
	t.Helper()
	req := mcp.CallToolRequest{}
	req.Params.Name = name
	req.Params.Arguments = args
	res, err := c.CallTool(ctx, req)
	if err != nil {
		t.Fatal(err)
	}
	return res
}

func text(res *mcp.CallToolResult) string {
	var b strings.Builder
	for _, c := range res.Content {
		if tc, ok := c.(mcp.TextContent); ok {
			b.WriteString(tc.Text + "\n")
		}
	}
	return b.String()
}

func images(res *mcp.CallToolResult) []mcp.ImageContent {
	var out []mcp.ImageContent
	for _, c := range res.Content {
		if ic, ok := c.(mcp.ImageContent); ok {
			out = append(out, ic)
		}
	}
	return out
}

func mustContain(t *testing.T, got string, wants ...string) {
	t.Helper()
	for _, w := range wants {
		if !strings.Contains(got, w) {
			t.Errorf("output lacks %q:\n%s", w, got)
		}
	}
}

func TestToolsListed(t *testing.T) {
	c := newClient(t, store.Options{})
	list, err := c.ListTools(ctx, mcp.ListToolsRequest{})
	if err != nil {
		t.Fatal(err)
	}
	var names []string
	for _, tl := range list.Tools {
		names = append(names, tl.Name)
		if tl.Annotations.ReadOnlyHint == nil || !*tl.Annotations.ReadOnlyHint {
			t.Errorf("%s should be read-only", tl.Name)
		}
		b, _ := json.Marshal(tl)
		schema := string(b)
		wants := map[string][]string{
			"pptx_inspect": {"path", "format"},
			"pptx_read":    {"path", "slides", "includePictures", "format"},
			"pptx_find":    {"path", "query", "regex", "caseSensitive", "slides", "maxResults", "format"},
			"pptx_render":  {"path", "slides", "width"},
		}[tl.Name]
		for _, w := range wants {
			if !strings.Contains(schema, `"`+w+`":{`) {
				t.Errorf("%s schema lacks %s: %s", tl.Name, w, schema)
			}
		}
		if !strings.Contains(schema, `"required":["path"`) {
			t.Errorf("%s schema lacks path: %s", tl.Name, schema)
		}
	}
	if got := strings.Join(names, ","); got != "pptx_find,pptx_inspect,pptx_read,pptx_render" {
		t.Errorf("tools = %s", got)
	}
}

func TestInspect(t *testing.T) {
	c := newClient(t, store.Options{})
	path := fixture(t)
	res := call(t, c, "pptx_inspect", map[string]any{"path": path})
	if res.IsError {
		t.Fatal(text(res))
	}
	mustContain(t, text(res),
		"**5 slides** · 16:9 landscape, 960 × 540 pt",
		"Author: Test Author", "Company: Example Ltd",
		"| Main | 1–2 |", "| Back matter | 3–5 |",
		"| 1 | Quarterly Review | Title Slide | Main | title |  |  | 1 | 2 text |",
		"| 3 | Appendix | Section Header | Back matter | section_header | hidden |",
		"| 2 | Performance | Title and Content | Main | data |  | yes | 2 | 2 text, 1 table |",
		"| 4 | Allocation | Title Only | Back matter | data |  |  |  | 2 text, 1 chart, 1 picture, 1 group |",
		"| 5 |  | Blank | Back matter | blank |",
		"section_header: [3]", "hidden: [3]",
		"pptx_read with slides [2, 4]",
	)

	res = call(t, c, "pptx_inspect", map[string]any{"path": path, "format": "json"})
	var got struct {
		Orientation string
		Slides      []struct {
			Number       int
			Role         string
			Hidden       bool
			HasNotes     bool
			CommentCount int
		}
	}
	if err := json.Unmarshal([]byte(text(res)), &got); err != nil {
		t.Fatalf("%v: %s", err, text(res))
	}
	if got.Orientation != "landscape" || len(got.Slides) != 5 || got.Slides[2].Role != "section_header" ||
		!got.Slides[2].Hidden || !got.Slides[1].HasNotes || got.Slides[1].CommentCount != 2 {
		t.Errorf("json = %+v", got)
	}
}

func TestRead(t *testing.T) {
	c := newClient(t, store.Options{})
	path := fixture(t)
	res := call(t, c, "pptx_read", map[string]any{"path": path, "slides": []int{2, 4}})
	if res.IsError {
		t.Fatal(text(res))
	}
	out := text(res)
	mustContain(t, out,
		"## Slide 2: Performance",
		"Returns rose\n  Equities led the gains",
		"Link: Equities → https://example.com/report",
		"| Fund | Q1 | Q2 |", "| Income | 0.5% both quarters |  |",
		"### Speaker notes\n\nMention the benchmark change.",
		"- **Bob Modern (BM)**, 2025-03-02T09:00:00.000: Is the Q2 figure final?",
		"  - reply: **Cara Reply (CR)**, 2025-03-03T10:00:00.000: Agreed, will fix",
		"## Slide 4: Allocation",
		`_Chart "Chart 2", column: Asset mix_`,
		"| Category | Target | Actual |", "| Bonds | 0.30000000000000004 |  |",
		`_Picture "Picture 3" (png), alt text: Company logo_`,
		"Source: internal needle data",
	)
	if strings.Contains(out, "Slide 1") || len(images(res)) != 0 {
		t.Error("read more than asked, or attached pictures unasked")
	}
	if i, j := strings.Index(out, "Returns rose"), strings.Index(out, "| Fund |"); i > j {
		t.Error("body text should precede the table below it")
	}

	res = call(t, c, "pptx_read", map[string]any{"path": path, "slides": []int{4}, "includePictures": true})
	imgs := images(res)
	if len(imgs) != 1 || imgs[0].MIMEType != "image/png" {
		t.Fatalf("images = %d", len(imgs))
	}
	if data, _ := base64.StdEncoding.DecodeString(imgs[0].Data); string(data) != string(pptxtest.PNG()) {
		t.Error("picture bytes differ from the embedded image")
	}

	res = call(t, c, "pptx_read", map[string]any{"path": path})
	mustContain(t, text(res), "## Slide 1: Quarterly Review", "March 2025", "**Ann Reviewer (AR)**",
		"## Slide 3: Appendix", "**hidden**", "## Slide 5", "_No text or data on this slide._")
}

func TestReadErrors(t *testing.T) {
	c := newClient(t, store.Options{})
	path := fixture(t)
	for _, tc := range []struct {
		args map[string]any
		want string
	}{
		{map[string]any{"path": path, "slides": []int{0}}, "numbered from 1"},
		{map[string]any{"path": path, "slides": []int{6}}, "slide 6 does not exist; the deck has 5"},
		{map[string]any{"path": path, "slide": 1}, `unknown argument "slide"`},
		{map[string]any{"path": path, "includePictures": true, "format": "json"}, "only the markdown format"},
		{map[string]any{"path": filepath.Join(t.TempDir(), "missing.pptx")}, "missing.pptx"},
	} {
		res := call(t, c, "pptx_read", tc.args)
		if !res.IsError || !strings.Contains(text(res), tc.want) {
			t.Errorf("%v: got %v %q, want error containing %q", tc.args, res.IsError, text(res), tc.want)
		}
	}
}

func TestFind(t *testing.T) {
	c := newClient(t, store.Options{})
	path := fixture(t)
	res := call(t, c, "pptx_find", map[string]any{"path": path, "query": "NEEDLE"})
	mustContain(t, text(res), "**1 match(es)**", `| 4 | Allocation | shape "TextBox 5" | Source: internal **needle** data |`)

	res = call(t, c, "pptx_find", map[string]any{"path": path, "query": "q[12]", "regex": true, "format": "json"})
	var got struct {
		Total   int
		Matches []struct {
			Slide int
			Where string
		}
	}
	if err := json.Unmarshal([]byte(text(res)), &got); err != nil {
		t.Fatal(err)
	}
	var wheres []string
	for _, m := range got.Matches {
		wheres = append(wheres, m.Where)
	}
	// Table headers Q1 and Q2, and the modern comment.
	if got.Total != 3 || !strings.Contains(strings.Join(wheres, ";"), "comment by Bob Modern") {
		t.Errorf("regex find = %+v", got)
	}

	for q, where := range map[string]string{
		"benchmark":  "speaker notes",
		"check the":  "comment by Ann Reviewer",
		"will fix":   "reply by Cara Reply",
		"Asset mix":  `chart "Chart 2" title`,
		"Bonds":      `chart "Chart 2" categories`,
		"logo":       `alt text of "Picture 3"`,
		"0.5% both":  `table "Table 3" row 3 col 2`,
		"Appendix":   "title",
		"March 2025": `shape "Subtitle 2"`,
	} {
		res := call(t, c, "pptx_find", map[string]any{"path": path, "query": q})
		mustContain(t, text(res), where)
	}

	res = call(t, c, "pptx_find", map[string]any{"path": path, "query": "needle", "caseSensitive": true, "slides": []int{1, 2}})
	mustContain(t, text(res), `No matches for "needle"`)
	res = call(t, c, "pptx_find", map[string]any{"path": path, "query": "(", "regex": true})
	if !res.IsError {
		t.Error("a bad regex should be an error")
	}
}

func TestRenderWithoutPowerPoint(t *testing.T) {
	c := newClient(t, store.Options{})
	res := call(t, c, "pptx_render", map[string]any{"path": fixture(t), "slides": []int{1, 2}, "width": 640})
	if res.IsError {
		t.Fatalf("expected headless pure-Go render to succeed, got %q", text(res))
	}
	if imgs := images(res); len(imgs) != 2 {
		t.Fatalf("expected 2 rendered slide images, got %d", len(imgs))
	}
}
