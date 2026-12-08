package server

import (
	"context"
	"encoding/json"
	"io"
	"path/filepath"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/mark3labs/mcp-go/client"
	"github.com/mark3labs/mcp-go/mcp"
	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

// newClient starts the full server in-process behind a real MCP client.
func newClient(t testing.TB) *client.Client {
	t.Helper()
	st := store.New(store.Options{})
	t.Cleanup(st.Close)
	s := New("test", &tool.Env{Store: st, PageCells: 4000}, io.Discard)
	c, err := client.NewInProcessClient(s)
	if err != nil {
		t.Fatal(err)
	}
	ctx := context.Background()
	if err := c.Start(ctx); err != nil {
		t.Fatal(err)
	}
	req := mcp.InitializeRequest{}
	req.Params.ProtocolVersion = mcp.LATEST_PROTOCOL_VERSION
	req.Params.ClientInfo = mcp.Implementation{Name: "test", Version: "0"}
	if _, err := c.Initialize(ctx, req); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { c.Close() })
	return c
}

func call(t testing.TB, c *client.Client, name string, args map[string]any) *mcp.CallToolResult {
	t.Helper()
	req := mcp.CallToolRequest{}
	req.Params.Name = name
	req.Params.Arguments = args
	res, err := c.CallTool(context.Background(), req)
	if err != nil {
		t.Fatalf("%s: protocol error: %v", name, err)
	}
	return res
}

func text(res *mcp.CallToolResult) string {
	var b strings.Builder
	for _, c := range res.Content {
		if tc, ok := c.(mcp.TextContent); ok {
			b.WriteString(tc.Text)
		}
	}
	return b.String()
}

// TestToolContract checks what every tool must provide, so a new tool cannot
// ship with an undocumented argument or a misleading hint.
func TestToolContract(t *testing.T) {
	c := newClient(t)
	res, err := c.ListTools(context.Background(), mcp.ListToolsRequest{})
	if err != nil {
		t.Fatal(err)
	}
	if len(res.Tools) == 0 {
		t.Fatal("no tools registered")
	}
	for _, tl := range res.Tools {
		t.Run(tl.Name, func(t *testing.T) {
			if !strings.HasPrefix(tl.Name, "excel_") && !strings.HasPrefix(tl.Name, "pptx_") && !strings.HasPrefix(tl.Name, "docx_") && !strings.HasPrefix(tl.Name, "office_") {
				t.Errorf("name %q lacks the excel_/pptx_/docx_/office_ prefix", tl.Name)
			}
			if len(strings.TrimSpace(tl.Description)) < 40 {
				t.Errorf("description too thin: %q", tl.Description)
			}
			if tl.Annotations.ReadOnlyHint == nil || tl.Annotations.DestructiveHint == nil {
				t.Fatal("missing read-only/destructive hints")
			}
			// Design rule: every tool that writes can overwrite or remove
			// something, and says so, so clients ask first.
			if !*tl.Annotations.ReadOnlyHint && !*tl.Annotations.DestructiveHint {
				t.Error("writes but lacks the destructive hint")
			}
			var wire struct {
				InputSchema struct {
					Properties map[string]struct {
						Description string `json:"description"`
					} `json:"properties"`
					Required []string `json:"required"`
				} `json:"inputSchema"`
			}
			b, _ := json.Marshal(tl)
			if err := json.Unmarshal(b, &wire); err != nil {
				t.Fatalf("input schema: %v", err)
			}
			schema := wire.InputSchema
			if _, ok := schema.Properties["path"]; !ok {
				t.Error(`every tool takes "path"`)
			}
			for name, p := range schema.Properties {
				if strings.TrimSpace(p.Description) == "" {
					t.Errorf("argument %q has no description", name)
				}
			}
			if !slices.Contains(schema.Required, "path") {
				t.Errorf(`"path" must be required, got %v`, schema.Required)
			}
		})
	}
}

func fixture(t testing.TB, rows, cols int) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	sw, err := f.NewStreamWriter("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	for r := 1; r <= rows; r++ {
		row := make([]any, cols)
		for c := range row {
			if c == cols-1 && r > 1 {
				row[c] = excelize.Cell{Formula: "A" + itoa(r) + "*2"}
			} else {
				row[c] = float64(r*cols + c)
			}
		}
		if err := sw.SetRow(excel.CellName(1, r), row); err != nil {
			t.Fatal(err)
		}
	}
	if err := sw.Flush(); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "grid.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func itoa(n int) string { return strings.TrimSpace(strings.Repeat(" ", 0) + jsonNumber(n)) }

func jsonNumber(n int) string { b, _ := json.Marshal(n); return string(b) }

func TestReadEndToEnd(t *testing.T) {
	c := newClient(t)
	path := fixture(t, 3, 3)
	res := call(t, c, "excel_read", map[string]any{"path": path, "sheet": "Sheet1"})
	if res.IsError {
		t.Fatalf("error: %s", text(res))
	}
	out := text(res)
	for _, want := range []string{"Sheet1!A1:C3", "=A2*2", "\t3\t"} {
		if !strings.Contains(out, want) {
			t.Errorf("output lacks %q:\n%s", want, out)
		}
	}
	bad := call(t, c, "excel_read", map[string]any{"path": path, "sheetName": "Sheet1"})
	if !bad.IsError || !strings.Contains(text(bad), `unknown argument "sheetName"`) {
		t.Errorf("a misspelt argument must be rejected by name, got: %s", text(bad))
	}
	missing := call(t, c, "excel_read", map[string]any{"path": filepath.Join(t.TempDir(), "nope.xlsx"), "sheet": "Sheet1"})
	if !missing.IsError || !strings.Contains(text(missing), "no file at") {
		t.Errorf("a missing file must say so, got: %s", text(missing))
	}
}

// TestWarmReadIsFast measures what the cache buys: the second read of an
// unchanged workbook must not re-read or re-parse it.
func TestWarmReadIsFast(t *testing.T) {
	if testing.Short() {
		t.Skip("builds a 200k-cell workbook")
	}
	c := newClient(t)
	path := fixture(t, 20000, 10)
	args := map[string]any{"path": path, "sheet": "Sheet1", "range": "A19001:J20000", "show": "values"}
	start := time.Now()
	if res := call(t, c, "excel_read", args); res.IsError {
		t.Fatal(text(res))
	}
	cold := time.Since(start)
	start = time.Now()
	if res := call(t, c, "excel_read", args); res.IsError {
		t.Fatal(text(res))
	}
	warm := time.Since(start)
	t.Logf("200k-cell workbook, last 1000 rows: cold %v, warm %v", cold, warm)
	if warm > cold {
		t.Errorf("warm read (%v) slower than cold (%v): cache not used?", warm, cold)
	}
}
