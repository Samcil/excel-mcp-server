package exceledit

import (
	"context"
	"encoding/json"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"
	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
	"office-mcp/internal/tools/exceltools"
)

var ctx = context.Background()

// harness drives the tools through the MCP server exactly as a client does:
// JSON-RPC in, decoding, Normalize, the store, and the result out.
type harness struct {
	t     *testing.T
	srv   *server.MCPServer
	store *store.Store
	id    atomic.Int64
}

func newHarness(t *testing.T) *harness {
	t.Helper()
	st := store.New(store.Options{})
	t.Cleanup(st.Close)
	env := &tool.Env{Store: st, PageCells: 4000}
	s := server.NewMCPServer("test", "0", server.WithToolCapabilities(false))
	exceltools.Register(s, env)
	Register(s, env)
	return &harness{t: t, srv: s, store: st}
}

// call runs a tool and returns its text and whether it reported an error.
func (h *harness) call(name string, args map[string]any) (string, bool) {
	h.t.Helper()
	msg, _ := json.Marshal(map[string]any{
		"jsonrpc": "2.0", "id": h.id.Add(1), "method": "tools/call",
		"params": map[string]any{"name": name, "arguments": args},
	})
	reply := h.srv.HandleMessage(ctx, msg)
	resp, ok := reply.(mcp.JSONRPCResponse)
	if !ok {
		h.t.Fatalf("%s: JSON-RPC error %+v", name, reply)
	}
	res := resp.Result.(*mcp.CallToolResult)
	var b strings.Builder
	for _, c := range res.Content {
		if tc, ok := c.(mcp.TextContent); ok {
			b.WriteString(tc.Text + "\n")
		}
	}
	return b.String(), res.IsError
}

// ok runs a tool that must succeed.
func (h *harness) ok(name string, args map[string]any) string {
	h.t.Helper()
	text, isErr := h.call(name, args)
	if isErr {
		h.t.Fatalf("%s %v failed: %s", name, args, text)
	}
	return text
}

// fixture builds a workbook with excelize. Sheet1 holds a header and three
// data rows; B2:B4 is one shared-formula group (=A2*2 filled down).
func fixture(t *testing.T, edit func(f *excelize.File)) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	_ = f.SetSheetRow("Sheet1", "A1", &[]any{"x", "double", "label"})
	for r := 2; r <= 4; r++ {
		_ = f.SetCellValue("Sheet1", excel.CellName(1, r), r*10)
		_ = f.SetCellValue("Sheet1", excel.CellName(3, r), "row"+string(rune('0'+r)))
	}
	ref, shared := "B2:B4", "shared"
	if err := f.SetCellFormula("Sheet1", "B2", "A2*2", excelize.FormulaOpts{Ref: &ref, Type: &shared}); err != nil {
		t.Fatal(err)
	}
	if edit != nil {
		edit(f)
	}
	path := filepath.Join(t.TempDir(), "book.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

// cells reads rng of sheet from disk with a fresh excelize, as formula text
// where there is one and value otherwise.
func cells(t *testing.T, path, sheet, rng string) []string {
	t.Helper()
	f, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	r := excel.MustParseRect(rng)
	var out []string
	for row := r.Row1; row <= r.Row2; row++ {
		for col := r.Col1; col <= r.Col2; col++ {
			name := excel.CellName(col, row)
			if fm, _ := f.GetCellFormula(sheet, name); fm != "" {
				out = append(out, "="+fm)
				continue
			}
			v, _ := f.GetCellValue(sheet, name)
			out = append(out, v)
		}
	}
	return out
}

func mustContain(t *testing.T, text string, wants ...string) {
	t.Helper()
	for _, w := range wants {
		if !strings.Contains(text, w) {
			t.Errorf("output lacks %q:\n%s", w, text)
		}
	}
}
