package exceledit

import (
	"context"
	"os"
	"strings"
	"testing"

	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/excel"
	"office-mcp/internal/excel/xlsx"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
	"office-mcp/internal/tools/exceltools"
)

// usersExcel is an Automation whose running Excel has one workbook open,
// held in memory and never saved unless Save is called.
type usersExcel struct {
	path  string
	wb    *xlsx.Workbook
	saves int
}

type unsaved struct {
	*xlsx.Workbook
	owner *usersExcel
}

func (u unsaved) Save(ctx context.Context) error {
	u.owner.saves++
	return u.Workbook.Save(ctx)
}

func (u *usersExcel) Attach(ctx context.Context, path string, match store.Match) (excel.Workbook, func(), error) {
	if !strings.EqualFold(path, u.path) {
		return nil, nil, store.ErrNotOpen
	}
	return unsaved{u.wb, u}, func() {}, nil
}

func (u *usersExcel) Open(ctx context.Context, path string, mode store.OpenMode) (excel.Workbook, func(), error) {
	return nil, nil, excel.ErrUnsupported
}

func newAttachedHarness(t *testing.T, path string) (*harness, *usersExcel) {
	t.Helper()
	wb, err := xlsx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { wb.Close() })
	user := &usersExcel{path: path, wb: wb}
	st := store.New(store.Options{Excel: user})
	t.Cleanup(st.Close)
	env := &tool.Env{Store: st, PageCells: 4000}
	s := server.NewMCPServer("test", "0", server.WithToolCapabilities(false))
	exceltools.Register(s, env)
	Register(s, env)
	return &harness{t: t, srv: s, store: st}, user
}

// TestEditsInUsersExcelAreNotSaved: a workbook open in the user's Excel is
// changed in their session and left for them to save, and every edit tool
// says so.
func TestEditsInUsersExcelAreNotSaved(t *testing.T) {
	path := fixture(t, twoSheets)
	before, _ := os.ReadFile(path)
	h, user := newAttachedHarness(t, path)
	calls := []struct {
		tool string
		args map[string]any
	}{
		{"excel_write", map[string]any{"sheet": "Sheet1", "range": "E1", "values": []any{[]any{"new"}}}},
		{"excel_replace", map[string]any{"find": "2025", "replace": "2026", "in": "values", "preview": false}},
		{"excel_format", map[string]any{"range": "Sheet1!A1", "numberFormat": "0.00"}},
		{"excel_sheet", map[string]any{"op": "add", "name": "Notes"}},
		{"excel_name", map[string]any{"op": "set", "name": "fresh", "refersTo": "Sheet1!$A$2"}},
		{"excel_table", map[string]any{"op": "create", "range": "Sheet1!A1:C4", "name": "Rows"}},
	}
	for _, c := range calls {
		c.args["path"] = path
		out := h.ok(c.tool, c.args)
		mustContain(t, out, "not saved — save in Excel to keep it")
	}
	if user.saves != 0 {
		t.Errorf("the user's workbook was saved %d times", user.saves)
	}
	if after, _ := os.ReadFile(path); string(after) != string(before) {
		t.Error("the file on disk changed")
	}
	sh, _ := user.wb.Sheet(ctx, "Sheet1")
	if g, _ := sh.Read(ctx, excel.MustParseRect("E1"), excel.Values); g.Cells[0].Value != "new" {
		t.Errorf("the open workbook shows E1 = %q, want the edit", g.Cells[0].Value)
	}
}

// TestFailedEditInUsersExcelSaysSo: a failure in the user's session warns
// that steps taken before it stay there, unsaved.
func TestFailedEditInUsersExcelSaysSo(t *testing.T) {
	path := fixture(t, nil)
	h, _ := newAttachedHarness(t, path)
	text, isErr := h.call("excel_write", map[string]any{"path": path, "op": "append", "table": "Missing", "values": []any{[]any{1}}})
	if !isErr || !strings.Contains(text, "not found") || !strings.Contains(text, "open in Excel") {
		t.Errorf("failure in the user's Excel: error=%v %s", isErr, text)
	}
}

// TestReplacePreviewSeesUsersSession: apply edits the open workbook, so the
// preview must read it too, not the file on disk, which edits made there
// (never saved) leave behind.
func TestReplacePreviewSeesUsersSession(t *testing.T) {
	path := fixture(t, twoSheets)
	h, _ := newAttachedHarness(t, path)
	h.ok("excel_write", map[string]any{"path": path, "range": "Sheet2!C1", "values": []any{[]any{"rate 2099"}}})
	out := h.ok("excel_replace", map[string]any{"path": path, "find": "2099", "replace": "2100", "in": "values"})
	mustContain(t, out, "Preview: would replace", "Sheet2!C1")
}
