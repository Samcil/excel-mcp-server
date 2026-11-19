package store

import (
	"context"
	"errors"
	"os"
	"strings"
	"testing"

	"office-mcp/internal/excel"
	"office-mcp/internal/excel/xlsx"
)

// userWorkbook stands in for a workbook open in the user's Excel: changes
// stay in memory until saved, and saves are counted.
type userWorkbook struct {
	*xlsx.Workbook
	saves int
}

func (u *userWorkbook) Save(ctx context.Context) error {
	u.saves++
	return u.Workbook.Save(ctx)
}

// fakeExcel is an Automation whose running Excel has the given workbooks
// open.
type fakeExcel struct {
	open    map[string]*userWorkbook
	matches []Match
	err     error // what Attach fails with, if set
}

func (f *fakeExcel) Attach(ctx context.Context, path string, match Match) (excel.Workbook, func(), error) {
	f.matches = append(f.matches, match)
	if f.err != nil {
		return nil, nil, f.err
	}
	if wb := f.open[key(path)]; wb != nil {
		return wb, func() {}, nil
	}
	return nil, nil, ErrNotOpen
}

func (f *fakeExcel) Open(ctx context.Context, path string, mode OpenMode) (excel.Workbook, func(), error) {
	return nil, nil, excel.ErrUnsupported
}

func openInExcel(t *testing.T, path string) (*fakeExcel, *userWorkbook) {
	t.Helper()
	wb, err := xlsx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { wb.Close() })
	u := &userWorkbook{Workbook: wb}
	return &fakeExcel{open: map[string]*userWorkbook{key(path): u}}, u
}

func writeA1(ctx context.Context, wb excel.Workbook, v any) error {
	sh, err := wb.Sheet(ctx, "Sheet1")
	if err != nil {
		return err
	}
	return sh.(excel.SheetEditor).Write(ctx, 1, 1, [][]any{{v}})
}

// TestAttachedEditIsNotSaved: a workbook open in the user's Excel is changed
// in their session and never saved by the server, which would commit the
// user's own unsaved work along with it.
func TestAttachedEditIsNotSaved(t *testing.T) {
	path := fixture(t, t.TempDir(), "open.xlsx", "before")
	before, _ := os.ReadFile(path)
	fake, user := openInExcel(t, path)
	s := New(Options{Excel: fake})
	defer s.Close()
	edit, err := s.EditWorkbook(ctx, path, func(wb excel.Workbook) error { return writeA1(ctx, wb, "after") })
	if err != nil {
		t.Fatal(err)
	}
	if !edit.Attached {
		t.Error("EditWorkbook did not report that it edited the open workbook")
	}
	if user.saves != 0 {
		t.Errorf("the user's workbook was saved %d times", user.saves)
	}
	if after, _ := os.ReadFile(path); string(after) != string(before) {
		t.Error("the file on disk changed")
	}
	sh, _ := user.Sheet(ctx, "Sheet1")
	if g, _ := sh.Read(ctx, excel.MustParseRect("A1"), excel.Values); g.Cells[0].Value != "after" {
		t.Errorf("the open workbook shows %q, want the edit", g.Cells[0].Value)
	}
}

// TestAttachedEditFailureSaysItIsPartial: what an edit applied before
// failing stays in the user's session; the error must say so.
func TestAttachedEditFailureSaysItIsPartial(t *testing.T) {
	path := fixture(t, t.TempDir(), "open.xlsx", "before")
	fake, user := openInExcel(t, path)
	s := New(Options{Excel: fake})
	defer s.Close()
	edit, err := s.EditWorkbook(ctx, path, func(wb excel.Workbook) error {
		if err := writeA1(ctx, wb, "half"); err != nil {
			return err
		}
		return errors.New("second step failed")
	})
	if err == nil || !strings.Contains(err.Error(), "second step failed") || !strings.Contains(err.Error(), "open in Excel") {
		t.Errorf("err = %v, want the cause and a warning that the session holds a partial change", err)
	}
	if !edit.Attached || user.saves != 0 {
		t.Errorf("attached=%v saves=%d", edit.Attached, user.saves)
	}
}

func TestEditWithoutExcelSaves(t *testing.T) {
	path := fixture(t, t.TempDir(), "closed.xlsx", "before")
	s := New(Options{Excel: &fakeExcel{}})
	defer s.Close()
	edit, err := s.EditWorkbook(ctx, path, func(wb excel.Workbook) error { return writeA1(ctx, wb, "after") })
	if err != nil || edit.Attached {
		t.Fatalf("edit = %+v, %v", edit, err)
	}
	if got := readA1(t, s, path); got != "after" {
		t.Errorf("A1 on disk = %q, want after", got)
	}
}

// TestEditsAttachOnlyToExactMatches: reads may take a workbook whose web
// address only looks like path; edits must not.
func TestEditsAttachOnlyToExactMatches(t *testing.T) {
	path := fixture(t, t.TempDir(), "open.xlsx", "before")
	fake := &fakeExcel{}
	s := New(Options{Excel: fake})
	defer s.Close()
	_ = s.ReadWorkbook(ctx, path, Live, func(excel.Workbook) error { return nil })
	_, _ = s.EditWorkbook(ctx, path, func(excel.Workbook) error { return nil })
	if len(fake.matches) != 2 || fake.matches[0] != Likely || fake.matches[1] != Exact {
		t.Errorf("Attach matches = %v, want [Likely Exact]", fake.matches)
	}
}

// TestEditRefusedWhenExcelMayHaveIt: when Excel may have the workbook open
// but cannot confirm it, the edit fails rather than change the file on disk
// under the user's session.
func TestEditRefusedWhenExcelMayHaveIt(t *testing.T) {
	path := fixture(t, t.TempDir(), "maybe.xlsx", "before")
	before, _ := os.ReadFile(path)
	s := New(Options{Excel: &fakeExcel{err: errors.New("Excel has a lookalike open")}})
	defer s.Close()
	_, err := s.EditWorkbook(ctx, path, func(wb excel.Workbook) error { return writeA1(ctx, wb, "after") })
	if err == nil || !strings.Contains(err.Error(), "lookalike") {
		t.Errorf("err = %v", err)
	}
	if after, _ := os.ReadFile(path); string(after) != string(before) {
		t.Error("the file on disk changed")
	}
}
