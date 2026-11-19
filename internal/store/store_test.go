package store

import (
	"context"
	"errors"
	"os"
	"path/filepath"
	"sync"
	"sync/atomic"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
)

var ctx = context.Background()

func fixture(t *testing.T, dir, name string, a1 any) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	_ = f.SetCellValue("Sheet1", "A1", a1)
	path := filepath.Join(dir, name)
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func readA1(t *testing.T, s *Store, path string) string {
	t.Helper()
	var got string
	err := s.ReadWorkbook(ctx, path, Saved, func(wb excel.Workbook) error {
		sh, err := wb.Sheet(ctx, "Sheet1")
		if err != nil {
			return err
		}
		g, err := sh.Read(ctx, excel.MustParseRect("A1"), excel.Values)
		if err != nil {
			return err
		}
		got = g.Cells[0].Value
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}
	return got
}

func TestCacheOpensOncePerVersion(t *testing.T) {
	c := newCache(4)
	path := fixture(t, t.TempDir(), "a.xlsx", 1)
	var opens atomic.Int32
	open := func() (any, func(), error) { opens.Add(1); return "doc", func() {}, nil }
	var wg sync.WaitGroup
	for i := 0; i < 20; i++ {
		wg.Add(1)
		go func() {
			defer wg.Done()
			_ = c.with(ctx, path, open, func(any) error { return nil })
		}()
	}
	wg.Wait()
	if n := opens.Load(); n != 1 {
		t.Fatalf("20 concurrent readers opened the file %d times, want 1", n)
	}
	// Touching the file changes its version: next use reopens.
	later := time.Now().Add(2 * time.Second)
	if err := os.Chtimes(path, later, later); err != nil {
		t.Fatal(err)
	}
	_ = c.with(ctx, path, open, func(any) error { return nil })
	if n := opens.Load(); n != 2 {
		t.Fatalf("after the file changed, opens = %d, want 2", n)
	}
}

func TestCacheEvictsLeastRecentlyUsed(t *testing.T) {
	c := newCache(2)
	dir := t.TempDir()
	var closed sync.Map
	openNamed := func(name string) func() (any, func(), error) {
		return func() (any, func(), error) { return name, func() { closed.Store(name, true) }, nil }
	}
	for _, name := range []string{"a.xlsx", "b.xlsx", "c.xlsx"} {
		p := fixture(t, dir, name, 1)
		_ = c.with(ctx, p, openNamed(name), func(any) error { return nil })
	}
	deadline := time.Now().Add(2 * time.Second)
	for time.Now().Before(deadline) {
		if _, ok := closed.Load("a.xlsx"); ok {
			break
		}
		time.Sleep(10 * time.Millisecond)
	}
	if _, ok := closed.Load("a.xlsx"); !ok {
		t.Fatal("least recently used entry a.xlsx was not closed")
	}
	if _, ok := closed.Load("c.xlsx"); ok {
		t.Fatal("most recent entry c.xlsx was closed")
	}
}

func TestCacheCloseWaitsForInFlightUse(t *testing.T) {
	c := newCache(4)
	path := fixture(t, t.TempDir(), "a.xlsx", 1)
	inUse := make(chan struct{})
	release := make(chan struct{})
	var closedDuringUse atomic.Bool
	var using atomic.Bool
	go func() {
		_ = c.with(ctx, path, func() (any, func(), error) {
			return "doc", func() { closedDuringUse.Store(using.Load()) }, nil
		}, func(any) error {
			using.Store(true)
			close(inUse)
			<-release
			using.Store(false)
			return nil
		})
	}()
	<-inUse
	done := make(chan struct{})
	go func() { c.evict(path); close(done) }()
	time.Sleep(50 * time.Millisecond)
	close(release)
	<-done
	if closedDuringUse.Load() {
		t.Fatal("document was closed while a caller was still using it")
	}
}

func TestEditInvalidatesCache(t *testing.T) {
	s := New(Options{})
	defer s.Close()
	path := fixture(t, t.TempDir(), "edit.xlsx", "before")
	if got := readA1(t, s, path); got != "before" {
		t.Fatalf("A1 = %q", got)
	}
	_, err := s.EditWorkbook(ctx, path, func(wb excel.Workbook) error {
		sh, err := wb.Sheet(ctx, "Sheet1")
		if err != nil {
			return err
		}
		return sh.(excel.SheetEditor).Write(ctx, 1, 1, [][]any{{"after"}})
	})
	if err != nil {
		t.Fatal(err)
	}
	if got := readA1(t, s, path); got != "after" {
		t.Fatalf("A1 after edit = %q, want %q (stale cache?)", got, "after")
	}
}

func TestConcurrentEditsDoNotLoseUpdates(t *testing.T) {
	s := New(Options{})
	defer s.Close()
	path := fixture(t, t.TempDir(), "race.xlsx", 0)
	var wg sync.WaitGroup
	for i := 0; i < 8; i++ {
		wg.Add(1)
		go func(i int) {
			defer wg.Done()
			_, err := s.EditWorkbook(ctx, path, func(wb excel.Workbook) error {
				sh, _ := wb.Sheet(ctx, "Sheet1")
				return sh.(excel.SheetEditor).Write(ctx, 2, i+1, [][]any{{i}})
			})
			if err != nil {
				t.Error(err)
			}
		}(i)
	}
	wg.Wait()
	err := s.ReadWorkbook(ctx, path, Saved, func(wb excel.Workbook) error {
		sh, _ := wb.Sheet(ctx, "Sheet1")
		g, err := sh.Read(ctx, excel.MustParseRect("B1:B8"), excel.Values)
		if err != nil {
			return err
		}
		for i, c := range g.Cells {
			if c.Kind != excel.Number {
				t.Errorf("B%d lost its write: %+v", i+1, c)
			}
		}
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}
}

func TestFailedEditSavesNothing(t *testing.T) {
	s := New(Options{})
	defer s.Close()
	path := fixture(t, t.TempDir(), "fail.xlsx", "keep")
	before, _ := os.ReadFile(path)
	_, _ = s.EditWorkbook(ctx, path, func(wb excel.Workbook) error {
		sh, _ := wb.Sheet(ctx, "Sheet1")
		_ = sh.(excel.SheetEditor).Write(ctx, 1, 1, [][]any{{"changed"}})
		return os.ErrInvalid
	})
	after, _ := os.ReadFile(path)
	if string(before) != string(after) {
		t.Fatal("a failed edit changed the file on disk")
	}
}

func TestXLSBWithoutExcelIsAClearError(t *testing.T) {
	s := New(Options{})
	path := filepath.Join(t.TempDir(), "binary.xlsb")
	if err := os.WriteFile(path, []byte("x"), 0o644); err != nil {
		t.Fatal(err)
	}
	err := s.ReadWorkbook(ctx, path, Saved, func(excel.Workbook) error { return nil })
	if err == nil || !errorsIs(err, excel.ErrUnsupported) {
		t.Fatalf("got %v, want ErrUnsupported", err)
	}
}

func errorsIs(err, target error) bool { return errors.Is(err, target) }
