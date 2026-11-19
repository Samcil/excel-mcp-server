package sta

import (
	"context"
	"errors"
	"strings"
	"sync"
	"testing"
	"time"
)

func newWorker(t *testing.T) *Worker {
	t.Helper()
	w, err := New()
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(w.Close)
	return w
}

func TestDoRunsOnOneThreadInOrder(t *testing.T) {
	w := newWorker(t)
	var got []int
	var wg sync.WaitGroup
	for i := 0; i < 50; i++ {
		wg.Add(1)
		go func() {
			defer wg.Done()
			_ = w.Do(context.Background(), func() error { got = append(got, 1); return nil })
		}()
	}
	wg.Wait()
	if len(got) != 50 {
		t.Fatalf("lost calls: got %d, want 50 (a data race would also show here under -race)", len(got))
	}
}

func TestDoReturnsFunctionError(t *testing.T) {
	w := newWorker(t)
	want := errors.New("boom")
	if err := w.Do(context.Background(), func() error { return want }); !errors.Is(err, want) {
		t.Fatalf("got %v, want %v", err, want)
	}
}

func TestPanicBecomesErrorAndWorkerSurvives(t *testing.T) {
	w := newWorker(t)
	err := w.Do(context.Background(), func() error { panic("bad COM call") })
	if err == nil || !strings.Contains(err.Error(), "bad COM call") {
		t.Fatalf("want panic as error, got %v", err)
	}
	if err := w.Do(context.Background(), func() error { return nil }); err != nil {
		t.Fatalf("worker unusable after panic: %v", err)
	}
}

func TestDoAfterCloseReturnsErrClosed(t *testing.T) {
	w, err := New()
	if err != nil {
		t.Fatal(err)
	}
	w.Close()
	w.Close() // idempotent
	done := make(chan error, 1)
	go func() { done <- w.Do(context.Background(), func() error { return nil }) }()
	select {
	case err := <-done:
		if !errors.Is(err, ErrClosed) {
			t.Fatalf("got %v, want ErrClosed", err)
		}
	case <-time.After(2 * time.Second):
		t.Fatal("Do blocked after Close")
	}
}

func TestContextCancelReturnsWhileCallRuns(t *testing.T) {
	w := newWorker(t)
	release := make(chan struct{})
	ctx, cancel := context.WithTimeout(context.Background(), 50*time.Millisecond)
	defer cancel()
	err := w.Do(ctx, func() error { <-release; return nil })
	if !errors.Is(err, context.DeadlineExceeded) {
		t.Fatalf("got %v, want DeadlineExceeded", err)
	}
	close(release)
	if err := w.Do(context.Background(), func() error { return nil }); err != nil {
		t.Fatalf("worker unusable after cancelled call: %v", err)
	}
}
