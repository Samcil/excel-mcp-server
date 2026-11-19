package store

import (
	"sync"
	"sync/atomic"
	"testing"
	"time"
)

type closable struct{ closed atomic.Bool }

func openClosable() (any, func(), error) {
	d := &closable{}
	return d, func() { d.closed.Store(true) }, nil
}

// TestCacheNeverRunsOnClosedDocument: a caller queued on an entry's use lock
// while evict closed the entry used to run on the closed document.
func TestCacheNeverRunsOnClosedDocument(t *testing.T) {
	path := fixture(t, t.TempDir(), "a.xlsx", 1)
	var usedClosed int
	const runs = 500
	for range runs {
		c := newCache(4)
		_ = c.with(ctx, path, openClosable, func(any) error { return nil })
		hold, holding := make(chan struct{}), make(chan struct{})
		var wg sync.WaitGroup
		wg.Add(2)
		go func() {
			defer wg.Done()
			_ = c.with(ctx, path, openClosable, func(any) error { close(holding); <-hold; return nil })
		}()
		<-holding
		var sawClosed atomic.Bool
		go func() {
			defer wg.Done()
			_ = c.with(ctx, path, openClosable, func(v any) error {
				sawClosed.Store(v.(*closable).closed.Load())
				return nil
			})
		}()
		time.Sleep(2 * time.Millisecond)
		evicted := make(chan struct{})
		go func() { c.evict(path); close(evicted) }()
		time.Sleep(2 * time.Millisecond)
		close(hold)
		wg.Wait()
		<-evicted
		if sawClosed.Load() {
			usedClosed++
		}
	}
	if usedClosed > 0 {
		t.Errorf("fn ran on a closed document in %d of %d runs", usedClosed, runs)
	}
}

// TestCacheNeverRunsOnClosedDocumentDuringOpen: callers waiting for a slow
// open raced evict's close once the open finished.
func TestCacheNeverRunsOnClosedDocumentDuringOpen(t *testing.T) {
	path := fixture(t, t.TempDir(), "a.xlsx", 1)
	var usedClosed int
	const runs = 500
	for range runs {
		c := newCache(4)
		release, opening := make(chan struct{}), make(chan struct{})
		var once sync.Once
		open := func() (any, func(), error) {
			once.Do(func() { close(opening) })
			<-release
			return openClosable()
		}
		var wg sync.WaitGroup
		var sawClosed atomic.Int32
		read := func() {
			defer wg.Done()
			_ = c.with(ctx, path, open, func(v any) error {
				if v.(*closable).closed.Load() {
					sawClosed.Add(1)
				}
				return nil
			})
		}
		wg.Add(1)
		go read()
		<-opening
		wg.Add(1)
		go read()
		time.Sleep(time.Millisecond)
		evicted := make(chan struct{})
		go func() { c.evict(path); close(evicted) }()
		time.Sleep(time.Millisecond)
		close(release)
		wg.Wait()
		<-evicted
		if sawClosed.Load() > 0 {
			usedClosed++
		}
	}
	if usedClosed > 0 {
		t.Errorf("fn ran on a closed document in %d of %d runs", usedClosed, runs)
	}
}
