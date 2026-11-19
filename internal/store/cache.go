package store

import (
	"container/list"
	"context"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"sync"
	"time"
)

// cache holds opened documents keyed by path. An entry stays valid while the
// file's size and modification time are unchanged, so a file edited by
// anything else (Excel, a sync client, this server) is reopened on next use.
// At most max entries are kept; the least recently used is closed first.
type cache struct {
	mu      sync.Mutex
	entries map[string]*entry
	order   *list.List // front = most recently used
	max     int
}

type entry struct {
	key  string
	size int64
	mod  time.Time
	elem *list.Element

	// ready is closed once the open finishes; value/close/err are then set.
	ready chan struct{}
	value any
	close func()
	err   error

	// use serialises callers: documents are not safe for concurrent use.
	use sync.Mutex
	// closed is set, under use, once the document is closed. A caller that
	// found the entry before it was evicted must not run on it.
	closed bool
}

func newCache(max int) *cache {
	return &cache{entries: map[string]*entry{}, order: list.New(), max: max}
}

// key normalises a path for map lookup. Windows paths are case-insensitive.
func key(path string) string {
	p := filepath.Clean(path)
	if runtime.GOOS == "windows" {
		p = strings.ToLower(p)
	}
	return p
}

// with runs fn on the cached document for path, opening it with open when it
// is absent or the file has changed. Callers of one document run one at a
// time; different documents run in parallel. Opening happens outside the
// cache lock, and concurrent first callers share a single open.
func (c *cache) with(ctx context.Context, path string, open func() (any, func(), error), fn func(any) error) error {
	for {
		e, err := c.entryFor(ctx, path, open)
		if err != nil {
			return err
		}
		e.use.Lock()
		if e.closed {
			// Evicted and closed while this caller waited: look again.
			e.use.Unlock()
			continue
		}
		err = fn(e.value)
		e.use.Unlock()
		return err
	}
}

// entryFor returns the opened entry for path, opening it if needed.
func (c *cache) entryFor(ctx context.Context, path string, open func() (any, func(), error)) (*entry, error) {
	info, err := os.Stat(path)
	if err != nil {
		return nil, err
	}
	k := key(path)

	c.mu.Lock()
	e := c.entries[k]
	if e != nil && (e.size != info.Size() || !e.mod.Equal(info.ModTime())) {
		c.removeLocked(e)
		e = nil
	}
	if e == nil {
		e = &entry{key: k, size: info.Size(), mod: info.ModTime(), ready: make(chan struct{})}
		e.elem = c.order.PushFront(e)
		c.entries[k] = e
		c.mu.Unlock()
		e.value, e.close, e.err = open()
		close(e.ready)
		c.mu.Lock()
		if e.err != nil {
			c.removeLocked(e)
		}
		c.trimLocked()
	} else {
		c.order.MoveToFront(e.elem)
	}
	c.mu.Unlock()

	select {
	case <-e.ready:
	case <-ctx.Done():
		return nil, ctx.Err()
	}
	if e.err != nil {
		return nil, e.err
	}
	return e, nil
}

// evict drops the entry for path, if any, and closes it once in-flight
// callers finish. It returns after the close.
func (c *cache) evict(path string) {
	c.mu.Lock()
	e := c.entries[key(path)]
	if e != nil {
		c.unlinkLocked(e)
	}
	c.mu.Unlock()
	if e != nil {
		closeEntry(e)
	}
}

// closeAll closes every entry; used at shutdown.
func (c *cache) closeAll() {
	c.mu.Lock()
	all := make([]*entry, 0, len(c.entries))
	for _, e := range c.entries {
		all = append(all, e)
		c.unlinkLocked(e)
	}
	c.mu.Unlock()
	for _, e := range all {
		closeEntry(e)
	}
}

func (c *cache) trimLocked() {
	for c.order.Len() > c.max {
		e := c.order.Back().Value.(*entry)
		c.unlinkLocked(e)
		go closeEntry(e)
	}
}

func (c *cache) removeLocked(e *entry) {
	c.unlinkLocked(e)
	go closeEntry(e)
}

func (c *cache) unlinkLocked(e *entry) {
	if c.entries[e.key] == e {
		delete(c.entries, e.key)
	}
	if e.elem != nil {
		c.order.Remove(e.elem)
		e.elem = nil
	}
}

// closeEntry waits for the open and any in-flight caller, then closes.
func closeEntry(e *entry) {
	<-e.ready
	e.use.Lock()
	defer e.use.Unlock()
	e.closed = true
	if e.err == nil && e.close != nil {
		e.close()
	}
}
