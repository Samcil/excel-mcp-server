// Package sta runs functions on one dedicated, locked OS thread.
//
// COM objects created in a single-threaded apartment (STA) are bound to the OS
// thread that created them. Excel and PowerPoint automation therefore needs
// every call on a given application instance to come from the same thread.
// A Worker owns such a thread for its whole life; callers hand it closures.
package sta

import (
	"context"
	"errors"
	"fmt"
	"runtime"
	"runtime/debug"
	"sync"
)

// ErrClosed is returned by Do once the worker has been closed.
var ErrClosed = errors.New("sta: worker is closed")

type call struct {
	fn     func() error
	result chan error
}

// Worker executes closures one at a time on a single locked OS thread.
type Worker struct {
	calls     chan call
	quit      chan struct{}
	done      chan struct{}
	closeOnce sync.Once
}

// New starts a worker. On Windows the thread is initialised as a COM STA.
func New() (*Worker, error) {
	w := &Worker{
		// Unbuffered: a send succeeds only when the worker has taken the call,
		// so no call can be stranded in a queue after the worker exits.
		calls: make(chan call),
		quit:  make(chan struct{}),
		done:  make(chan struct{}),
	}
	ready := make(chan error, 1)
	go w.run(ready)
	if err := <-ready; err != nil {
		return nil, err
	}
	return w, nil
}

func (w *Worker) run(ready chan<- error) {
	runtime.LockOSThread()
	defer runtime.UnlockOSThread()
	defer close(w.done)

	uninit, err := initThread()
	ready <- err
	if err != nil {
		return
	}
	defer uninit()

	for {
		select {
		case c := <-w.calls:
			c.result <- invoke(c.fn)
		case <-w.quit:
			return
		}
	}
}

func invoke(fn func() error) (err error) {
	defer func() {
		if r := recover(); r != nil {
			err = fmt.Errorf("panic on STA thread: %v\n%s", r, debug.Stack())
		}
	}()
	return fn()
}

// Do runs fn on the worker thread and returns its error.
//
// If ctx ends first, Do returns ctx.Err() at once. A call that has already
// started cannot be interrupted (COM offers no way to abort an in-flight
// call), so it runs to completion in the background and the worker stays busy
// until it does.
func (w *Worker) Do(ctx context.Context, fn func() error) error {
	c := call{fn: fn, result: make(chan error, 1)}
	select {
	case w.calls <- c:
	case <-ctx.Done():
		return ctx.Err()
	case <-w.done:
		return ErrClosed
	}
	select {
	case err := <-c.result:
		return err
	case <-ctx.Done():
		return ctx.Err()
	}
}

// Close stops the worker after any in-flight call finishes. It is safe to call
// more than once and from any goroutine.
func (w *Worker) Close() {
	w.closeOnce.Do(func() { close(w.quit) })
	<-w.done
}
