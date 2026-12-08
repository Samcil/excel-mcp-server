//go:build windows

package pptcom

import (
	"context"
	"errors"
	"fmt"
	"math"
	"os"
	"path/filepath"
	"sync"
	"time"

	ole "github.com/go-ole/go-ole"
	"github.com/go-ole/go-ole/oleutil"
	"golang.org/x/sys/windows/registry"
	"office-mcp/internal/sta"
)

const progID = "PowerPoint.Application"

// Registered reports whether PowerPoint is installed for COM automation.
func Registered() bool {
	k, err := registry.OpenKey(registry.CLASSES_ROOT, progID+`\CLSID`, registry.QUERY_VALUE)
	if err != nil {
		return false
	}
	k.Close()
	return true
}

// App is a handle on PowerPoint shared by every presentation it opens.
//
// A hidden PowerPoint outlives a server that is killed rather than shut down,
// so an App does not hold PowerPoint open indefinitely: once no call has used
// it for the idle period, every presentation is parked (closed in PowerPoint
// but still valid to its holder) and PowerPoint released. The next call on a
// parked presentation reopens it transparently.
type App struct {
	worker *sta.Worker
	idle   time.Duration

	timerMu sync.Mutex
	timer   *time.Timer

	// Touched only on the worker thread.
	app      *ole.IDispatch
	launched bool                   // this App started the PowerPoint process
	live     map[*Presentation]bool // presentations open in PowerPoint now
}

// New returns an App whose COM calls run on w. PowerPoint is not started
// until first needed. After idle without calls, PowerPoint is released; zero
// keeps it until every presentation is closed.
func New(w *sta.Worker, idle time.Duration) *App {
	return &App{worker: w, idle: idle, live: map[*Presentation]bool{}}
}

// Presentation is a deck opened read-only and without a window.
type Presentation struct {
	app  *App
	path string

	// Worker thread only. pres is nil while parked.
	pres   *ole.IDispatch
	closed bool
}

var errClosed = errors.New("the presentation has been closed")

// Open opens path read-only in a hidden PowerPoint.
func (a *App) Open(ctx context.Context, path string) (*Presentation, error) {
	if _, err := os.Stat(path); err != nil {
		return nil, err
	}
	p := &Presentation{app: a, path: path}
	if err := p.use(ctx, func(*ole.IDispatch) error { return nil }); err != nil {
		// A cancelled open may still finish on the worker; closing after it
		// releases whatever it opened.
		go p.Close()
		return nil, err
	}
	return p, nil
}

// use runs fn on the worker with the presentation open, reopening it if it
// was parked, and restarts the idle clock.
func (p *Presentation) use(ctx context.Context, fn func(pres *ole.IDispatch) error) error {
	defer p.app.touch()
	return p.app.worker.Do(ctx, func() error {
		if p.closed {
			return errClosed
		}
		if p.pres == nil {
			if err := p.app.ensure(); err != nil {
				return err
			}
			pres, err := p.app.openPresentation(p.path)
			if err != nil {
				p.app.releaseIfIdle()
				return err
			}
			p.pres = pres
			p.app.live[p] = true
		}
		return fn(p.pres)
	})
}

// Close closes the presentation without saving and, when it was the last
// one, releases PowerPoint. Safe to call more than once.
func (p *Presentation) Close() {
	_ = p.app.worker.Do(context.Background(), func() error {
		p.closed = true
		p.app.park(p)
		p.app.releaseIfIdle()
		return nil
	})
}

// park closes p in PowerPoint (worker thread).
func (a *App) park(p *Presentation) {
	if p.pres != nil {
		_, _ = oleutil.CallMethod(p.pres, "Close")
		p.pres.Release()
		p.pres = nil
	}
	delete(a.live, p)
}

func (a *App) touch() {
	if a.idle <= 0 {
		return
	}
	a.timerMu.Lock()
	defer a.timerMu.Unlock()
	if a.timer == nil {
		a.timer = time.AfterFunc(a.idle, a.parkAll)
	} else {
		a.timer.Reset(a.idle)
	}
}

// parkAll parks every presentation and releases PowerPoint. A call queued
// behind it simply reopens what it needs.
func (a *App) parkAll() {
	_ = a.worker.Do(context.Background(), func() error {
		for p := range a.live {
			a.park(p)
		}
		a.releaseIfIdle()
		return nil
	})
}

// ensure connects to PowerPoint, starting it if needed.
func (a *App) ensure() error {
	if a.app != nil {
		if v, err := oleutil.GetProperty(a.app, "Version"); err == nil {
			v.Clear()
			return nil
		}
		// PowerPoint went away (crashed or killed): its objects are dead.
		for p := range a.live {
			p.pres.Release()
			p.pres = nil
		}
		clear(a.live)
		a.app.Release()
		a.app = nil
	}
	running := false
	if unk, err := oleutil.GetActiveObject(progID); err == nil {
		running = true
		unk.Release()
	}
	unk, err := oleutil.CreateObject(progID)
	if err != nil {
		var oe *ole.OleError
		if errors.As(err, &oe) && oe.Code() == 0x80080005 {
			return fmt.Errorf("could not start PowerPoint: %w (CO_E_SERVER_EXEC_FAILURE: check for an elevation/session mismatch, an open PowerPoint modal dialog, or Office COM registration; pptx_inspect/read/find work without PowerPoint)", err)
		}
		return fmt.Errorf("could not start PowerPoint: %w", err)
	}
	app, err := unk.QueryInterface(ole.IID_IDispatch)
	unk.Release()
	if err != nil {
		return fmt.Errorf("could not start PowerPoint: %w", err)
	}
	// A freshly started PowerPoint can refuse calls for a moment.
	deadline := time.Now().Add(15 * time.Second)
	for {
		v, err := oleutil.GetProperty(app, "Version")
		if err == nil {
			v.Clear()
			break
		}
		if time.Now().After(deadline) {
			if !running {
				_, _ = oleutil.CallMethod(app, "Quit")
			}
			app.Release()
			return fmt.Errorf("PowerPoint did not respond after starting: %w", err)
		}
		time.Sleep(200 * time.Millisecond)
	}
	a.app, a.launched = app, !running
	if a.launched {
		// Only for our own process: these are application-wide and would
		// otherwise change the user's PowerPoint.
		_, _ = oleutil.PutProperty(app, "DisplayAlerts", 1)      // ppAlertsNone
		_, _ = oleutil.PutProperty(app, "AutomationSecurity", 3) // msoAutomationSecurityForceDisable
	}
	return nil
}

func (a *App) openPresentation(path string) (*ole.IDispatch, error) {
	s := &scope{}
	defer s.release()
	list, err := s.obj(a.app, "Presentations")
	if err != nil {
		return nil, err
	}
	// Open(FileName, ReadOnly, Untitled, WithWindow)
	v, err := oleutil.CallMethod(list, "Open", path, msoTrue, msoFalse, msoFalse)
	if err != nil {
		return nil, fmt.Errorf("PowerPoint could not open %s: %w", filepath.Base(path), err)
	}
	pres := v.ToIDispatch()
	if pres == nil {
		v.Clear()
		return nil, fmt.Errorf("PowerPoint could not open %s", filepath.Base(path))
	}
	return pres, nil
}

// releaseIfIdle lets go of PowerPoint once nothing is open, quitting it only
// if this App started it and no one else has opened a presentation in it.
func (a *App) releaseIfIdle() {
	if len(a.live) > 0 || a.app == nil {
		return
	}
	if a.launched && count(a.app, "Presentations") == 0 {
		_, _ = oleutil.CallMethod(a.app, "Quit")
	}
	a.app.Release()
	a.app = nil
}

// SlideCount returns the number of slides.
func (p *Presentation) SlideCount(ctx context.Context) (int, error) {
	n := 0
	err := p.use(ctx, func(pres *ole.IDispatch) error {
		s := &scope{}
		defer s.release()
		slides, err := s.obj(pres, "Slides")
		if err != nil {
			return err
		}
		n = count(slides, "")
		return nil
	})
	if err != nil {
		return 0, err
	}
	return n, nil
}

// Export renders slide (1-based) to PNG, width pixels wide with the height
// following the slide's aspect ratio. Slide.Export writes a file directly; the
// clipboard is never touched.
func (p *Presentation) Export(ctx context.Context, slide, width int) ([]byte, error) {
	var png []byte
	err := p.use(ctx, func(pres *ole.IDispatch) error {
		s := &scope{}
		defer s.release()
		setup, err := s.obj(pres, "PageSetup")
		if err != nil {
			return err
		}
		w, h := number(setup, "SlideWidth"), number(setup, "SlideHeight")
		if w <= 0 || h <= 0 {
			return fmt.Errorf("slide size %vx%v is not usable", w, h)
		}
		height := int(math.Round(float64(width) * h / w))
		slides, err := s.obj(pres, "Slides")
		if err != nil {
			return err
		}
		sl, err := s.call(slides, "Item", slide)
		if err != nil {
			return fmt.Errorf("slide %d: %w", slide, err)
		}
		png, err = exportToFile(func(file string) error {
			_, err := oleutil.CallMethod(sl, "Export", file, "PNG", width, height)
			return err
		})
		if err != nil {
			return fmt.Errorf("exporting slide %d: %w", slide, err)
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	return png, nil
}

// exportToFile runs export into a fresh temporary file and returns its bytes.
// The file is removed on the same thread, so a caller that gave up waiting
// leaves nothing behind.
func exportToFile(export func(file string) error) ([]byte, error) {
	dir, err := os.MkdirTemp("", "office-mcp-ppt-*")
	if err != nil {
		return nil, err
	}
	defer os.RemoveAll(dir)
	file := filepath.Join(dir, "export.png")
	if err := export(file); err != nil {
		return nil, err
	}
	return os.ReadFile(file)
}
