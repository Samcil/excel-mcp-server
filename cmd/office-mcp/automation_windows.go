//go:build windows

package main

import (
	"context"
	"fmt"
	"os"
	"sync"
	"time"

	"office-mcp/internal/excel/excelcom"
	"office-mcp/internal/pptx/pptcom"
	"office-mcp/internal/sta"
	"office-mcp/internal/store"
)

// comWorker is the COM thread the PowerPoint backend shares; it starts on
// first use. Excel instead gives each private instance its own worker, so one
// busy workbook never queues calls for another.
var comWorker = sync.OnceValues(sta.New)

// excelAutomation drives the installed Excel, or returns nil when Excel is not
// registered, in which case .xlsx/.xlsm still work without it.
func excelAutomation() store.Automation {
	if !excelcom.Available() {
		fmt.Fprintln(os.Stderr, "office-mcp: Microsoft Excel is not installed; .xlsb, live and recalculated reads are unavailable")
		return nil
	}
	return excelcom.New()
}

// powerPointAutomation returns the PowerPoint backend, or nil when PowerPoint
// is not installed.
func powerPointAutomation() store.PowerPoint {
	if !pptcom.Registered() {
		return nil
	}
	w, err := comWorker()
	if err != nil {
		fmt.Fprintln(os.Stderr, "office-mcp: PowerPoint unavailable:", err)
		return nil
	}
	// A killed server cannot quit the hidden PowerPoint, so it is released
	// after this many idle seconds rather than kept for the whole session.
	idle := time.Duration(envInt("OFFICE_MCP_POWERPOINT_IDLE", 30)) * time.Second
	return powerPoint{pptcom.New(w, idle)}
}

type powerPoint struct{ app *pptcom.App }

func (p powerPoint) Open(ctx context.Context, path string) (store.Slideshow, error) {
	pres, err := p.app.Open(ctx, path)
	if err != nil {
		return nil, err // not a typed nil inside the interface
	}
	return pres, nil
}
