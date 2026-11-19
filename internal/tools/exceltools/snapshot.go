package exceltools

import (
	"context"
	"fmt"
	"runtime"
	"strings"
	"sync"

	"office-mcp/internal/analysis"
	"office-mcp/internal/excel"
)

// A snapshot is one pass over a workbook shared by excel_inspect, excel_find
// and excel_export: every sheet asked for is read at most once (values and
// formulas together), scanned into an analysis.Sheet, and cached on the open
// workbook so a repeat call on an unchanged file reads nothing.

// Sampling. A big sheet is almost always a block filled down from a few
// template rows, so its top rows show its formula families, its density and
// what it reads. Sampled results say so; full reads are one argument away.
const (
	sampleCells   = 60_000
	minSampleRows = 300
)

type readPlan struct {
	sheets []string // nil: every worksheet
	sample bool     // read only the top rows of big sheets
}

type snapshot struct {
	wb    excel.Workbook
	model *analysis.Model
}

// sampled lists the sheets read only in part.
func (s *snapshot) sampled() []*analysis.Sheet {
	var out []*analysis.Sheet
	for _, sh := range s.model.Sheets {
		if sh.Sampled {
			out = append(out, sh)
		}
	}
	return out
}

func takeSnapshot(ctx context.Context, wb excel.Workbook, plan readPlan) (*snapshot, error) {
	infos, err := wb.Sheets(ctx)
	if err != nil {
		return nil, err
	}
	names, err := wb.Names(ctx)
	if err != nil {
		return nil, err
	}
	var targets []excel.SheetInfo
	for _, name := range plan.sheets {
		if !hasSheet(infos, name) {
			return nil, fmt.Errorf("sheet %q: %w; the sheets are %s", name, excel.ErrNotFound, sheetList(infos))
		}
	}
	for _, in := range infos {
		if in.IsChart || (plan.sheets != nil && !containsFold(plan.sheets, in.Name)) {
			continue
		}
		targets = append(targets, in)
	}
	sheets, err := scanSheets(ctx, wb, targets, plan.sample)
	if err != nil {
		return nil, err
	}
	return &snapshot{wb: wb, model: analysis.NewModel(infos, sheets, names)}, nil
}

// readRect is what to read of a sheet: all of it, or its top rows.
func readRect(used excel.Rect, sample bool) (excel.Rect, bool) {
	if !sample || used.Cells() <= sampleCells {
		return used, false
	}
	rows := max(minSampleRows, sampleCells/used.Cols())
	if rows >= used.Rows() {
		return used, false
	}
	r := used
	r.Row2 = r.Row1 + rows - 1
	return r, true
}

func scanSheets(ctx context.Context, wb excel.Workbook, targets []excel.SheetInfo, sample bool) ([]*analysis.Sheet, error) {
	cache := sheetCacheOf(wb)
	out := make([]*analysis.Sheet, len(targets))
	workers := 1
	if cr, ok := wb.(excel.ConcurrentReader); ok && cr.ConcurrentReads() {
		workers = min(runtime.GOMAXPROCS(0), len(targets))
	}
	jobs := make(chan int)
	var wg sync.WaitGroup
	for range max(workers, 1) {
		wg.Add(1)
		go func() {
			defer wg.Done()
			for i := range jobs {
				out[i] = scanOne(ctx, wb, cache, targets[i], sample)
			}
		}()
	}
	for i := range targets {
		if ctx.Err() != nil {
			break
		}
		jobs <- i
	}
	close(jobs)
	wg.Wait()
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return out, nil
}

func scanOne(ctx context.Context, wb excel.Workbook, cache *sheetCache, info excel.SheetInfo, sample bool) *analysis.Sheet {
	rect, sampled := readRect(info.UsedRange, sample)
	if s := cache.get(info.Name, info.UsedRange, rect); s != nil {
		return s
	}
	if rect.IsZero() {
		return analysis.Scan(info, excel.NewGrid(rect), false)
	}
	sh, err := wb.Sheet(ctx, info.Name)
	if err != nil {
		return analysis.Failed(info, err)
	}
	g, err := sh.Read(ctx, rect, excel.Values|excel.Formulas)
	if err != nil {
		return analysis.Failed(info, err)
	}
	s := analysis.Scan(info, g, sampled)
	cache.put(info.Name, rect, s)
	return s
}

// sheetCache keeps scanned sheets on the open workbook. A full scan serves
// later sampled requests too.
type sheetCache struct {
	mu     sync.Mutex
	sheets map[string]*analysis.Sheet // name + "|" + rect
}

func sheetCacheOf(wb excel.Workbook) *sheetCache {
	if m, ok := wb.(excel.Memoizer); ok {
		v, err := m.Memo("exceltools.sheets", func() (any, error) {
			return &sheetCache{sheets: map[string]*analysis.Sheet{}}, nil
		})
		if err == nil {
			return v.(*sheetCache)
		}
	}
	return &sheetCache{sheets: map[string]*analysis.Sheet{}}
}

func (c *sheetCache) get(name string, used, rect excel.Rect) *analysis.Sheet {
	c.mu.Lock()
	defer c.mu.Unlock()
	if s := c.sheets[name+"|"+used.String()]; s != nil {
		return s
	}
	return c.sheets[name+"|"+rect.String()]
}

func (c *sheetCache) put(name string, rect excel.Rect, s *analysis.Sheet) {
	c.mu.Lock()
	defer c.mu.Unlock()
	c.sheets[name+"|"+rect.String()] = s
}

func hasSheet(infos []excel.SheetInfo, name string) bool {
	for _, in := range infos {
		if strings.EqualFold(in.Name, name) {
			return true
		}
	}
	return false
}

func containsFold(list []string, s string) bool {
	for _, v := range list {
		if strings.EqualFold(v, s) {
			return true
		}
	}
	return false
}

func sheetList(infos []excel.SheetInfo) string {
	names := make([]string, len(infos))
	for i, in := range infos {
		names[i] = fmt.Sprintf("%q", in.Name)
	}
	return strings.Join(names, ", ")
}
