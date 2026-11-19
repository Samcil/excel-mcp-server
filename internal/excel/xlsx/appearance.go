package xlsx

import (
	"context"

	"office-mcp/internal/excel"
)

var _ excel.AppearanceReader = (*Sheet)(nil)

// Appearance reads widths, heights, formats, merges, panes and gridlines from
// the package on disk. Styles are resolved once per workbook, by xf index.
func (s *Sheet) Appearance(ctx context.Context, r excel.Rect) (*excel.Appearance, error) {
	if s.wb.stale {
		return nil, errStale
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return s.wb.pkg.Appearance(s.name, r)
}
