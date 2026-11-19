package xlsx

import (
	"context"

	"office-mcp/internal/excel"
)

var _ excel.FeatureReader = (*Sheet)(nil)

// Features reads merges, comments (legacy notes and threaded), hyperlinks,
// data validation, conditional formats, pictures, frozen panes and sheet
// protection straight from the package.
func (s *Sheet) Features(ctx context.Context) (*excel.SheetFeatures, error) {
	if s.wb.stale {
		return nil, errStale
	}
	return s.wb.pkg.SheetFeatures(s.name)
}
