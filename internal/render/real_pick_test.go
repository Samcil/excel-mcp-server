package render

import (
	"context"
	"testing"

	"office-mcp/internal/excel/xlsx"
)

// pickSheets returns the largest and the smallest non-empty sheets, so the
// real-workbook test needs no knowledge of the workbook it is pointed at.
func pickSheets(t *testing.T, wb *xlsx.Workbook) (largest, smallest string) {
	t.Helper()
	sheets, err := wb.Sheets(context.Background())
	if err != nil {
		t.Fatal(err)
	}
	most, least := -1, int(^uint(0)>>1)
	for _, s := range sheets {
		n := s.UsedRange.Cells()
		if s.IsChart || n < 4 {
			continue
		}
		if n > most {
			most, largest = n, s.Name
		}
		if n < least {
			least, smallest = n, s.Name
		}
	}
	if largest == "" {
		t.Skip("no sheet with data")
	}
	return largest, smallest
}
