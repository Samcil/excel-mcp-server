package exceltools

import (
	"context"
	"testing"

	"office-mcp/internal/excel/xlsx"
)

// firstSheet names the workbook's first worksheet, so the real-workbook test
// needs no knowledge of the workbook it is pointed at.
func firstSheet(t *testing.T, path string) string {
	t.Helper()
	wb, err := xlsx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	defer wb.Close()
	sheets, err := wb.Sheets(context.Background())
	if err != nil {
		t.Fatal(err)
	}
	for _, s := range sheets {
		if !s.IsChart {
			return s.Name
		}
	}
	t.Skip("no worksheet")
	return ""
}
