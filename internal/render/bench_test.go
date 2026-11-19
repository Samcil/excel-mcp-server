package render

import (
	"context"
	"os"
	"path/filepath"
	"sync"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
	"office-mcp/internal/excel"
	"office-mcp/internal/excel/xlsx"
)

const benchRows, benchCols = 7160, 55

var (
	benchOnce sync.Once
	benchPath string
	benchErr  error
)

// largeWorkbook writes a 7160 × 55 sheet (393,800 cells) shaped like a
// calculation sheet: a date column, input columns, same-sheet and cross-sheet
// formula columns with cached values, a few labels and errors.
func largeWorkbook(tb testing.TB) string {
	benchOnce.Do(func() {
		dir, err := tempDirOutsideTest()
		if err != nil {
			benchErr = err
			return
		}
		benchPath = filepath.Join(dir, "large.xlsx")
		benchErr = writeLargeWorkbook(benchPath)
	})
	if benchErr != nil {
		tb.Fatal(benchErr)
	}
	return benchPath
}

func writeLargeWorkbook(path string) error {
	f := excelize.NewFile()
	defer f.Close()
	if _, err := f.NewSheet("Data"); err != nil {
		return err
	}
	sw, err := f.NewStreamWriter("Sheet1")
	if err != nil {
		return err
	}
	date, _ := f.NewStyle(&excelize.Style{NumFmt: 14})
	row := make([]any, benchCols)
	for r := 1; r <= benchRows; r++ {
		for c := 0; c < benchCols; c++ {
			switch {
			case r == 1:
				row[c] = "Heading " + excel.ColumnName(c+1)
			case c == 0:
				row[c] = excelize.Cell{StyleID: date, Value: 46000 + r}
			case c < 12:
				row[c] = float64(r*c) / 7
			case c < 40:
				row[c] = excelize.Cell{Formula: "B" + itoa(r) + "*2", Value: float64(r)}
			case c < 48:
				row[c] = excelize.Cell{Formula: "Data!A" + itoa(r), Value: 1.5}
			default:
				row[c] = nil
			}
		}
		if err := sw.SetRow("A"+itoa(r), row); err != nil {
			return err
		}
	}
	if err := sw.Flush(); err != nil {
		return err
	}
	return f.SaveAs(path)
}

func itoa(i int) string { return excel.CellName(1, i)[1:] }

// benchDir holds the generated workbook for the whole test binary; TestMain
// removes it.
var benchDir string

func tempDirOutsideTest() (string, error) {
	var err error
	benchDir, err = os.MkdirTemp("", "office-mcp-render-bench")
	return benchDir, err
}

func TestMain(m *testing.M) {
	code := m.Run()
	if benchDir != "" {
		os.RemoveAll(benchDir)
	}
	os.Exit(code)
}

// layoutOnce is the whole layout path of excel_render: read, appearance,
// draw, encode.
func layoutOnce(tb testing.TB, sh excel.Sheet) []byte {
	ctx := context.Background()
	r, err := sh.UsedRange(ctx)
	if err != nil {
		tb.Fatal(err)
	}
	g, err := sh.Read(ctx, r, excel.Values|excel.Formulas)
	if err != nil {
		tb.Fatal(err)
	}
	app, err := sh.(excel.AppearanceReader).Appearance(ctx, r)
	if err != nil {
		tb.Fatal(err)
	}
	res := Layout(g, app, LayoutOptions{Title: "Sheet1!" + r.String()})
	png, err := EncodePNG(res.Image)
	if err != nil {
		tb.Fatal(err)
	}
	return png
}

func openSheet(tb testing.TB, path string) (*xlsx.Workbook, excel.Sheet) {
	wb, err := xlsx.Open(path)
	if err != nil {
		tb.Fatal(err)
	}
	sh, err := wb.Sheet(context.Background(), "Sheet1")
	if err != nil {
		tb.Fatal(err)
	}
	return wb, sh
}

// BenchmarkLayoutLargeWarm is a repeat render of a workbook the store already
// holds open, the common case.
func BenchmarkLayoutLargeWarm(b *testing.B) {
	wb, sh := openSheet(b, largeWorkbook(b))
	defer wb.Close()
	layoutOnce(b, sh)
	b.ResetTimer()
	for b.Loop() {
		layoutOnce(b, sh)
	}
}

// BenchmarkLayoutLargeCold includes opening the file and the first parse.
func BenchmarkLayoutLargeCold(b *testing.B) {
	path := largeWorkbook(b)
	for b.Loop() {
		wb, sh := openSheet(b, path)
		layoutOnce(b, sh)
		wb.Close()
	}
}

// TestLayoutLargeWithinBudget checks the performance bar: the layout of a
// ~400k-cell sheet, warm, in under 2 s (with headroom for slow CI machines
// the bar is asserted at 4 s; the benchmark reports the real figure).
func TestLayoutLargeWithinBudget(t *testing.T) {
	if testing.Short() {
		t.Skip("writes a 400k-cell workbook")
	}
	wb, sh := openSheet(t, largeWorkbook(t))
	defer wb.Close()
	start := time.Now()
	layoutOnce(t, sh)
	cold := time.Since(start)
	start = time.Now()
	png := layoutOnce(t, sh)
	warm := time.Since(start)
	t.Logf("layout of %d cells: first %v, warm %v, PNG %d KB", benchRows*benchCols, cold, warm, len(png)/1024)
	writeLook(t, "bench-layout-large.png", png)
	if warm > 4*time.Second {
		t.Errorf("warm layout took %v", warm)
	}
}
