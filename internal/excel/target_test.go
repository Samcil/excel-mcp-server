package excel

import (
	"context"
	"strings"
	"testing"
)

// namesOnly is a Workbook that knows only its defined names.
type namesOnly []DefinedName

func (n namesOnly) Path() string                                 { return "names.xlsx" }
func (n namesOnly) Backend() string                              { return "test" }
func (n namesOnly) Sheets(context.Context) ([]SheetInfo, error)  { return nil, nil }
func (n namesOnly) Sheet(context.Context, string) (Sheet, error) { return nil, ErrNotFound }
func (n namesOnly) Names(context.Context) ([]DefinedName, error) { return n, nil }

// TestResolveTargetNameScope: a name resolves to the given sheet's local
// name, else the workbook-scope one, and never to another sheet's local
// name, which used to win whenever it came last.
func TestResolveTargetNameScope(t *testing.T) {
	wb := namesOnly{
		{Name: "rate", RefersTo: "Sheet2!$B$2", Scope: "Sheet2"},
		{Name: "rate", RefersTo: "Sheet1!$A$1"},
		{Name: "rate", RefersTo: "Sheet3!$C$3", Scope: "Sheet3"},
		{Name: "onlyLocal", RefersTo: "Sheet2!$D$4", Scope: "Sheet2"},
	}
	tests := []struct {
		sheet, name, want, err string
	}{
		{"", "rate", "Sheet1!A1", ""},
		{"Sheet1", "rate", "Sheet1!A1", ""},
		{"sheet2", "RATE", "Sheet2!B2", ""},
		{"Sheet3", "rate", "Sheet3!C3", ""},
		{"Sheet2", "onlyLocal", "Sheet2!D4", ""},
		{"", "onlyLocal", "", "local to sheet Sheet2"},
		{"Sheet1", "onlyLocal", "", "local to sheet Sheet2"},
		{"", "missing", "", "neither an A1 range nor a defined name"},
	}
	for _, tt := range tests {
		sheet, r, err := ResolveTarget(context.Background(), wb, tt.sheet, tt.name)
		if tt.err != "" {
			if err == nil || !strings.Contains(err.Error(), tt.err) {
				t.Errorf("%s on %q: err = %v, want %q", tt.name, tt.sheet, err, tt.err)
			}
			continue
		}
		if err != nil {
			t.Errorf("%s on %q: %v", tt.name, tt.sheet, err)
			continue
		}
		if got := sheet + "!" + r.String(); got != tt.want {
			t.Errorf("%s on %q = %s, want %s", tt.name, tt.sheet, got, tt.want)
		}
	}
}
