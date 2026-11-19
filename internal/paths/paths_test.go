package paths

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestResolveLocalPaths(t *testing.T) {
	dir := t.TempDir()
	file := filepath.Join(dir, "Book.XLSX")
	if err := os.WriteFile(file, []byte("x"), 0o644); err != nil {
		t.Fatal(err)
	}
	tests := []struct {
		in   string
		exts []string
		want string // or the error it must contain
		ok   bool
	}{
		{file, nil, file, true},
		{`"` + file + `" `, []string{".xlsx"}, file, true},
		{filepath.Join(dir, ".", "Book.XLSX"), []string{".xlsx", ".xlsm"}, file, true},
		{"Book.xlsx", nil, "must be absolute", false},
		{"", nil, "path is required", false},
		{filepath.Join(dir, "none.xlsx"), nil, "no file at", false},
		{dir, nil, "is a folder", false},
		{file, []string{".pptx"}, "is not a .pptx file", false},
	}
	for _, tt := range tests {
		got, err := Resolve(tt.in, tt.exts...)
		switch {
		case tt.ok && (err != nil || got != tt.want):
			t.Errorf("Resolve(%q) = %q, %v; want %q", tt.in, got, err, tt.want)
		case !tt.ok && (err == nil || !strings.Contains(err.Error(), tt.want)):
			t.Errorf("Resolve(%q) error = %v; want one containing %q", tt.in, err, tt.want)
		}
	}
}

func TestStripQuery(t *testing.T) {
	for in, want := range map[string]string{
		"https://x/a/b.xlsx?web=1":     "https://x/a/b.xlsx",
		"https://x/a/b.xlsx#Sheet1!A1": "https://x/a/b.xlsx",
		"https://x/a/b.xlsx":           "https://x/a/b.xlsx",
	} {
		if got := stripQuery(in); got != want {
			t.Errorf("stripQuery(%q) = %q", in, got)
		}
	}
}
