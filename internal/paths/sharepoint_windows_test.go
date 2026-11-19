//go:build windows

package paths

import (
	"os"
	"path/filepath"
	"testing"
)

func touch(t *testing.T, path string) {
	t.Helper()
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte("x"), 0o644); err != nil {
		t.Fatal(err)
	}
}

// TestResolveDecodesTheWholeURL: browsers percent-encode the library part
// of a URL too ("Shared%20Documents"), while the OneDrive registry records
// it with literal spaces, so matching before decoding missed every such URL.
func TestResolveDecodesTheWholeURL(t *testing.T) {
	dir := t.TempDir()
	lib, other := filepath.Join(dir, "lib"), filepath.Join(dir, "other")
	touch(t, filepath.Join(lib, "Folder A", "f.xlsx"))
	touch(t, filepath.Join(lib, "Sub", "deep.xlsx"))
	touch(t, filepath.Join(other, "deep.xlsx"))
	touch(t, filepath.Join(dir, "lib2", "g.xlsx"))
	r := newSharePointResolver([]spMapping{
		{urlPrefix: "https://x.sharepoint.com/sites/A/Shared Documents/", localPath: lib},
		{urlPrefix: "https://x.sharepoint.com/sites/A/Shared%20Documents/Sub/", localPath: other},
		{urlPrefix: "https://x.sharepoint.com/sites/A/Shared Documents2/", localPath: filepath.Join(dir, "lib2")},
	})
	tests := []struct {
		url, want string
	}{
		{"https://x.sharepoint.com/sites/A/Shared Documents/Folder A/f.xlsx", filepath.Join(lib, "Folder A", "f.xlsx")},
		{"https://x.sharepoint.com/sites/A/Shared%20Documents/Folder%20A/f.xlsx", filepath.Join(lib, "Folder A", "f.xlsx")},
		{"https://X.SharePoint.com/sites/a/shared%20documents/Folder%20A/f.xlsx", filepath.Join(lib, "Folder A", "f.xlsx")},
		// The longer, more specific mapping wins, whichever way either is written.
		{"https://x.sharepoint.com/sites/A/Shared Documents/Sub/deep.xlsx", filepath.Join(other, "deep.xlsx")},
		{"https://x.sharepoint.com/sites/A/Shared Documents2/g.xlsx", filepath.Join(dir, "lib2", "g.xlsx")},
		{"https://x.sharepoint.com/sites/A/Shared%20Documents/missing.xlsx", ""},
		{"https://y.sharepoint.com/sites/A/Shared%20Documents/Folder%20A/f.xlsx", ""},
	}
	for _, tt := range tests {
		got, ok := r.Resolve(tt.url)
		if ok != (tt.want != "") || got != tt.want {
			t.Errorf("Resolve(%s) = %q, %v; want %q", tt.url, got, ok, tt.want)
		}
	}
}

func TestMappingsFromEnv(t *testing.T) {
	t.Setenv("SHAREPOINT_SYNC_MAPPINGS", ` https://x/a|C:\A ; bad ; https://x/b/|C:\B;|C:\C`)
	r := &SharePointResolver{}
	r.discoverFromEnv()
	if len(r.mappings) != 2 || r.mappings[0].urlPrefix != "https://x/a/" || r.mappings[1].localPath != `C:\B` {
		t.Errorf("mappings = %+v", r.mappings)
	}
}
