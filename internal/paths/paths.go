// Package paths turns what a caller passes as a file into a local path.
package paths

import (
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"sync"
)

var (
	resolverOnce sync.Once
	resolver     *SharePointResolver
)

// Resolve returns the local path for p, which is either an absolute path or
// the https:// URL of a SharePoint/OneDrive file synced to this computer. It
// checks the file exists and, when exts is non-empty, that its extension is
// one of them (case-insensitive, with the dot).
func Resolve(p string, exts ...string) (string, error) {
	p = strings.TrimSpace(strings.Trim(strings.TrimSpace(p), `"`))
	if p == "" {
		return "", fmt.Errorf("path is required")
	}
	if strings.HasPrefix(strings.ToLower(p), "https://") || strings.HasPrefix(strings.ToLower(p), "http://") {
		resolverOnce.Do(func() { resolver = NewSharePointResolver() })
		local, ok := resolver.Resolve(stripQuery(p))
		if !ok {
			return "", fmt.Errorf("%s is not a file synced to this computer; sync its library with OneDrive, or pass the local path", p)
		}
		p = local
	}
	if !filepath.IsAbs(p) {
		return "", fmt.Errorf("path %q must be absolute", p)
	}
	p = filepath.Clean(p)
	info, err := os.Stat(p)
	if err != nil {
		if os.IsNotExist(err) {
			return "", fmt.Errorf("no file at %s", p)
		}
		return "", err
	}
	if info.IsDir() {
		return "", fmt.Errorf("%s is a folder, not a file", p)
	}
	if len(exts) > 0 && !slices.Contains(exts, strings.ToLower(filepath.Ext(p))) {
		return "", fmt.Errorf("%s is not a %s file", filepath.Base(p), strings.Join(exts, ", "))
	}
	return p, nil
}

// ResolveOutput validates an output path for a file that may not exist yet.
func ResolveOutput(p string, exts ...string) (string, error) {
	p = strings.TrimSpace(strings.Trim(strings.TrimSpace(p), `"`))
	if p == "" {
		return "", fmt.Errorf("path is required")
	}
	if !filepath.IsAbs(p) {
		return "", fmt.Errorf("path %q must be absolute", p)
	}
	p = filepath.Clean(p)
	if info, err := os.Stat(p); err == nil && info.IsDir() {
		return "", fmt.Errorf("%s is a folder, not a file", p)
	}
	if len(exts) > 0 && !slices.Contains(exts, strings.ToLower(filepath.Ext(p))) {
		return "", fmt.Errorf("%s is not a %s file", filepath.Base(p), strings.Join(exts, ", "))
	}
	return p, nil
}

// stripQuery drops a URL's ?query and #fragment, which SharePoint adds to
// links (e.g. ?web=1) but which are not part of the file's path.
func stripQuery(u string) string {
	if i := strings.IndexAny(u, "?#"); i >= 0 {
		return u[:i]
	}
	return u
}
