//go:build windows

package paths

import (
	"fmt"
	neturl "net/url"
	"os"
	"path/filepath"
	"slices"
	"sort"
	"strings"

	"golang.org/x/sys/windows/registry"
)

// SharePointResolver maps SharePoint/OneDrive URLs to locally-synced paths.
// It discovers mappings from the Windows OneDrive sync engine registry and
// allows manual overrides via the SHAREPOINT_SYNC_MAPPINGS environment variable.
type SharePointResolver struct {
	mappings []spMapping
}

// spMapping is a single URL-prefix → local-path mapping.
type spMapping struct {
	urlPrefix string // e.g. "https://contoso.sharepoint.com/sites/Team/Shared Documents/"
	localPath string // e.g. "C:\Users\me\Contoso\Team - Shared Documents"
}

// NewSharePointResolver discovers OneDrive sync mappings from the Windows
// registry (HKCU\Software\SyncEngines\Providers\OneDrive) and merges any
// manual overrides from the SHAREPOINT_SYNC_MAPPINGS environment variable.
//
// Env var format: "url1|path1;url2|path2" (semicolon-separated pairs, pipe-delimited).
func NewSharePointResolver() *SharePointResolver {
	r := &SharePointResolver{}
	r.discoverFromRegistry()
	r.discoverFromEnv()
	return newSharePointResolver(r.mappings)
}

// newSharePointResolver resolves through the given mappings, longest (most
// specific) URL prefix first.
func newSharePointResolver(mappings []spMapping) *SharePointResolver {
	r := &SharePointResolver{mappings: slices.Clone(mappings)}
	for i := range r.mappings {
		r.mappings[i].urlPrefix = unescapeURL(r.mappings[i].urlPrefix)
	}
	sort.SliceStable(r.mappings, func(i, j int) bool {
		return len(r.mappings[i].urlPrefix) > len(r.mappings[j].urlPrefix)
	})
	return r
}

// Resolve attempts to map a SharePoint/OneDrive URL to a local file path.
// Returns (localPath, true) if a mapping matches AND the local file exists,
// or ("", false) otherwise. The URL is percent-decoded before matching,
// since a browser encodes the library part ("Shared%20Documents") that the
// sync registry records with literal spaces.
func (r *SharePointResolver) Resolve(url string) (string, bool) {
	url = unescapeURL(url)
	for _, m := range r.mappings {
		if len(url) < len(m.urlPrefix) || !strings.EqualFold(url[:len(m.urlPrefix)], m.urlPrefix) {
			continue
		}
		remainder := strings.ReplaceAll(url[len(m.urlPrefix):], "/", string(filepath.Separator))
		localPath := filepath.Join(m.localPath, remainder)
		if _, err := os.Stat(localPath); err == nil {
			return localPath, true
		}
	}
	return "", false
}

// unescapeURL percent-decodes u, or returns it unchanged when it is not
// valid percent-encoding (a literal % in a file name).
func unescapeURL(u string) string {
	if decoded, err := neturl.PathUnescape(u); err == nil {
		return decoded
	}
	return u
}

// HasMappings returns true if any URL→local mappings were discovered.
func (r *SharePointResolver) HasMappings() bool {
	return len(r.mappings) > 0
}

// MappingCount returns the number of discovered URL→local mappings.
func (r *SharePointResolver) MappingCount() int {
	return len(r.mappings)
}

// DebugSummary returns a human-readable list of all known mappings.
func (r *SharePointResolver) DebugSummary() string {
	if len(r.mappings) == 0 {
		return "No SharePoint sync mappings discovered"
	}
	var sb strings.Builder
	sb.WriteString(fmt.Sprintf("SharePoint sync mappings (%d):\n", len(r.mappings)))
	for _, m := range r.mappings {
		sb.WriteString(fmt.Sprintf("  %s → %s\n", m.urlPrefix, m.localPath))
	}
	return sb.String()
}

// discoverFromRegistry reads OneDrive sync folder mappings from the Windows
// registry. Each subkey under HKCU\Software\SyncEngines\Providers\OneDrive
// contains UrlNamespace (URL prefix) and MountPoint (local folder).
func (r *SharePointResolver) discoverFromRegistry() {
	const regPath = `Software\SyncEngines\Providers\OneDrive`

	key, err := registry.OpenKey(registry.CURRENT_USER, regPath, registry.ENUMERATE_SUB_KEYS)
	if err != nil {
		return // OneDrive not installed or no sync configured
	}
	defer key.Close()

	subkeys, err := key.ReadSubKeyNames(-1)
	if err != nil {
		return
	}

	// Track seen URL→local pairs to avoid duplicates (registry can have
	// multiple entries for the same library).
	seen := make(map[string]bool)

	for _, subkeyName := range subkeys {
		sk, err := registry.OpenKey(key, subkeyName, registry.QUERY_VALUE)
		if err != nil {
			continue
		}

		urlNamespace, _, err1 := sk.GetStringValue("UrlNamespace")
		mountPoint, _, err2 := sk.GetStringValue("MountPoint")
		sk.Close()

		if err1 != nil || err2 != nil || urlNamespace == "" || mountPoint == "" {
			continue
		}

		// Normalise: ensure URL prefix ends with / for clean prefix matching.
		if !strings.HasSuffix(urlNamespace, "/") {
			urlNamespace += "/"
		}

		dedup := strings.ToLower(urlNamespace) + "|" + strings.ToLower(mountPoint)
		if seen[dedup] {
			continue
		}
		seen[dedup] = true

		r.mappings = append(r.mappings, spMapping{
			urlPrefix: urlNamespace,
			localPath: mountPoint,
		})
	}
}

// discoverFromEnv reads manual overrides from the SHAREPOINT_SYNC_MAPPINGS env var.
// Format: "url1|path1;url2|path2"
func (r *SharePointResolver) discoverFromEnv() {
	envVal := os.Getenv("SHAREPOINT_SYNC_MAPPINGS")
	if envVal == "" {
		return
	}

	pairs := strings.Split(envVal, ";")
	for _, pair := range pairs {
		pair = strings.TrimSpace(pair)
		if pair == "" {
			continue
		}
		parts := strings.SplitN(pair, "|", 2)
		if len(parts) != 2 {
			continue
		}
		urlPrefix := strings.TrimSpace(parts[0])
		localPath := strings.TrimSpace(parts[1])
		if urlPrefix == "" || localPath == "" {
			continue
		}
		if !strings.HasSuffix(urlPrefix, "/") {
			urlPrefix += "/"
		}
		r.mappings = append(r.mappings, spMapping{
			urlPrefix: urlPrefix,
			localPath: localPath,
		})
	}
}
