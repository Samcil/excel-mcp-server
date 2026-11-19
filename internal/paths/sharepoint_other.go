//go:build !windows

package paths

// SharePointResolver has no sync-engine registry to read off Windows.
type SharePointResolver struct{}

func NewSharePointResolver() *SharePointResolver                { return &SharePointResolver{} }
func (r *SharePointResolver) Resolve(url string) (string, bool) { return "", false }
