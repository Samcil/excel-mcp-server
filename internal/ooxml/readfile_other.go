//go:build !windows

package ooxml

import "os"

// ReadFileShared on non-Windows falls back to a standard os.ReadFile.
func ReadFileShared(path string) ([]byte, error) {
	return os.ReadFile(path)
}
