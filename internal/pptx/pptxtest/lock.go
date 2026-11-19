package pptxtest

import (
	"errors"
	"os"
	"path/filepath"
	"testing"
	"time"
)

// LockPowerPoint serialises tests that drive PowerPoint across packages.
//
// PowerPoint runs as a single instance per user, and `go test ./...` runs
// packages in parallel, so two packages' tests would share — and count — the
// same POWERPNT.EXE. The lock is a file created exclusively in the temp
// directory and released in Cleanup, after anything registered later (such as
// closing PowerPoint) has run. A lock left by a killed test run is treated as
// stale after ten minutes.
func LockPowerPoint(t testing.TB) {
	t.Helper()
	path := filepath.Join(os.TempDir(), "office-mcp-powerpoint-test.lock")
	deadline := time.Now().Add(5 * time.Minute)
	for {
		f, err := os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
		if err == nil {
			f.Close()
			t.Cleanup(func() { os.Remove(path) })
			return
		}
		if !errors.Is(err, os.ErrExist) {
			t.Fatalf("PowerPoint test lock: %v", err)
		}
		if info, statErr := os.Stat(path); statErr == nil && time.Since(info.ModTime()) > 10*time.Minute {
			os.Remove(path)
			continue
		}
		if time.Now().After(deadline) {
			t.Fatalf("PowerPoint test lock %s held for over 5 minutes", path)
		}
		time.Sleep(100 * time.Millisecond)
	}
}
