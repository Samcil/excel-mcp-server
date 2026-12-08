// Command build compiles bin/office-mcp(.exe), stamping the version from
// `git describe` and keeping the previous build beside it as
// office-mcp.previous(.exe) so a bad build can be rolled back by renaming.
//
//	go run ./scripts/build
//
// If an MCP client is running the current binary, Windows refuses to replace
// it: end that client session, then build again.
package main

import (
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
)

func main() {
	if err := run(); err != nil {
		fmt.Fprintln(os.Stderr, "build:", err)
		os.Exit(1)
	}
}

func run() error {
	ext := ""
	if runtime.GOOS == "windows" {
		ext = ".exe"
	}
	out := filepath.Join("bin", "office-mcp"+ext)
	prev := filepath.Join("bin", "office-mcp.previous"+ext)

	version := "dev"
	if b, err := exec.Command("git", "describe", "--tags", "--always", "--dirty").Output(); err == nil {
		version = strings.TrimSpace(string(b))
	}
	if err := os.MkdirAll("bin", 0o755); err != nil {
		return err
	}
	if _, err := os.Stat(out); err == nil {
		if err := os.Rename(out, prev); err != nil {
			return fmt.Errorf("cannot move the current build aside (is an MCP client still running it?): %w", err)
		}
	}
	// Keep symbol/DWARF tables intact on Windows: stripping Go PE binaries with
	// `-s -w` is a well-known trigger for AV/CyberCapture heuristic false positives.
	ldflags := "-s -w -X main.version=" + version
	if runtime.GOOS == "windows" {
		ldflags = "-X main.version=" + version
	}
	cmd := exec.Command("go", "build", "-trimpath",
		"-ldflags", ldflags,
		"-o", out, "./cmd/office-mcp")
	cmd.Stdout, cmd.Stderr = os.Stdout, os.Stderr
	if err := cmd.Run(); err != nil {
		return err
	}
	fmt.Printf("built %s (%s)\n", out, version)
	return nil
}
