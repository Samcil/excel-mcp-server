// Command office-mcp is an MCP server for Excel workbooks and PowerPoint
// decks, spoken over stdio.
package main

import (
	"fmt"
	"os"
	"strconv"

	mcpserver "github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/server"
	"office-mcp/internal/store"
	"office-mcp/internal/tool"
)

var version = "dev"

func main() {
	if len(os.Args) > 1 && (os.Args[1] == "--version" || os.Args[1] == "-v") {
		fmt.Println(version)
		return
	}
	// One-shot subcommands (audit, kit, fill, validate) run and exit; with no
	// subcommand the process is the MCP server on stdio.
	if handled, err := runCLI(os.Args[1:]); handled {
		if err != nil {
			fmt.Fprintln(os.Stderr, "office-mcp:", err)
			os.Exit(1)
		}
		return
	}
	st := store.New(store.Options{
		MaxOpen:    envInt("OFFICE_MCP_MAX_OPEN", 4),
		Excel:      excelAutomation(),
		PowerPoint: powerPointAutomation(),
	})
	env := &tool.Env{Store: st, PageCells: envInt("OFFICE_MCP_PAGE_CELLS", 4000)}
	s := server.New(version, env, os.Stderr)
	err := mcpserver.ServeStdio(s)
	// Quit any hidden Excel or PowerPoint this session started.
	st.Close()
	if err != nil {
		fmt.Fprintln(os.Stderr, "office-mcp:", err)
		os.Exit(1)
	}
}

func envInt(name string, def int) int {
	if v, err := strconv.Atoi(os.Getenv(name)); err == nil && v > 0 {
		return v
	}
	return def
}
