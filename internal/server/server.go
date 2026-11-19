// Package server assembles the MCP server: it registers every tool and wraps
// each call with timing and panic recovery.
package server

import (
	"context"
	"fmt"
	"io"
	"runtime/debug"
	"time"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/tool"
	"office-mcp/internal/tools/exceledit"
	"office-mcp/internal/tools/exceltools"
	"office-mcp/internal/tools/ppttools"
)

// Name is the server name clients see.
const Name = "office"

// New builds the server. log receives one line per call (stderr in
// production; stdout is the MCP channel and must stay clean).
func New(version string, env *tool.Env, log io.Writer) *server.MCPServer {
	s := server.NewMCPServer(Name, version,
		server.WithToolCapabilities(false),
		server.WithInstructions(instructions),
		server.WithToolHandlerMiddleware(middleware(log)),
	)
	exceltools.Register(s, env)
	exceledit.Register(s, env)
	ppttools.Register(s, env)
	return s
}

const instructions = `Tools for understanding, reading, changing and porting Excel workbooks and PowerPoint decks.

Start with excel_inspect on an unfamiliar workbook: it maps the sheets, their roles and how they depend on each other, and suggests what to call next. Read cells with excel_read; look at a sheet's layout with excel_render.

Start with pptx_inspect on an unfamiliar deck: it maps the slides and their roles. Read slide content with pptx_read, search with pptx_find, and see slides with pptx_render.`

func middleware(log io.Writer) server.ToolHandlerMiddleware {
	return func(next server.ToolHandlerFunc) server.ToolHandlerFunc {
		return func(ctx context.Context, req mcp.CallToolRequest) (res *mcp.CallToolResult, err error) {
			start := time.Now()
			defer func() {
				if p := recover(); p != nil {
					fmt.Fprintf(log, "panic in %s: %v\n%s", req.Params.Name, p, debug.Stack())
					res, err = mcp.NewToolResultError(fmt.Sprintf("internal error in %s: %v", req.Params.Name, p)), nil
				}
				status := "ok"
				if res != nil && res.IsError {
					status = "error"
				}
				fmt.Fprintf(log, "%-16s %8.3fs %s\n", req.Params.Name, time.Since(start).Seconds(), status)
			}()
			return next(ctx, req)
		}
	}
}
