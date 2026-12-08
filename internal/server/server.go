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
	"office-mcp/internal/tools/docxtools"
	"office-mcp/internal/tools/exceledit"
	"office-mcp/internal/tools/exceltools"
	"office-mcp/internal/tools/officetools"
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
	docxtools.Register(s, env)
	officetools.Register(s, env)
	return s
}

const instructions = `Tools for understanding, reading, polishing, analyzing, changing, diffing and porting Excel workbooks, PowerPoint decks and Word documents.

Start with excel_inspect on an unfamiliar workbook: it maps the sheets, their roles and how they depend on each other, and suggests what to call next. Read cells with excel_read (source=recalc falls back to pure Go when Excel is unavailable); look at a sheet's layout or appearance with excel_render; compare revisions with excel_diff; trace upstream/downstream formulas with excel_find; run model health audits, 2-way sensitivity heatmaps, numerical goal seek, and tornado driver rankings with excel_analyze; transform raw sheets into publication-grade tables (with cached values, semantic modeling colors, accounting borders, and auto-fit widths) in one call with excel_polish.

Start with pptx_inspect on an unfamiliar deck: read slides with pptx_read, search with pptx_find, render with pptx_render, and build or edit editorial decks (cover slides, KPI cards, styled tables, embedded images) with pptx_write.

Start with docx_inspect on an unfamiliar Word document: read sections with docx_read, search with docx_find, render pages to PNG in pure Go with docx_render, and build or edit editorial memos (masthead, callout boxes, pull quotes, KPI strips, 2-column briefs, Open Ledger cards, full-width tables, native editable OOXML charts, embedded images, page numbers) with docx_write.

Use office_brand for evidence-backed multi-source brand audits (audit), matched .potx/.dotx/.xltx template kits (kit), slot-driven filling of any company template including third-party .potx/.dotx/.xltx files (fill), and TTF glyph + text-fit validation (validate). Use office_template for quick brand discovery/WCAG contrast healing, brand.json creation, 3-file template scaffolding, numeric-coercing template filling with Excel recalc writeback, and OOXML/collision validation.`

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
