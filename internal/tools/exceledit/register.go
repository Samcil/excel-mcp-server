// Package exceledit holds the Excel tools that change a workbook. Each file
// defines one tool as a tool.Spec; Register adds them all. Every change goes
// through store.EditWorkbook, which locks the file, saves atomically (or, for
// a workbook open in the user's Excel, edits it there unsaved) and
// invalidates the read cache.
package exceledit

import (
	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/tool"
)

// Register adds every editing tool to s.
func Register(s *server.MCPServer, env *tool.Env) {
	tool.Add(s, env, createSpec)
	tool.Add(s, env, writeSpec)
	tool.Add(s, env, replaceSpec)
	tool.Add(s, env, formatSpec)
	tool.Add(s, env, sheetSpec)
	tool.Add(s, env, nameSpec)
	tool.Add(s, env, tableSpec)
	tool.Add(s, env, featureSpec)
	tool.Add(s, env, polishSpec)
	tool.Add(s, env, analyzeSpec)
}
