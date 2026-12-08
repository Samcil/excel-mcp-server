// Package docxtools holds the Word (.docx) tools. Each file defines one tool
// as a tool.Spec; Register adds them all.
package docxtools

import (
	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/tool"
)

// Register adds every Word tool to s.
func Register(s *server.MCPServer, env *tool.Env) {
	tool.Add(s, env, inspectSpec)
	tool.Add(s, env, readSpec)
	tool.Add(s, env, findSpec)
	tool.Add(s, env, writeSpec)
	tool.Add(s, env, renderSpec)
}
