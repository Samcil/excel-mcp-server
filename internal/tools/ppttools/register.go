// Package ppttools holds the PowerPoint tools. Each file defines one tool as
// a tool.Spec; Register adds them all.
package ppttools

import (
	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/tool"
)

// Register adds every PowerPoint tool to s.
func Register(s *server.MCPServer, env *tool.Env) {
	tool.Add(s, env, inspectSpec)
	tool.Add(s, env, readSpec)
	tool.Add(s, env, findSpec)
	tool.Add(s, env, renderSpec)
	tool.Add(s, env, writeSpec)
}
