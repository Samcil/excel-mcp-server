package officetools

import (
	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/tool"
)

// Register adds cross-format Office tools (brand/template discovery & creation)
// to the MCP server.
func Register(s *server.MCPServer, env *tool.Env) {
	tool.Add(s, env, templateSpec)
	tool.Add(s, env, brandSpec)
}
