package exceledit

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/paths"
	"office-mcp/internal/tool"
)

type createArgs struct {
	Path      string   `json:"path" jsonschema:"Absolute path for the new workbook (.xlsx or .xlsm)"`
	Sheets    []string `json:"sheets,omitempty" jsonschema:"Initial sheet names in tab order (default: [\"Sheet1\"])"`
	Overwrite bool     `json:"overwrite,omitempty" jsonschema:"Replace an existing file at path (default: false)"`
}

func (a *createArgs) Normalize() error {
	p, err := paths.ResolveOutput(a.Path, ".xlsx", ".xlsm")
	if err != nil {
		return err
	}
	a.Path = p
	seen := map[string]bool{}
	for i, name := range a.Sheets {
		name = strings.TrimSpace(name)
		if name == "" {
			return fmt.Errorf("sheets[%d] cannot be empty", i)
		}
		if len(name) > 31 || strings.ContainsAny(name, `:\/*?[]`) {
			return fmt.Errorf("invalid sheet name %q (at most 31 chars, none of : \\ / * ? [ ])", name)
		}
		k := strings.ToLower(name)
		if seen[k] {
			return fmt.Errorf("duplicate sheet name %q", name)
		}
		seen[k] = true
		a.Sheets[i] = name
	}
	if len(a.Sheets) == 0 {
		a.Sheets = []string{"Sheet1"}
	}
	return nil
}

var createSpec = tool.Spec[createArgs]{
	Name:   "excel_create",
	Title:  "Create workbook",
	Effect: tool.Destroys,
	Description: `Create a new .xlsx workbook with the given initial sheets.

Refuses to overwrite an existing file unless overwrite=true. Follow with excel_write, excel_format, excel_table or excel_feature to populate it.`,
	Run: runCreate,
}

func runCreate(ctx context.Context, env *tool.Env, a *createArgs) (*tool.Result, error) {
	if err := env.Store.CreateWorkbook(ctx, a.Path, a.Sheets, a.Overwrite); err != nil {
		return nil, err
	}
	r := tool.New()
	r.Linef("Created `%s` with %d sheet(s): %s.", a.Path, len(a.Sheets), strings.Join(a.Sheets, ", "))
	return r, nil
}
