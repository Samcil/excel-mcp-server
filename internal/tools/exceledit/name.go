package exceledit

import (
	"context"
	"fmt"
	"slices"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

type nameArgs struct {
	tool.Workbook
	Op       string `json:"op" jsonschema:"set: create a defined name or (with replace) repoint one; delete: remove it,enum=set,enum=delete"`
	Name     string `json:"name" jsonschema:"The defined name, e.g. riskFreeRate"`
	RefersTo string `json:"refersTo,omitempty" jsonschema:"For set: what the name stands for: a sheet-qualified range (Data!$B$2:$B$40), a formula or a constant"`
	Scope    string `json:"scope,omitempty" jsonschema:"Sheet the name is local to; empty means the whole workbook"`
	Comment  string `json:"comment,omitempty" jsonschema:"For set: a description shown in Excel's Name Manager"`
	Replace  bool   `json:"replace,omitempty" jsonschema:"For set: repoint the name if it already exists (default: refuse, so a name formulas rely on is never rebound by accident)"`
}

func (a *nameArgs) Normalize() error {
	if err := tool.First(a.ResolvePath(),
		requireArgs("name", need{"op", a.Op != "", "set or delete"}),
		tool.OneOf("op", a.Op, "set", "delete")); err != nil {
		return err
	}
	a.RefersTo = strings.TrimPrefix(strings.TrimSpace(a.RefersTo), "=")
	name := need{"name", a.Name != "", "the defined name"}
	if a.Op == "set" {
		return requireArgs(a.Op, name, need{"refersTo", a.RefersTo != "", "the range, formula or constant it stands for"})
	}
	return tool.First(requireArgs(a.Op, name),
		rejectArgs(a.Op, need{"refersTo", a.RefersTo != "", ""}, need{"comment", a.Comment != "", ""}, need{"replace", a.Replace, ""}))
}

var nameSpec = tool.Spec[nameArgs]{
	Name:   "excel_name",
	Title:  "Set or delete a defined name",
	Effect: tool.Destroys,
	Description: `Create, repoint or delete a defined name (named range or named formula). List existing names with excel_inspect.

op=set creates name pointing at refersTo, workbook-wide or local to the sheet given as scope. If the name exists, set fails unless replace=true, because formulas that use it would silently change meaning. op=delete removes the name; formulas that still use it show #NAME? in Excel.

refersTo is usually a sheet-qualified absolute range such as Calibration!$D$5 or 'Rates 2025'!$B$2:$B$40; its sheet is checked to exist.`,
	Run: runName,
}

func runName(ctx context.Context, env *tool.Env, a *nameArgs) (*tool.Result, error) {
	res := tool.New()
	err := editWorkbook(ctx, env, a.Path, res, func(wb excel.Workbook, ed excel.WorkbookEditor) error {
		if a.Scope != "" {
			if _, err := wb.Sheet(ctx, a.Scope); err != nil {
				return fmt.Errorf("scope: %w", err)
			}
		}
		if a.Op == "delete" {
			if err := ed.DeleteName(ctx, a.Name, a.Scope); err != nil {
				return err
			}
			res.Linef("Deleted defined name %s (%s).", a.Name, scopeText(a.Scope))
			return nil
		}
		if sheet, _, err := excel.ParseSheetRef(a.RefersTo); err == nil {
			if _, err := wb.Sheet(ctx, sheet); err != nil {
				return fmt.Errorf("refersTo %s: %w", a.RefersTo, err)
			}
		}
		existed := slices.ContainsFunc(mustNames(ctx, wb), func(n excel.DefinedName) bool {
			return strings.EqualFold(n.Name, a.Name) && n.Scope == a.Scope
		})
		if err := ed.SetName(ctx, excel.DefinedName{Name: a.Name, RefersTo: a.RefersTo, Scope: a.Scope, Comment: a.Comment}, a.Replace); err != nil {
			return err
		}
		verb := "Created"
		if existed {
			verb = "Repointed"
		}
		res.Linef("%s defined name %s (%s) → %s.", verb, a.Name, scopeText(a.Scope), a.RefersTo)
		return nil
	})
	return res, err
}

func mustNames(ctx context.Context, wb excel.Workbook) []excel.DefinedName {
	names, _ := wb.Names(ctx)
	return names
}

func scopeText(scope string) string {
	if scope == "" {
		return "workbook scope"
	}
	return "local to sheet " + scope
}
