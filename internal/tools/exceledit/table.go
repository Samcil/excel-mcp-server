package exceledit

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

type tableArgs struct {
	tool.Workbook
	SheetArg
	RangeArg
	Op   string `json:"op" jsonschema:"create: make range (header row first) a table; delete: remove the table definition and keep its cells; resize: move the table's last row to range's,enum=create,enum=delete,enum=resize"`
	Name string `json:"name,omitempty" jsonschema:"Table name (letters, digits, underscores; no spaces). Optional for create"`
}

func (a *tableArgs) Normalize() error {
	if err := tool.First(a.ResolvePath(),
		requireArgs("table", need{"op", a.Op != "", "create, delete or resize"}),
		tool.OneOf("op", a.Op, "create", "delete", "resize")); err != nil {
		return err
	}
	rng := need{"range", a.Range != "", "the cells the table covers, header row first"}
	name := need{"name", a.Name != "", "the table's name"}
	switch a.Op {
	case "create":
		return requireArgs(a.Op, rng)
	case "resize":
		return requireArgs(a.Op, name, rng)
	}
	return tool.First(requireArgs(a.Op, name), rejectArgs(a.Op, need{"range", a.Range != "", ""}))
}

var tableSpec = tool.Spec[tableArgs]{
	Name:   "excel_table",
	Title:  "Create, resize or delete a table",
	Effect: tool.Destroys,
	Description: `Manage Excel tables (ListObjects).

op=create turns range into a table; its first row becomes the column headers. op=delete removes the table definition but keeps the cells and their values. op=resize sets the table to range, which must keep the same header row and columns (only the last row moves; to add rows with data use excel_write op=append table=...).`,
	Run: runTable,
}

func runTable(ctx context.Context, env *tool.Env, a *tableArgs) (*tool.Result, error) {
	res := tool.New()
	err := edit(ctx, env, a.Path, res, func(wb excel.Workbook) error {
		switch a.Op {
		case "create":
			t, err := resolve(ctx, wb, a.Sheet, a.Range)
			if err != nil {
				return err
			}
			if t.rect.Rows() < 2 {
				return fmt.Errorf("range %s needs a header row and at least one data row", t.rect)
			}
			if err := t.editor.AddTable(ctx, t.rect, a.Name); err != nil {
				return err
			}
			res.Linef("Created table %s on %s.", tableLabel(a.Name), t.ref(t.rect))
			return nil
		}
		sheetName, tbl, tr, err := findTable(ctx, wb, a.Name)
		if err != nil {
			return err
		}
		if a.Sheet != "" && !strings.EqualFold(a.Sheet, sheetName) {
			return fmt.Errorf("table %s is on sheet %q, not %q", tbl.Name, sheetName, a.Sheet)
		}
		if a.Op == "delete" {
			t, err := resolve(ctx, wb, sheetName, "")
			if err != nil {
				return err
			}
			if err := t.editor.DeleteTable(ctx, tbl.Name); err != nil {
				return err
			}
			res.Linef("Deleted table %s; its cells %s are kept as plain cells.", tbl.Name, t.ref(tr))
			return nil
		}
		t, err := resolve(ctx, wb, cmpOr(a.Sheet, sheetName), a.Range)
		if err != nil {
			return err
		}
		resizer, ok := t.sheet.(excel.TableResizer)
		if !ok {
			return fmt.Errorf("the %s backend cannot resize tables: %w", wb.Backend(), excel.ErrUnsupported)
		}
		if err := resizer.ResizeTable(ctx, tbl.Name, t.rect); err != nil {
			return err
		}
		res.Linef("Resized table %s from %s to %s.", tbl.Name, tr, t.ref(t.rect))
		return nil
	})
	return res, err
}

func tableLabel(name string) string {
	if name == "" {
		return "(named automatically)"
	}
	return name
}
