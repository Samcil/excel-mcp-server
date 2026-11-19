package exceledit

import (
	"context"
	"fmt"
	"strings"

	"office-mcp/internal/excel"
	"office-mcp/internal/tool"
)

type sheetArgs struct {
	tool.Workbook
	SheetArg
	Op       string `json:"op" jsonschema:"add: new empty sheet called name; copy: sheet to a new sheet called name; rename: sheet to name; move: sheet to tab position; hide / unhide / delete: sheet,enum=add,enum=copy,enum=rename,enum=move,enum=hide,enum=unhide,enum=delete"`
	Name     string `json:"name,omitempty" jsonschema:"For add, copy and rename: the new sheet name (at most 31 characters, none of : \\ / ? * [ ])"`
	Before   string `json:"before,omitempty" jsonschema:"For add: put the new sheet before this one (default: last)"`
	Position int    `json:"position,omitempty" jsonschema:"For move: the 1-based tab position to move sheet to"`
}

func (a *sheetArgs) Normalize() error {
	if err := tool.First(a.ResolvePath(), requireArgs("sheet", need{"op", a.Op != "", "add, copy, rename, move, hide, unhide or delete"}),
		tool.OneOf("op", a.Op, "add", "copy", "rename", "move", "hide", "unhide", "delete")); err != nil {
		return err
	}
	sheet := need{"sheet", a.Sheet != "", "the sheet to " + a.Op}
	name := need{"name", a.Name != "", "the new sheet name"}
	before := need{"before", a.Before != "", ""}
	position := need{"position", a.Position != 0, "the 1-based tab position"}
	var err error
	switch a.Op {
	case "add":
		err = tool.First(requireArgs(a.Op, name), rejectArgs(a.Op, sheet, position))
	case "copy", "rename":
		err = tool.First(requireArgs(a.Op, sheet, name), rejectArgs(a.Op, before, position))
	case "move":
		err = tool.First(requireArgs(a.Op, sheet, position), rejectArgs(a.Op, name, before))
	default:
		err = tool.First(requireArgs(a.Op, sheet), rejectArgs(a.Op, name, before, position))
	}
	if err != nil {
		return err
	}
	if a.Name != "" {
		return checkSheetName(a.Name)
	}
	return nil
}

// checkSheetName applies Excel's sheet-name rules up front, so the caller
// gets the rule rather than a backend's generic failure.
func checkSheetName(name string) error {
	switch {
	case len([]rune(name)) > 31:
		return fmt.Errorf("sheet name %q is %d characters; Excel allows at most 31", name, len([]rune(name)))
	case strings.ContainsAny(name, `:\/?*[]`):
		return fmt.Errorf(`sheet name %q contains one of : \ / ? * [ ], which Excel does not allow`, name)
	case strings.HasPrefix(name, "'") || strings.HasSuffix(name, "'"):
		return fmt.Errorf("sheet name %q may not start or end with an apostrophe", name)
	case strings.EqualFold(name, "History"):
		return fmt.Errorf("Excel reserves the sheet name History")
	}
	return nil
}

var sheetSpec = tool.Spec[sheetArgs]{
	Name:   "excel_sheet",
	Title:  "Add, copy, rename, move, hide or delete a sheet",
	Effect: tool.Destroys,
	Description: `Change a workbook's sheets: op = add, copy, rename, move, hide, unhide or delete.

add creates an empty sheet called name (before another with before, else last). copy duplicates sheet's cells, formulas, formats, merges, validation and conditional formats as name, placed straight after it; without Excel (the workbook not open in Excel, .xlsx/.xlsm) charts, pictures, tables and page setup are not copied. rename gives sheet a new name, and updates formulas, defined names, charts, validation, conditional formats and hyperlinks that refer to it. move puts sheet at a 1-based tab position. hide and unhide change whether its tab shows. delete removes sheet and everything on it, which cannot be undone; formulas elsewhere that referred to it show #REF! in Excel.

The reply lists the sheets in their new order.`,
	Run: runSheet,
}

func runSheet(ctx context.Context, env *tool.Env, a *sheetArgs) (*tool.Result, error) {
	res := tool.New()
	err := editWorkbook(ctx, env, a.Path, res, func(wb excel.Workbook, ed excel.WorkbookEditor) error {
		done, err := applySheetOp(ctx, ed, a)
		if err != nil {
			return err
		}
		res.Linef("%s", done)
		return listSheets(ctx, wb, res)
	})
	return res, err
}

func applySheetOp(ctx context.Context, ed excel.WorkbookEditor, a *sheetArgs) (string, error) {
	switch a.Op {
	case "add":
		return fmt.Sprintf("Added sheet %q.", a.Name), ed.AddSheet(ctx, a.Name, a.Before)
	case "copy":
		return fmt.Sprintf("Copied sheet %q to %q.", a.Sheet, a.Name), ed.CopySheet(ctx, a.Sheet, a.Name)
	case "rename":
		return fmt.Sprintf("Renamed sheet %q to %q; formulas, defined names, chart series, data validation, conditional formats, hyperlinks and pivot sources that referred to it now use the new name (text inside formulas, as in INDIRECT(\"Old!A1\"), is left alone, as Excel leaves it).", a.Sheet, a.Name),
			ed.RenameSheet(ctx, a.Sheet, a.Name)
	case "move":
		return fmt.Sprintf("Moved sheet %q to position %d.", a.Sheet, a.Position), ed.MoveSheet(ctx, a.Sheet, a.Position)
	case "hide":
		return fmt.Sprintf("Hid sheet %q.", a.Sheet), ed.SetVisibility(ctx, a.Sheet, excel.Hidden)
	case "unhide":
		return fmt.Sprintf("Unhid sheet %q.", a.Sheet), ed.SetVisibility(ctx, a.Sheet, excel.Visible)
	case "delete":
		return fmt.Sprintf("Deleted sheet %q.", a.Sheet), ed.DeleteSheet(ctx, a.Sheet)
	}
	return "", fmt.Errorf("unknown op %q", a.Op)
}

func listSheets(ctx context.Context, wb excel.Workbook, res *tool.Result) error {
	sheets, err := wb.Sheets(ctx)
	if err != nil {
		return err
	}
	parts := make([]string, len(sheets))
	for i, s := range sheets {
		parts[i] = fmt.Sprintf("%d %s", s.Index, s.Name)
		if s.Visibility != excel.Visible {
			parts[i] += " (" + s.Visibility.String() + ")"
		}
	}
	res.Linef("Sheets: %s", strings.Join(parts, " · "))
	return nil
}
