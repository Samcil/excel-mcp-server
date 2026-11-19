package excel

import (
	"cmp"
	"context"
	"fmt"
	"strings"
)

// ResolveTarget works out which sheet and cells a caller means. rng may be
// an A1 range on sheet, a sheet-qualified range (Data!A1:C9) or a defined
// name; an empty rng means the whole of sheet and returns a zero Rect.
func ResolveTarget(ctx context.Context, wb Workbook, sheet, rng string) (string, Rect, error) {
	rng = strings.TrimSpace(rng)
	if rng == "" {
		if sheet == "" {
			return "", Rect{}, fmt.Errorf("give a sheet, a range such as Data!A1:C9, or a defined name")
		}
		return sheet, Rect{}, nil
	}
	if strings.Contains(rng, "!") {
		return ParseSheetRef(rng)
	}
	if r, err := ParseRect(rng); err == nil {
		if sheet == "" {
			return "", Rect{}, fmt.Errorf("range %s needs a sheet", rng)
		}
		return sheet, r, nil
	}
	names, err := wb.Names(ctx)
	if err != nil {
		return "", Rect{}, err
	}
	// As in Excel: the name local to sheet, else the workbook-scope name.
	// Another sheet's local name is never meant.
	var local, global *DefinedName
	var elsewhere []string
	for i, n := range names {
		switch {
		case !strings.EqualFold(n.Name, rng):
		case n.Scope == "":
			global = &names[i]
		case sheet != "" && strings.EqualFold(n.Scope, sheet):
			local = &names[i]
		default:
			elsewhere = append(elsewhere, n.Scope)
		}
	}
	match := cmp.Or(local, global)
	if match == nil && len(elsewhere) > 0 {
		return "", Rect{}, fmt.Errorf("defined name %s is local to sheet %s; pass sheet=%s to use it",
			rng, strings.Join(elsewhere, ", sheet "), QuoteSheet(elsewhere[0]))
	}
	if match == nil {
		return "", Rect{}, fmt.Errorf("%q is neither an A1 range nor a defined name in this workbook", rng)
	}
	s, r, err := ParseSheetRef(match.RefersTo)
	if err != nil {
		return "", Rect{}, fmt.Errorf("defined name %s: %w", match.Name, err)
	}
	return s, r, nil
}
