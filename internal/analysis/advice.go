package analysis

import (
	"slices"
	"strings"
)

// Advisories are short warnings about a formula pattern that change how its
// cells should be read or ported.
func Advisories(p *Pattern) []string {
	var out []string
	has := func(fn string) bool { return slices.Contains(p.Functions, fn) }
	if p.RefError {
		out = append(out, "#REF! in the formula: a reference whose cells were deleted. Locate them with excel_find what=errors before trusting any value downstream.")
	}
	if has("OFFSET") && has("COLUMN") {
		out = append(out, "COLUMN() with OFFSET: the column position encodes an index (often a horizon in years). Decode it as COLUMN() minus the constant in the formula; read one cell with excel_read to confirm.")
	}
	if p.Volatile {
		names := make([]string, 0, 2)
		for _, fn := range p.Functions {
			if volatileFunctions[fn] {
				names = append(names, fn)
			}
		}
		out = append(out, strings.Join(names, ", ")+" is volatile: every such cell recalculates on any change. Read saved values (source=saved) rather than recalculating.")
	}
	if len(p.UDFs) > 0 {
		out = append(out, "Calls functions Excel does not provide ("+udfNames(p.UDFs)+"): without the add-in the cells show #NAME?. Read their saved results with source=saved and re-implement them when porting.")
	}
	return out
}

func udfNames(us []UDF) string {
	names := make([]string, len(us))
	for i, u := range us {
		names[i] = u.Name
	}
	return strings.Join(names, ", ")
}
