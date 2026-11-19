package analysis

// Role is what a sheet is for, judged from its contents and its place in the
// dependency graph.
type Role string

const (
	RoleInput   Role = "input/config"    // mostly constants that formulas read
	RoleCalc    Role = "calc engine"     // mostly formulas
	RoleData    Role = "raw data"        // a large block of constants
	RoleResults Role = "results/summary" // formulas over other sheets that nothing reads
	RoleChart   Role = "chart"           // a chart sheet, or charts over a few labels
	RoleNotes   Role = "notes"           // text only, read by nothing
	RoleEmpty   Role = "empty"
	RoleUnread  Role = "unreadable"
)

// RoleFacts is what the role classifier looks at.
type RoleFacts struct {
	IsChart    bool
	Charts     int // charts drawn on the sheet
	Formulas   int // formula cells read
	Constants  int // constant cells read
	TextOnly   bool
	Reads      int // other sheets this one reads
	ReadBy     int // other sheets that read this one; -1 when unknown
	Unreadable bool
}

// Thresholds of the role classifier, by count of non-empty cells read and the
// share of them that are formulas.
const (
	rawDataMinCells    = 5000
	rawDataMaxDensity  = 0.05
	inputMaxDensity    = 0.25
	resultsMaxCells    = 20000
	chartSheetMaxCells = 50
)

// ClassifyRole is the one place a sheet's role is decided.
func ClassifyRole(f RoleFacts) Role {
	cells := f.Formulas + f.Constants
	switch {
	case f.Unreadable:
		return RoleUnread
	case f.IsChart, f.Charts > 0 && f.Formulas == 0 && cells <= chartSheetMaxCells:
		return RoleChart
	case cells == 0:
		return RoleEmpty
	case f.TextOnly && f.ReadBy <= 0:
		return RoleNotes
	}
	density := float64(f.Formulas) / float64(cells)
	switch {
	case density < rawDataMaxDensity && cells >= rawDataMinCells:
		return RoleData
	case density < inputMaxDensity && (f.Reads == 0 || f.ReadBy > 0):
		return RoleInput
	case f.Reads > 0 && f.ReadBy == 0 && cells < resultsMaxCells:
		return RoleResults
	case density >= inputMaxDensity:
		return RoleCalc
	}
	return RoleInput
}
