# CLAUDE.md

office-mcp: an MCP server (Go, stdio) for understanding, reading, changing and
porting Excel workbooks and PowerPoint decks. Design and rationale:
`docs/design/v2.md`.

## Commands

```bash
go run ./scripts/build                  # bin/office-mcp.exe, version from git describe, keeps the previous build
go test ./...                           # everything; COM tests skip when Excel/PowerPoint are absent
go test ./internal/server -run Contract # the contract every tool must meet
GOOS=linux go build ./cmd/office-mcp    # must stay green: the pure-Go path is cross-platform
OFFICE_MCP_REAL_XLSM='C:\path\to\a\large\model.xlsm' go test ./internal/ooxml -run Real -v
```

The env-gated real-workbook tests compare every cell of a 25 MB model against
excelize; run them after touching `internal/ooxml`.

## Architecture

```
cmd/office-mcp          main: store + automation wiring, stdio, shutdown
internal/server         registers tools; timing + panic middleware
internal/tool           Spec[A], strict arg decoding, Result builder, shared args
internal/tools/*        one file per tool: exceltools (read-only), exceledit, ppttools
internal/store          the only place files are opened, cached, edited, saved
internal/excel          domain: Rect, Grid, capability interfaces, value formatting
internal/excel/xlsx     pure-Go backend (.xlsx/.xlsm)
internal/excel/excelcom Excel COM backend (Windows): .xlsb, live sessions, recalc, pictures
internal/ooxml          reads the zip package once: streaming cells, shared formulas, charts, VBA
internal/sta            COM single-threaded-apartment worker
internal/analysis       formula families, dependency graph, roles, porting model
internal/render         layout and appearance pictures of a sheet
internal/pptx           pure-Go deck reader; pptcom renders through PowerPoint
internal/paths          absolute paths and synced SharePoint/OneDrive URLs
```

## Rules that keep it correct

- **Open files only through `store`** (`ReadWorkbook`, `EditWorkbook`). It owns
  caching, locking, saving and invalidation; a tool that opens a file itself
  reintroduces stale caches and lost updates.
- **Capabilities, not fat interfaces.** `excel.Workbook`/`Sheet` are the read
  core; editing, features, pictures etc. are separate interfaces found by type
  assertion. Unsupported means `excel.ErrUnsupported`, never an empty result.
- **Values are stored values.** Numbers via `excel.FormatNumber`, dates as ISO,
  booleans `TRUE`/`FALSE`. Every backend must produce identical text for the
  same file; the excelcom tests assert this against xlsx.
- **Bulk only.** One pass per sheet in `ooxml`; one `Range.Value2`/`Formula`
  call per block in COM. Never a backend call per cell in a loop.
- **Shared formulas.** excelize deletes every child formula when a shared
  group's master is overwritten, and shifts a group as a block on row/column
  inserts and deletes, which is wrong when its cells or references straddle
  the edit line. `xlsx.Sheet.prepareEdit` (cell edits) and `prepareShift`
  (structural edits, every sheet) unshare the groups at risk first; any new
  editing path must go through one of them. (`sheet_test.go` demonstrates
  the hazard; `structural_test.go` checks shifts against plain formulas.)
- **The user's open Excel is never saved.** `store.EditWorkbook` attaches
  only on an exact match (`store.Exact`) and returns `Edit{Attached}`; edit
  tools go through `exceledit.edit`, which tells the user the change is
  unsaved. A new edit tool must too.
- **Tools:** one `tool.Spec` per file, arguments in one struct with
  `json`+`jsonschema` tags (every field described), `Normalize()` validates,
  errors are returned, never formatted by hand. Name arguments as the other
  tools do: `path, sheet, range, query, regex, show, source, format, out`.

## Gotchas

- Write Go files with the editor, not shell heredocs: Git Bash collapses `\\`
  and mangles quotes inside quoted heredocs.
- COM objects belong to the thread that created them: every Excel/PowerPoint
  call goes through an `sta.Worker`.
