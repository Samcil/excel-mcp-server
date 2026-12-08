package main

import (
	"encoding/json"
	"flag"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"office-mcp/internal/dna"
	"office-mcp/internal/kit"
	"office-mcp/internal/lint"
)

// runCLI handles the one-shot subcommands that sit beside the MCP server:
//
//	office-mcp audit    <sources...> -out <dir> [-name N] [-footer F]
//	office-mcp kit      -brand <brand.json> -out <dir>
//	office-mcp fill     -template <file> -data <json> -out <file>
//	office-mcp validate <files...> [-json]
//
// It reports whether args named a subcommand.
func runCLI(args []string) (handled bool, err error) {
	if len(args) == 0 {
		return false, nil
	}
	// Flags may follow positional arguments: split them apart first.
	split := func(rest []string, withValue map[string]bool) (flags, pos []string) {
		for i := 0; i < len(rest); i++ {
			a := rest[i]
			if strings.HasPrefix(a, "-") {
				flags = append(flags, a)
				if withValue[strings.TrimLeft(a, "-")] && i+1 < len(rest) {
					i++
					flags = append(flags, rest[i])
				}
				continue
			}
			pos = append(pos, a)
		}
		return
	}
	switch args[0] {
	case "audit":
		fs := flag.NewFlagSet("audit", flag.ContinueOnError)
		out := fs.String("out", "brand-audit", "output directory for brand.json, audit.json, BRAND_AUDIT.md and extracted logos")
		name := fs.String("name", "", "brand name (overrides discovery)")
		footer := fs.String("footer", "", "default footer line")
		flags, pos := split(args[1:], map[string]bool{"out": true, "name": true, "footer": true})
		if err := fs.Parse(flags); err != nil {
			return true, err
		}
		if len(pos) == 0 {
			return true, fmt.Errorf("audit needs at least one source file, folder or .zip")
		}
		a, err := dna.Discover(pos, dna.Options{Name: *name, Footer: *footer, ExportDir: *out})
		if err != nil {
			return true, err
		}
		spec, audit, md, err := a.Write(*out)
		if err != nil {
			return true, err
		}
		fmt.Printf("brand:       %s (confidence %.0f%%)\n", a.Spec.Name, a.Spec.Confidence*100)
		fmt.Printf("sources:     %d\n", len(a.Sources))
		fmt.Printf("diagnostics: %d\n", len(a.Diagnostics))
		fmt.Printf("wrote:       %s\n             %s\n             %s\n", spec, audit, md)
		return true, nil

	case "kit":
		fs := flag.NewFlagSet("kit", flag.ContinueOnError)
		brandPath := fs.String("brand", "", "brand.json from `office-mcp audit`")
		out := fs.String("out", "kit", "output directory")
		if err := fs.Parse(args[1:]); err != nil {
			return true, err
		}
		if *brandPath == "" {
			return true, fmt.Errorf("kit needs -brand <brand.json>")
		}
		spec, err := dna.LoadSpec(*brandPath)
		if err != nil {
			return true, err
		}
		res, err := kit.Build(spec, *out)
		if err != nil {
			return true, err
		}
		for _, f := range res.Files {
			fmt.Println("wrote:", f)
		}
		return true, nil

	case "fill":
		fs := flag.NewFlagSet("fill", flag.ContinueOnError)
		tpl := fs.String("template", "", "template file (.pptx/.potx, .docx/.dotx, .xlsx/.xltx)")
		data := fs.String("data", "", "JSON file: slides/blocks/cells to fill")
		out := fs.String("out", "", "output file")
		if err := fs.Parse(args[1:]); err != nil {
			return true, err
		}
		if *tpl == "" || *data == "" || *out == "" {
			return true, fmt.Errorf("fill needs -template, -data and -out")
		}
		rep, err := kit.FillFile(*tpl, *out, *data)
		if err != nil {
			return true, err
		}
		fmt.Println(rep)
		return true, nil

	case "validate":
		fs := flag.NewFlagSet("validate", flag.ContinueOnError)
		asJSON := fs.Bool("json", false, "print the reports as JSON")
		flags, pos := split(args[1:], nil)
		if err := fs.Parse(flags); err != nil {
			return true, err
		}
		if len(pos) == 0 {
			return true, fmt.Errorf("validate needs at least one file")
		}
		failed := 0
		var reports []*lint.Report
		for _, f := range pos {
			rep, err := lint.File(f)
			if err != nil {
				return true, err
			}
			reports = append(reports, rep)
			if rep.Errors > 0 {
				failed++
			}
			if !*asJSON {
				fmt.Printf("%s  %s  parts %d  errors %d  warnings %d\n", status(rep.Errors), filepath.Base(f), rep.Parts, rep.Errors, rep.Warnings)
				for _, is := range rep.Issues {
					fmt.Printf("    %-5s %-28s %s\n", is.Level, is.Code, is.Message)
				}
			}
		}
		if *asJSON {
			enc := json.NewEncoder(os.Stdout)
			enc.SetIndent("", "  ")
			_ = enc.Encode(reports)
		}
		if failed > 0 {
			return true, fmt.Errorf("%d file(s) failed validation", failed)
		}
		return true, nil
	}
	return false, nil
}

func status(errors int) string {
	if errors == 0 {
		return "PASS"
	}
	return "FAIL"
}
