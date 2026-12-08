package officetools

import (
	"context"
	"fmt"
	"path/filepath"
	"strings"

	"office-mcp/internal/dna"
	"office-mcp/internal/kit"
	"office-mcp/internal/lint"
	"office-mcp/internal/tool"
)

type brandArgs struct {
	Op      string   `json:"op" jsonschema:"audit: discover brand DNA from company files; kit: build a template kit from a brand.json; fill: fill a template from a JSON file; validate: check finished files,enum=audit,enum=kit,enum=fill,enum=validate"`
	Path    string   `json:"path" jsonschema:"audit: one source (file, folder or .zip); kit: the brand.json; fill: the template (.pptx/.potx, .docx/.dotx, .xlsx/.xltx); validate: the file to check"`
	Sources []string `json:"sources,omitempty" jsonschema:"audit or validate: further files, folders or .zip archives to read together with path"`
	Data    string   `json:"data,omitempty" jsonschema:"fill: path of the JSON file holding slides, blocks, cells, rows and tokens"`
	Out     string   `json:"out,omitempty" jsonschema:"audit and kit: output directory; fill: output file"`
	Name    string   `json:"name,omitempty" jsonschema:"audit: brand name, when discovery should not infer it"`
	Footer  string   `json:"footer,omitempty" jsonschema:"audit: default footer line for templates"`
}

var brandOps = []string{"audit", "kit", "fill", "validate"}

func (a *brandArgs) Normalize() error {
	if a.Op == "" {
		return fmt.Errorf("op is required (%s)", strings.Join(brandOps, ", "))
	}
	if err := tool.OneOf("op", a.Op, brandOps...); err != nil {
		return err
	}
	if a.Path == "" {
		return fmt.Errorf("path is required")
	}
	switch a.Op {
	case "audit", "kit":
		if a.Out == "" {
			return fmt.Errorf("out is required: the directory to write to")
		}
	case "fill":
		if a.Data == "" || a.Out == "" {
			return fmt.Errorf("fill needs data (a JSON file) and out (the file to write)")
		}
	}
	return nil
}

var brandSpec = tool.Spec[brandArgs]{
	Name:   "office_brand",
	Title:  "Audit company files for brand DNA, build a template kit, fill templates by slot, validate the result",
	Effect: tool.Destroys,
	Description: `Deep company-template discovery and creation.

op=audit reads any mix of .pptx/.potx, .docx/.dotx, .xlsx/.xltx, .css/.html/.js files, folders or .zip archives and writes brand.json (the spec), audit.json (all evidence) and BRAND_AUDIT.md to out. It resolves slide masters and layouts into named slots with geometry and inherited type, infers each layout's role and the layout grid, resolves Word styles through their basedOn chains, profiles tables, headers and footers, reads workbook conventions, extracts logos (or redraws a CSS monogram), resolves the brand's font stack to faces installed here, measures tone of voice, and gives every token evidence, a confidence and diagnostics.
op=kit builds a matched template kit from a brand.json into out: a deck (.potx and .pptx: one master, eleven named layouts on a 12-column grid), a document (.dotx and .docx: full paragraph, character and table style sheet) and a workbook (.xltx and .xlsx: named cell styles), plus the logo and a guide.
op=fill fills a template from a JSON file: slides by layout and slot name, document blocks by style name, workbook cells and rows, and {{tokens}} everywhere. It works on any template, not only kits built here, because slots are discovered from the file.
op=validate checks finished files: package integrity (content types, relationships, references), then geometry, text fit measured with the real fonts, overlaps and missing glyphs on slides, style and list references in documents, and style, string and name references and error values in workbooks.`,
	Run: runBrand,
}

func runBrand(ctx context.Context, env *tool.Env, a *brandArgs) (*tool.Result, error) {
	r := tool.New()
	inputs := append([]string{a.Path}, a.Sources...)
	switch a.Op {
	case "audit":
		au, err := dna.Discover(inputs, dna.Options{Name: a.Name, Footer: a.Footer, ExportDir: a.Out})
		if err != nil {
			return nil, err
		}
		spec, audit, md, err := au.Write(a.Out)
		if err != nil {
			return nil, err
		}
		r.Heading(2, "%s: brand DNA (confidence %.0f%%)", au.Spec.Name, au.Spec.Confidence*100)
		var rows [][]string
		for _, c := range au.Spec.Colors {
			ev := ""
			if len(c.Evidence) > 0 {
				ev = c.Evidence[0]
			}
			rows = append(rows, []string{c.Role, c.Hex, fmt.Sprintf("%.0f%%", c.Confidence*100), ev})
		}
		r.Table([]string{"Role", "Hex", "Confidence", "Evidence"}, rows)
		rows = nil
		for _, f := range au.Spec.Type {
			rows = append(rows, []string{f.Role, f.Brand, f.Office, f.Why})
		}
		r.Table([]string{"Role", "Brand face", "Office face", "Resolution"}, rows)
		for _, d := range au.Diagnostics {
			r.Bullet("%s `%s`: %s", d.Level, d.Code, d.Message)
		}
		r.Linef("Wrote %s, %s and %s. Next: office_brand op=kit path=%s.", spec, audit, md, spec)
	case "kit":
		spec, err := dna.LoadSpec(a.Path)
		if err != nil {
			return nil, err
		}
		res, err := kit.Build(spec, a.Out)
		if err != nil {
			return nil, err
		}
		r.Heading(2, "%s template kit", spec.Name)
		for _, f := range res.Files {
			r.Bullet("%s", f)
		}
		r.Linef("Read %s for the slot, style and cell-style names, then fill with office_brand op=fill.", res.Guide)
	case "fill":
		rep, err := kit.FillFile(a.Path, a.Out, a.Data)
		if err != nil {
			return nil, err
		}
		r.Linef("%s", rep.String())
		r.Linef("Next: office_brand op=validate path=%s.", a.Out)
	case "validate":
		var rows [][]string
		for _, f := range inputs {
			rep, err := lint.File(f)
			if err != nil {
				return nil, err
			}
			status := "PASS"
			if rep.Errors > 0 {
				status = "FAIL"
			}
			rows = append(rows, []string{filepath.Base(f), status, fmt.Sprint(rep.Parts), fmt.Sprint(rep.Errors), fmt.Sprint(rep.Warnings)})
			for _, is := range rep.Issues {
				r.Bullet("%s: %s `%s`: %s", filepath.Base(f), is.Level, is.Code, is.Message)
			}
		}
		r.Table([]string{"File", "Result", "Parts", "Errors", "Warnings"}, rows)
	}
	return r, nil
}
