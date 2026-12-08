package docxtools

import (
	"context"
	"fmt"
	"path/filepath"

	"office-mcp/internal/docx"
	"office-mcp/internal/tool"
)

type inspectArgs struct {
	tool.Document
	tool.Format
}

func (a *inspectArgs) Normalize() error {
	return tool.First(a.ResolvePath(), a.Format.Check())
}

var inspectSpec = tool.Spec[inspectArgs]{
	Name:   "docx_inspect",
	Title:  "Map a Word document",
	Effect: tool.Reads,
	Description: `Map a Word (.docx) document before reading it: document properties, heading outline with 1-based block indices, paragraph/table/image/comment/tracked-change counts, and headers/footers presence.

Works in pure Go on any OS with no Word installation required. Follow with docx_read (optionally filtered by section or block range) or docx_find.`,
	Run: runInspect,
}

type inspectReport struct {
	File           string          `json:"file"`
	Properties     docx.Properties `json:"properties"`
	Paragraphs     int             `json:"paragraphs"`
	Tables         int             `json:"tables"`
	Images         int             `json:"images"`
	Comments       int             `json:"comments"`
	TrackedChanges int             `json:"trackedChanges"`
	Headers        int             `json:"headers"`
	Footers        int             `json:"footers"`
	TotalBlocks    int             `json:"totalBlocks"`
	Outline        []docx.Heading  `json:"outline"`
}

func runInspect(ctx context.Context, env *tool.Env, a *inspectArgs) (*tool.Result, error) {
	var rep *inspectReport
	err := env.Store.ReadDocument(ctx, a.Path, func(doc *docx.Doc) error {
		rep = &inspectReport{
			File:           filepath.Base(doc.Path),
			Properties:     doc.Properties,
			Paragraphs:     doc.ParagraphCount,
			Tables:         doc.TableCount,
			Images:         doc.ImageCount,
			Comments:       len(doc.Comments),
			TrackedChanges: len(doc.TrackedChanges),
			Headers:        len(doc.Headers),
			Footers:        len(doc.Footers),
			TotalBlocks:    len(doc.Blocks),
			Outline:        doc.Outline(),
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	if a.JSON() {
		return tool.JSON(rep), nil
	}
	r := tool.New()
	r.Heading(2, "%s", rep.File)
	r.Linef("%d blocks (%d paragraphs, %d tables) · %d images · %d comments · %d tracked changes · %d headers / %d footers",
		rep.TotalBlocks, rep.Paragraphs, rep.Tables, rep.Images, rep.Comments, rep.TrackedChanges, rep.Headers, rep.Footers)
	if rep.Properties.Title != "" || rep.Properties.Creator != "" || rep.Properties.Modified != "" {
		r.Heading(3, "Properties")
		if rep.Properties.Title != "" {
			r.Bullet("Title: %s", rep.Properties.Title)
		}
		if rep.Properties.Creator != "" {
			r.Bullet("Author: %s", rep.Properties.Creator)
		}
		if rep.Properties.LastModifiedBy != "" {
			r.Bullet("Last modified by: %s", rep.Properties.LastModifiedBy)
		}
		if rep.Properties.Modified != "" {
			r.Bullet("Modified: %s", rep.Properties.Modified)
		}
	}
	if len(rep.Outline) > 0 {
		r.Heading(3, "Outline")
		rows := make([][]string, len(rep.Outline))
		for i, h := range rep.Outline {
			rows[i] = []string{fmt.Sprint(h.Block), fmt.Sprintf("H%d", h.Level), h.Text}
		}
		r.Table([]string{"Block", "Level", "Heading"}, rows)
	} else {
		r.Note("No styled headings found. Use docx_read to read the body blocks.")
	}
	r.Note("Next: docx_read with path=%q (optionally section or start/limit) to read content.", a.Path)
	return r, nil
}
