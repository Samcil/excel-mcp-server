package pptx

import (
	"archive/zip"
	"bytes"
	"context"
	"fmt"
	"io"
	"path"
	"strings"
)

// Relationship types the reader follows.
const (
	relOfficeDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
	relCoreProps      = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
	relExtendedProps  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
	relSlide          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
	relSlideLayout    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
	relSlideMaster    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
	relNotesSlide     = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
	relComments       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
	relCommentAuthors = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors"
	relModernComments = "http://schemas.microsoft.com/office/2018/10/relationships/comments"
	relModernAuthors  = "http://schemas.microsoft.com/office/2018/10/relationships/authors"
	relDiagramData    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData"
)

// opc is an opened Open Packaging Conventions zip.
type opc struct {
	files map[string]*zip.File
	rels  map[string]map[string]rel // source part -> id -> rel
}

type rel struct {
	Type     string
	Target   string // resolved part name, or the raw target when External
	External bool
}

func openOPC(data []byte) (*opc, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	files := make(map[string]*zip.File, len(zr.File))
	for _, f := range zr.File {
		files[strings.TrimPrefix(strings.ReplaceAll(f.Name, "\\", "/"), "/")] = f
	}
	return &opc{files: files, rels: map[string]map[string]rel{}}, nil
}

func (p *opc) has(part string) bool { return p.files[part] != nil }

func (p *opc) read(part string) ([]byte, error) {
	f := p.files[part]
	if f == nil {
		return nil, fmt.Errorf("part %s is missing from the package", part)
	}
	rc, err := f.Open()
	if err != nil {
		return nil, fmt.Errorf("part %s: %w", part, err)
	}
	defer rc.Close()
	return io.ReadAll(rc)
}

func (p *opc) xml(part string) (*node, error) {
	data, err := p.read(part)
	if err != nil {
		return nil, err
	}
	n, err := parseXML(data)
	if err != nil {
		return nil, fmt.Errorf("part %s: %w", part, err)
	}
	return n, nil
}

// relsOf returns the relationships of a part ("" for the package itself).
// A part without a .rels file has none.
func (p *opc) relsOf(part string) (map[string]rel, error) {
	if r, ok := p.rels[part]; ok {
		return r, nil
	}
	dir, base := path.Split(part)
	relsPart := dir + "_rels/" + base + ".rels"
	out := map[string]rel{}
	if p.has(relsPart) {
		doc, err := p.xml(relsPart)
		if err != nil {
			return nil, err
		}
		for _, r := range doc.children("Relationship") {
			t := rel{Type: r.attr("Type"), Target: r.attr("Target"), External: r.attr("TargetMode") == "External"}
			if !t.External {
				t.Target = resolvePart(dir, t.Target)
			}
			out[r.attr("Id")] = t
		}
	}
	p.rels[part] = out
	return out, nil
}

// relOfType returns the first relationship of a part with the given type.
func (p *opc) relOfType(part, typ string) (rel, bool) {
	rels, err := p.relsOf(part)
	if err != nil {
		return rel{}, false
	}
	for _, r := range rels {
		if r.Type == typ {
			return r, true
		}
	}
	return rel{}, false
}

func resolvePart(dir, target string) string {
	if strings.HasPrefix(target, "/") {
		return strings.TrimPrefix(path.Clean(target), "/")
	}
	return strings.TrimPrefix(path.Clean("/"+dir+target), "/")
}

// zipPictures serves picture bytes from the package.
type zipPictures struct{ pkg *opc }

func (z zipPictures) Picture(_ context.Context, _ int, p *Picture) ([]byte, string, error) {
	if p == nil || p.Part == "" {
		return nil, "", ErrNoPicture
	}
	data, err := z.pkg.read(p.Part)
	if err != nil {
		return nil, "", err
	}
	return data, MIMEType(p.Format), nil
}

// MIMEType maps an image format to its MIME type.
func MIMEType(format string) string {
	switch strings.ToLower(format) {
	case "png":
		return "image/png"
	case "jpg", "jpeg", "jpe", "jfif":
		return "image/jpeg"
	case "gif":
		return "image/gif"
	case "webp":
		return "image/webp"
	case "bmp":
		return "image/bmp"
	case "tif", "tiff":
		return "image/tiff"
	case "svg":
		return "image/svg+xml"
	case "emf":
		return "image/x-emf"
	case "wmf":
		return "image/x-wmf"
	}
	return "application/octet-stream"
}

func formatOf(part string) string {
	ext := strings.ToLower(strings.TrimPrefix(path.Ext(part), "."))
	if ext == "jpg" {
		return "jpeg"
	}
	return ext
}
