package tool

import (
	"encoding/base64"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/mark3labs/mcp-go/mcp"
)

// Result is a tool's successful output: Markdown text, optionally images,
// optionally structured data. Build it with the methods below so every tool
// formats the same way.
type Result struct {
	text   strings.Builder
	images []image
	data   any
}

type image struct {
	data    []byte
	mime    string
	caption string
}

// New returns an empty Result.
func New() *Result { return &Result{} }

// Text returns a Result holding plain Markdown.
func Text(format string, a ...any) *Result {
	r := New()
	r.Linef(format, a...)
	return r
}

// JSON returns a Result whose content is v, both as structured content and as
// indented JSON text for clients that only read text.
func JSON(v any) *Result {
	r := New()
	r.data = v
	return r
}

// Heading writes a Markdown heading of the given level.
func (r *Result) Heading(level int, format string, a ...any) *Result {
	r.blank()
	r.text.WriteString(strings.Repeat("#", level) + " " + fmt.Sprintf(format, a...) + "\n\n")
	return r
}

// Linef writes one line.
func (r *Result) Linef(format string, a ...any) *Result {
	fmt.Fprintf(&r.text, format, a...)
	r.text.WriteByte('\n')
	return r
}

// Bullet writes one list item.
func (r *Result) Bullet(format string, a ...any) *Result {
	r.text.WriteString("- ")
	return r.Linef(format, a...)
}

// Note writes a blockquote, for warnings and next steps.
func (r *Result) Note(format string, a ...any) *Result {
	r.blank()
	for _, line := range strings.Split(fmt.Sprintf(format, a...), "\n") {
		r.text.WriteString("> " + line + "\n")
	}
	return r
}

// Table writes a Markdown table. Cell text is escaped so a "|" or newline in
// a value cannot break the layout.
func (r *Result) Table(header []string, rows [][]string) *Result {
	r.blank()
	r.text.WriteString("| " + strings.Join(escapeAll(header), " | ") + " |\n|")
	for range header {
		r.text.WriteString("---|")
	}
	r.text.WriteByte('\n')
	for _, row := range rows {
		r.text.WriteString("| " + strings.Join(escapeAll(row), " | ") + " |\n")
	}
	return r
}

// Block writes a fenced block; lang may be "" (e.g. "tsv", "vba").
func (r *Result) Block(lang, body string) *Result {
	r.blank()
	fence := "```"
	for strings.Contains(body, fence) {
		fence += "`"
	}
	r.text.WriteString(fence + lang + "\n" + strings.TrimRight(body, "\n") + "\n" + fence + "\n")
	return r
}

// Image attaches a PNG with a caption.
func (r *Result) Image(png []byte, caption string) *Result {
	return r.ImageOf(png, "image/png", caption)
}

// ImageOf attaches an image of another web type (image/jpeg, image/gif,
// image/webp) with a caption.
func (r *Result) ImageOf(data []byte, mime, caption string) *Result {
	r.images = append(r.images, image{data, mime, caption})
	return r
}

func (r *Result) blank() {
	if n := r.text.Len(); n > 0 && !strings.HasSuffix(r.text.String(), "\n\n") {
		r.text.WriteByte('\n')
	}
}

func escapeAll(cells []string) []string {
	out := make([]string, len(cells))
	for i, c := range cells {
		c = strings.ReplaceAll(c, "|", `\|`)
		c = strings.ReplaceAll(c, "\r\n", " ")
		out[i] = strings.ReplaceAll(c, "\n", " ")
	}
	return out
}

// String is the Markdown text, for tests.
func (r *Result) String() string { return r.text.String() }

// Data is the structured content of a JSON result, for tests.
func (r *Result) Data() any { return r.data }

func (r *Result) mcp() *mcp.CallToolResult {
	if r.data != nil {
		b, err := json.MarshalIndent(r.data, "", "  ")
		if err != nil {
			return mcp.NewToolResultError("could not encode the result as JSON: " + err.Error())
		}
		return mcp.NewToolResultStructured(r.data, string(b))
	}
	res := &mcp.CallToolResult{}
	if t := strings.TrimSpace(r.text.String()); t != "" {
		res.Content = append(res.Content, mcp.NewTextContent(t))
	}
	for _, img := range r.images {
		if img.caption != "" {
			res.Content = append(res.Content, mcp.NewTextContent(img.caption))
		}
		res.Content = append(res.Content, mcp.NewImageContent(base64.StdEncoding.EncodeToString(img.data), img.mime))
	}
	if len(res.Content) == 0 {
		res.Content = append(res.Content, mcp.NewTextContent("Done."))
	}
	return res
}
