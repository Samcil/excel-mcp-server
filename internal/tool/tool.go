// Package tool is the small framework every MCP tool is built on.
//
// A tool is a Spec: a name, a description, what it does to files, and a Run
// function over one argument struct. The struct is the single declaration of
// the tool's arguments: the JSON schema clients see is generated from it, and
// calls are decoded into it strictly, so a misspelt argument is an error
// rather than silently ignored. Every failure reaches the client the same
// way, as a tool error with a plain-language message.
package tool

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"reflect"
	"slices"
	"strings"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"
	"office-mcp/internal/excel"
	"office-mcp/internal/store"
)

// Effect says what a tool does to the files it is given. It becomes the MCP
// read-only and destructive hints, which clients use to decide when to ask
// the user first. There is no milder "writes": any tool that changes a file
// can overwrite or remove something in it.
type Effect uint8

const (
	Reads    Effect = iota // never changes a file
	Destroys               // changes files, and can overwrite or remove content
)

// Env is what every tool receives besides its arguments.
type Env struct {
	Store *store.Store
	// PageCells caps how many cells one read returns before paging.
	PageCells int
}

// Spec defines one tool.
type Spec[A any] struct {
	Name        string
	Title       string
	Description string
	Effect      Effect
	Run         func(ctx context.Context, env *Env, args *A) (*Result, error)
}

// Normalizer is implemented by argument structs that validate themselves and
// fill defaults before Run is called.
type Normalizer interface {
	Normalize() error
}

// Add registers spec on s.
func Add[A any](s *server.MCPServer, env *Env, spec Spec[A]) {
	t := mcp.NewTool(spec.Name,
		mcp.WithDescription(spec.Description),
		mcp.WithInputSchema[A](),
		mcp.WithTitleAnnotation(spec.Title),
		mcp.WithReadOnlyHintAnnotation(spec.Effect == Reads),
		mcp.WithDestructiveHintAnnotation(spec.Effect == Destroys),
		mcp.WithOpenWorldHintAnnotation(false),
	)
	known := argNames(reflect.TypeFor[A]())
	mustAdvertise(spec.Name, t.RawInputSchema, known)
	s.AddTool(t, func(ctx context.Context, req mcp.CallToolRequest) (*mcp.CallToolResult, error) {
		args := new(A)
		if err := decode(req.GetArguments(), args, known); err != nil {
			return errorResult(err), nil
		}
		if n, ok := any(args).(Normalizer); ok {
			if err := n.Normalize(); err != nil {
				return errorResult(err), nil
			}
		}
		res, err := spec.Run(ctx, env, args)
		if err != nil {
			return errorResult(err), nil
		}
		return res.mcp(), nil
	})
}

// mustAdvertise panics when the generated schema lacks an argument the struct
// accepts. The schema generator silently drops some fields (a promoted field
// named like its embedding struct; unexported embedded structs under an
// enum tag), leaving an argument that works but that no client can discover.
// A panic at registration makes every test that builds the server fail.
func mustAdvertise(tool string, schema []byte, known []string) {
	var s struct {
		Properties map[string]json.RawMessage `json:"properties"`
	}
	if err := json.Unmarshal(schema, &s); err != nil {
		panic(fmt.Sprintf("tool %s: unreadable input schema: %v", tool, err))
	}
	for _, name := range known {
		if _, ok := s.Properties[name]; !ok {
			panic(fmt.Sprintf("tool %s: argument %q is accepted but missing from the schema", tool, name))
		}
	}
}

// decode unmarshals args strictly: unknown names are reported with the list
// of valid ones, so a caller can correct itself.
func decode(raw map[string]any, out any, known []string) error {
	for name := range raw {
		if !slices.Contains(known, name) {
			return fmt.Errorf("unknown argument %q; this tool takes: %s", name, strings.Join(known, ", "))
		}
	}
	b, err := json.Marshal(raw)
	if err != nil {
		return err
	}
	dec := json.NewDecoder(bytes.NewReader(b))
	// Catches misspelt fields inside nested objects (style.font.colour) too.
	dec.DisallowUnknownFields()
	if err := dec.Decode(out); err != nil {
		var te *json.UnmarshalTypeError
		if errors.As(err, &te) {
			return fmt.Errorf("argument %q should be %s, not %s", te.Field, te.Type, te.Value)
		}
		return fmt.Errorf("invalid arguments: %w", err)
	}
	return nil
}

// argNames lists the JSON names of a struct's fields, flattening embedded
// structs the way encoding/json does.
func argNames(t reflect.Type) []string {
	var names []string
	for i := 0; i < t.NumField(); i++ {
		f := t.Field(i)
		tag, _, _ := strings.Cut(f.Tag.Get("json"), ",")
		if f.Anonymous && tag == "" && f.Type.Kind() == reflect.Struct {
			names = append(names, argNames(f.Type)...)
			continue
		}
		if !f.IsExported() || tag == "-" {
			continue
		}
		if tag == "" {
			tag = f.Name
		}
		names = append(names, tag)
	}
	return names
}

// errorResult turns any error into the one shape clients see for failures.
func errorResult(err error) *mcp.CallToolResult {
	msg := err.Error()
	switch {
	case errors.Is(err, context.DeadlineExceeded) || errors.Is(err, context.Canceled):
		msg = "the call was cancelled or timed out before finishing (" + msg + "); " +
			"if Excel was busy it may still complete in the background"
	case errors.Is(err, os.ErrPermission):
		msg += " — the file may be open and locked in another program"
	case errors.Is(err, excel.ErrUnsupported):
		// Already phrased for the caller by the backend.
	}
	return mcp.NewToolResultError(msg)
}
