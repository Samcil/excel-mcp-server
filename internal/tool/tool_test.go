package tool

import (
	"reflect"
	"strings"
	"testing"
)

// Format embedded in Format would be hidden by reflect.VisibleFields; this is
// the shape of the bug mustAdvertise exists to catch.
type Shadowed struct {
	Shadowed string `json:"shadowed"`
}

type shadowArgs struct {
	Path string `json:"path" jsonschema:"p"`
	Shadowed
}

func TestMustAdvertiseCatchesDroppedArgument(t *testing.T) {
	defer func() {
		r := recover()
		if r == nil || !strings.Contains(r.(string), `"shadowed"`) {
			t.Fatalf("want a panic naming the dropped argument, got %v", r)
		}
	}()
	mustAdvertise("t", []byte(`{"properties":{"path":{}}}`), argNames(reflect.TypeFor[shadowArgs]()))
}
