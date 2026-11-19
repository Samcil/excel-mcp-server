package ooxml

import "testing"

func TestWithoutElements(t *testing.T) {
	tests := []struct{ in, local, want string }{
		{`<a><c:numCache><c:pt>1</c:pt></c:numCache><b/></a>`, "numCache", `<a><b/></a>`},
		{`<a><numCache x="1"/><numCacheX>keep</numCacheX><numCache>y</numCache></a>`, "numCache", `<a><numCacheX>keep</numCacheX></a>`},
		{`<w><sheetData><row r="1"/></sheetData><mergeCells/></w>`, "sheetData", `<w><mergeCells/></w>`},
		{`<w><sheetData/><x/></w>`, "sheetData", `<w><x/></w>`},
		{`<w><x/></w>`, "sheetData", `<w><x/></w>`},
	}
	for _, tt := range tests {
		if got := string(withoutElements([]byte(tt.in), tt.local)); got != tt.want {
			t.Errorf("withoutElements(%s, %s) = %s, want %s", tt.in, tt.local, got, tt.want)
		}
	}
}
