package dna

// Diagnostic is something the audit wants a human (or agent) to know: a
// defect in the source template, a gap in the evidence, or a decision the
// synthesis had to make.
type Diagnostic struct {
	Level   string `json:"level"` // error | warn | info
	Code    string `json:"code"`
	Message string `json:"message"`
	Source  string `json:"source,omitempty"`
}

// Box is a rectangle in EMU plus the same rectangle as fractions of the
// canvas, which is what makes layouts comparable across slide sizes.
type Box struct {
	X  int64   `json:"x"`
	Y  int64   `json:"y"`
	W  int64   `json:"w"`
	H  int64   `json:"h"`
	FX float64 `json:"fx"`
	FY float64 `json:"fy"`
	FW float64 `json:"fw"`
	FH float64 `json:"fh"`
}

// TextProps is the resolved appearance of text after inheritance.
type TextProps struct {
	Font     string  `json:"font,omitempty"`
	SizePt   float64 `json:"sizePt,omitempty"`
	Bold     bool    `json:"bold,omitempty"`
	Italic   bool    `json:"italic,omitempty"`
	Color    string  `json:"color,omitempty"`
	Align    string  `json:"align,omitempty"`
	Anchor   string  `json:"anchor,omitempty"`
	Caps     string  `json:"caps,omitempty"`
	Tracking float64 `json:"trackingPt,omitempty"`
}

// Slot is one fillable region of a layout: the placeholder as PowerPoint
// defines it plus what the audit infers it is for.
type Slot struct {
	Name       string    `json:"slot"`          // semantic name: title, kicker, body.left, kpi.2.value ...
	PhType     string    `json:"phType"`        // title, body, pic, chart, tbl, dt, ftr, sldNum ...
	Idx        string    `json:"idx,omitempty"` // placeholder idx
	ShapeName  string    `json:"shapeName,omitempty"`
	Box        Box       `json:"box"`
	Inherited  bool      `json:"geometryInherited,omitempty"` // no xfrm of its own; geometry comes from the master
	Text       TextProps `json:"text"`
	Prompt     string    `json:"prompt,omitempty"`
	Confidence float64   `json:"confidence"`
	Why        string    `json:"why,omitempty"`
}

// Furniture is a non-placeholder shape on a master or layout: rules, panels,
// logos, page furniture. It is what gives a template its look.
type Furniture struct {
	Kind  string `json:"kind"` // picture | rect | line | text | group | other
	Name  string `json:"name,omitempty"`
	Box   Box    `json:"box"`
	Fill  string `json:"fill,omitempty"`
	Line  string `json:"line,omitempty"`
	Text  string `json:"text,omitempty"`
	Media string `json:"media,omitempty"`
}

// LayoutProfile is one slide layout, fully resolved.
type LayoutProfile struct {
	Name           string      `json:"name"`
	Part           string      `json:"part"`
	Type           string      `json:"type,omitempty"`
	Role           string      `json:"role"`
	RoleConfidence float64     `json:"roleConfidence"`
	RoleWhy        string      `json:"roleWhy"`
	Background     string      `json:"background,omitempty"`
	Dark           bool        `json:"dark,omitempty"`
	Slots          []Slot      `json:"slots"`
	Furniture      []Furniture `json:"furniture,omitempty"`
	UsedBy         int         `json:"usedBySlides"`
}

// MasterProfile is one slide master and the layouts that hang off it.
type MasterProfile struct {
	Part       string          `json:"part"`
	Theme      Theme           `json:"theme"`
	Background string          `json:"background,omitempty"`
	Title      TextProps       `json:"titleStyle"`
	Body       []TextProps     `json:"bodyLevels,omitempty"`
	Slots      []Slot          `json:"slots"`
	Furniture  []Furniture     `json:"furniture,omitempty"`
	Layouts    []LayoutProfile `json:"layouts"`
}

// Grid is the layout grid inferred from placeholder edges across layouts.
type Grid struct {
	MarginLeft   float64   `json:"marginLeft"` // fraction of width
	MarginRight  float64   `json:"marginRight"`
	MarginTop    float64   `json:"marginTop"` // fraction of height
	MarginBottom float64   `json:"marginBottom"`
	ColumnEdges  []float64 `json:"columnEdges,omitempty"` // distinct left edges, fraction of width
	Columns      int       `json:"columns"`
	Gutter       float64   `json:"gutter,omitempty"`
	Confidence   float64   `json:"confidence"`
}

// Logo is a brand mark found in a source, optionally exported to disk.
type Logo struct {
	Source     string   `json:"source"`
	Media      string   `json:"media"`
	Format     string   `json:"format"`
	WidthPx    int      `json:"widthPx,omitempty"`
	HeightPx   int      `json:"heightPx,omitempty"`
	SHA256     string   `json:"sha256,omitempty"`
	Placements []string `json:"placements,omitempty"` // "master top-left 4.1% x 3.9%"
	Score      float64  `json:"confidence"`
	Why        string   `json:"why,omitempty"`
	Exported   string   `json:"exported,omitempty"`
	Synth      *Mark    `json:"mark,omitempty"` // a mark described by CSS rather than stored as an image
}

// Mark is a logo that exists only as styled text on the web (a monogram
// tile): enough to redraw it as vector or PNG.
type Mark struct {
	Text         string  `json:"text"`
	Fill         string  `json:"fill"`
	Ink          string  `json:"ink"`
	RadiusRatio  float64 `json:"radiusRatio"` // corner radius / side
	Weight       int     `json:"weight"`
	TrackingEm   float64 `json:"trackingEm"`
	TextRatio    float64 `json:"textRatio"` // font size / side
	Wordmark     string  `json:"wordmark,omitempty"`
	WordmarkFont string  `json:"wordmarkFont,omitempty"`
}

// DeckAudit is everything learned from one .pptx/.potx.
type DeckAudit struct {
	Path         string          `json:"path"`
	Kind         string          `json:"kind"`
	SlideW       int64           `json:"slideWidthEmu"`
	SlideH       int64           `json:"slideHeightEmu"`
	Aspect       string          `json:"aspect"`
	Masters      []MasterProfile `json:"masters"`
	Slides       int             `json:"slides"`
	Grid         Grid            `json:"grid"`
	ColorUse     []Usage         `json:"colorUse,omitempty"`
	FontUse      []Usage         `json:"fontUse,omitempty"`
	SizeUse      []Usage         `json:"sizeUse,omitempty"`
	Logos        []Logo          `json:"logos,omitempty"`
	Tokens       []string        `json:"tokens,omitempty"`
	InSlotShare  float64         `json:"textInPlaceholdersShare"` // template discipline
	Charts       int             `json:"charts"`
	Tables       int             `json:"tables"`
	EmbeddedFont []string        `json:"embeddedFonts,omitempty"`
	Text         string          `json:"-"`
}

// StyleProfile is one Word style resolved through its basedOn chain.
type StyleProfile struct {
	ID          string    `json:"id"`
	Name        string    `json:"name"`
	Type        string    `json:"type"` // paragraph | character | table | numbering
	BasedOn     string    `json:"basedOn,omitempty"`
	Role        string    `json:"role,omitempty"`
	RoleConf    float64   `json:"roleConfidence,omitempty"`
	Text        TextProps `json:"text"`
	SpaceBefore float64   `json:"spaceBeforePt,omitempty"`
	SpaceAfter  float64   `json:"spaceAfterPt,omitempty"`
	LineHeight  float64   `json:"lineHeight,omitempty"` // multiple (1.15) when auto, pt when exact
	LineRule    string    `json:"lineRule,omitempty"`
	IndentLeft  float64   `json:"indentLeftPt,omitempty"`
	KeepNext    bool      `json:"keepNext,omitempty"`
	Outline     int       `json:"outlineLevel,omitempty"` // 1-based; 0 = body
	Border      string    `json:"border,omitempty"`       // e.g. "bottom 0.5pt #DCE6F8"
	Shade       string    `json:"shade,omitempty"`
	Uses        int       `json:"uses"`
	Custom      bool      `json:"custom,omitempty"`
}

// TableProfile describes table typography, from a table style or from the
// tables actually present.
type TableProfile struct {
	Style        string `json:"style,omitempty"`
	Uses         int    `json:"uses"`
	HeaderFill   string `json:"headerFill,omitempty"`
	HeaderInk    string `json:"headerInk,omitempty"`
	HeaderBold   bool   `json:"headerBold,omitempty"`
	Banding      bool   `json:"banding,omitempty"`
	BandFill     string `json:"bandFill,omitempty"`
	RuleColor    string `json:"ruleColor,omitempty"`
	OuterBorders bool   `json:"outerBorders"`
	VerticalRule bool   `json:"verticalRules"`
	NumericRight bool   `json:"numericRightAligned,omitempty"`
}

// PageSetup is a Word section's geometry in points.
type PageSetup struct {
	WidthPt      float64 `json:"widthPt"`
	HeightPt     float64 `json:"heightPt"`
	Paper        string  `json:"paper"`
	Orientation  string  `json:"orientation"`
	MarginTop    float64 `json:"marginTopPt"`
	MarginBottom float64 `json:"marginBottomPt"`
	MarginLeft   float64 `json:"marginLeftPt"`
	MarginRight  float64 `json:"marginRightPt"`
	Columns      int     `json:"columns"`
	TextWidthPt  float64 `json:"textWidthPt"`
	Measure      int     `json:"measureChars,omitempty"` // characters per line at body size
	TitlePage    bool    `json:"differentFirstPage,omitempty"`
}

// Furnishing is a header or footer: its text, fields and images.
type Furnishing struct {
	Part   string   `json:"part"`
	Kind   string   `json:"kind"` // header | footer
	Text   string   `json:"text,omitempty"`
	Fields []string `json:"fields,omitempty"`
	Media  []string `json:"media,omitempty"`
}

// DocFont is one entry of a Word font table.
type DocFont struct {
	Name     string `json:"name"`
	AltName  string `json:"altName,omitempty"`
	Family   string `json:"family,omitempty"`
	Pitch    string `json:"pitch,omitempty"`
	Panose   string `json:"panose,omitempty"`
	Embedded bool   `json:"embedded,omitempty"`
}

// Voice is a measured profile of how a company writes.
type Voice struct {
	Words          int      `json:"words"`
	Sentences      int      `json:"sentences"`
	AvgSentence    float64  `json:"avgSentenceWords"`
	HeadingCase    string   `json:"headingCase,omitempty"` // sentence | title | upper | mixed
	Person         string   `json:"person,omitempty"`      // second (you) | first-plural (we) | third
	QuestionShare  float64  `json:"questionShare"`
	Contractions   float64  `json:"contractionsPer100Words"`
	Currency       string   `json:"currency,omitempty"`
	Taglines       []string `json:"taglines,omitempty"`
	Kickers        []string `json:"kickers,omitempty"`
	Headlines      []string `json:"headlines,omitempty"`
	CTAs           []string `json:"callsToAction,omitempty"`
	Traits         []string `json:"traits,omitempty"`
	SampleSentence string   `json:"sample,omitempty"`
}

// DocAudit is everything learned from one .docx/.dotx.
type DocAudit struct {
	Path          string         `json:"path"`
	Kind          string         `json:"kind"`
	Page          PageSetup      `json:"page"`
	Theme         Theme          `json:"theme"`
	Styles        []StyleProfile `json:"styles"`
	Tables        []TableProfile `json:"tables,omitempty"`
	Furnishings   []Furnishing   `json:"headersFooters,omitempty"`
	Fonts         []DocFont      `json:"fontTable,omitempty"`
	Logos         []Logo         `json:"logos,omitempty"`
	ColorUse      []Usage        `json:"colorUse,omitempty"`
	FontUse       []Usage        `json:"fontUse,omitempty"`
	Tokens        []string       `json:"tokens,omitempty"`
	Controls      []string       `json:"contentControls,omitempty"`
	Fields        []string       `json:"fields,omitempty"`
	Bookmarks     []string       `json:"bookmarks,omitempty"`
	Paragraphs    int            `json:"paragraphs"`
	DirectShare   float64        `json:"directFormattingShare"` // runs overriding font/size/colour by hand
	ListGlyphs    []string       `json:"listGlyphs,omitempty"`
	Voice         Voice          `json:"voice"`
	Text          string         `json:"-"`
	headingSample []string
}

// SheetProfile is one worksheet's presentation and structure.
type SheetProfile struct {
	Name         string  `json:"name"`
	Role         string  `json:"role"`
	RoleWhy      string  `json:"roleWhy,omitempty"`
	State        string  `json:"state,omitempty"`
	TabColor     string  `json:"tabColor,omitempty"`
	Dimension    string  `json:"dimension,omitempty"`
	Gridlines    bool    `json:"gridlines"`
	Zoom         int     `json:"zoom,omitempty"`
	Freeze       string  `json:"freeze,omitempty"`
	Cells        int     `json:"cells"`
	Formulas     int     `json:"formulas"`
	FormulaShare float64 `json:"formulaShare"`
	Landscape    bool    `json:"landscape,omitempty"`
	FitToPage    bool    `json:"fitToPage,omitempty"`
	PrintTitles  bool    `json:"printTitles,omitempty"`
	HeaderFooter string  `json:"headerFooter,omitempty"`
	CondFormats  int     `json:"conditionalFormats,omitempty"`
	Validations  int     `json:"dataValidations,omitempty"`
	Tables       int     `json:"tables,omitempty"`
	Charts       int     `json:"charts,omitempty"`
	Images       int     `json:"images,omitempty"`
	Sparklines   int     `json:"sparklines,omitempty"`
}

// CellConvention is a formatting rule the workbook follows consistently
// enough to be called a convention.
type CellConvention struct {
	Name       string  `json:"name"`
	Rule       string  `json:"rule"`
	Confidence float64 `json:"confidence"`
	Evidence   string  `json:"evidence"`
}

// BookAudit is everything learned from one .xlsx/.xltx.
type BookAudit struct {
	Path        string           `json:"path"`
	Kind        string           `json:"kind"`
	Theme       Theme            `json:"theme"`
	Sheets      []SheetProfile   `json:"sheets"`
	NamedStyles []string         `json:"namedCellStyles,omitempty"`
	FontUse     []Usage          `json:"fontUse,omitempty"`
	FillUse     []Usage          `json:"fillUse,omitempty"`
	InkUse      []Usage          `json:"fontColorUse,omitempty"`
	NumFmtUse   []Usage          `json:"numberFormatUse,omitempty"`
	Conventions []CellConvention `json:"conventions,omitempty"`
	TableStyles []string         `json:"tableStyles,omitempty"`
	Names       int              `json:"definedNames"`
	Logos       []Logo           `json:"logos,omitempty"`
	Tokens      []string         `json:"tokens,omitempty"`
	HeaderFill  string           `json:"headerFill,omitempty"`
	HeaderInk   string           `json:"headerInk,omitempty"`
	BodyFont    string           `json:"bodyFont,omitempty"`
	BodySize    float64          `json:"bodySizePt,omitempty"`
}

// TypeStep is one rung of a type scale: a named role with its size and
// setting, discovered from CSS rules or from real template styles.
type TypeStep struct {
	Role        string  `json:"role"`
	Family      string  `json:"family"` // display | body | serif | mono
	Weight      int     `json:"weight,omitempty"`
	Italic      bool    `json:"italic,omitempty"`
	MinPx       float64 `json:"minPx,omitempty"`
	MaxPx       float64 `json:"maxPx,omitempty"`
	LineHeight  float64 `json:"lineHeight,omitempty"`
	TrackingEm  float64 `json:"trackingEm,omitempty"`
	Transform   string  `json:"transform,omitempty"`
	SlidePt     float64 `json:"slidePt,omitempty"` // mapped for a 13.33in slide
	PagePt      float64 `json:"pagePt,omitempty"`  // mapped for an A4 page
	Source      string  `json:"source,omitempty"`
	MaxMeasure  string  `json:"maxMeasure,omitempty"`
	ScaleFactor float64 `json:"relativeScale,omitempty"`
}

// ColorToken is one colour with its role, how sure the audit is, and why.
type ColorToken struct {
	Role       string   `json:"role"`
	Hex        string   `json:"hex"`
	Name       string   `json:"name,omitempty"`
	Confidence float64  `json:"confidence"`
	Contrast   float64  `json:"contrastOnGround,omitempty"`
	Evidence   []string `json:"evidence,omitempty"`
}

// WebAudit is everything learned from a web design system.
type WebAudit struct {
	Files      []string            `json:"files"`
	Vars       map[string]string   `json:"customProperties"`
	VarUse     []Usage             `json:"customPropertyUse,omitempty"`
	FontStacks map[string][]string `json:"fontStacks"`
	Weights    map[string][]int    `json:"fontWeights,omitempty"`
	Scale      []TypeStep          `json:"typeScale,omitempty"`
	Radii      []Usage             `json:"radii,omitempty"`
	Seasonal   []string            `json:"seasonalTokens,omitempty"`
	Title      string              `json:"title,omitempty"`
	Brand      string              `json:"brand,omitempty"`
	Described  string              `json:"description,omitempty"`
	Voice      Voice               `json:"voice"`
	Logos      []Logo              `json:"logos,omitempty"`
	SVGs       int                 `json:"inlineSvgs,omitempty"`
	Facts      []string            `json:"facts,omitempty"`
	Links      []string            `json:"links,omitempty"`
	Shadows    int                 `json:"boxShadows"`
	Gradients  int                 `json:"gradients"`
	Literals   []Usage             `json:"hexLiterals,omitempty"` // hex colours written directly in rules or markup
	useAll     map[string]int
}
