package openpyxl

import (
	"encoding/hex"
	"encoding/xml"
	"fmt"
	"strconv"
	"strings"
)

// Style describes direct cell formatting. Colors use RRGGBB, AARRGGBB,
// theme:N or indexed:N. GradientStops sets a multi-stop or non-standard
// gradient and takes precedence over FillColor/GradientEnd.
// Style 描述直接应用于单元格的格式。颜色可使用 RRGGBB、AARRGGBB、theme:N 或 indexed:N。
// GradientStops 设置多段或非标准位置渐变，优先于 FillColor/GradientEnd。
// Append @tint to a color, e.g. theme:4@-0.25. Tint ranges from -1 to 1.
// 在颜色后追加 @明暗值，如 theme:4@-0.25。取值范围为 -1 到 1。
type Style struct {
	Outline, Shadow                                          bool
	GradientPath                                             bool
	GradientLeft, GradientRight, GradientTop, GradientBottom float64
	Name                                                     string
	GradientEnd                                              string
	GradientAngle                                            float64
	GradientStops                                            []GradientStop
	Pattern, BackgroundColor                                 string
	Diagonal, InsideHorizontal, InsideVertical               Border
	DiagonalUp, DiagonalDown                                 bool
	Unlocked, FormulaHidden                                  bool
	NumberFormat                                             string
	FontName                                                 string
	FontSize                                                 float64
	Bold, Italic, Underline, Strike                          bool
	VertAlign                                                string
	FontFamily, FontCharset                                  int
	FontColor, FillColor                                     string
	Horizontal, Vertical                                     string
	TextRotation                                             int
	ShrinkToFit                                              bool
	Indent                                                   int
	WrapText                                                 bool
	Left, Right, Top, Bottom                                 Border
}

// GradientStop is one gradient color stop. Position is between 0 and 1.
// GradientStop 表示一个渐变色标，Position 介于 0 和 1 之间。
type GradientStop struct {
	Position float64
	Color    string
}

type Border struct{ Style, Color string }

func styleKey(v Style) string    { return fmt.Sprintf("%#v", v) }
func styleEqual(a, b Style) bool { return styleKey(a) == styleKey(b) }

const patternOptions = "none solid gray125 gray0625 darkGray mediumGray lightGray darkHorizontal darkVertical darkDown darkUp darkGrid darkTrellis lightHorizontal lightVertical lightDown lightUp lightGrid lightTrellis"

func (s *Worksheet) style(p position) Style { return s.book.styles.get(s.styleIDs[p]) }

func (s *Worksheet) Style(ref string) (Style, error) {
	p, err := parseRef(ref)
	if err != nil {
		return Style{}, err
	}
	return s.style(p), nil
}

func checkColor(c string) bool {
	if c == "" {
		return true
	}
	base, raw, ok := strings.Cut(c, "@")
	if ok {
		tint, err := strconv.ParseFloat(raw, 64)
		if err != nil || !finite(tint) || tint < -1 || tint > 1 || base == "" {
			return false
		}
		c = base
	}
	if strings.HasPrefix(c, "theme:") {
		n, err := strconv.Atoi(c[6:])
		return err == nil && n >= 0 && n <= 11
	}
	if strings.HasPrefix(c, "indexed:") {
		n, err := strconv.Atoi(c[8:])
		return err == nil && n >= 0 && n <= 65
	}
	_, err := hex.DecodeString(c)
	return err == nil && (len(c) == 6 || len(c) == 8)
}

func validOption(v, options string) bool {
	return v == "" || (!strings.Contains(v, " ") && strings.Contains(" "+options+" ", " "+v+" "))
}

func (s *Worksheet) SetStyle(ref string, style Style) error {
	if s.chartOnly {
		return s.gridError()
	}
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	if s.covered(p) {
		return fmt.Errorf("%s: covered by merge", p)
	}
	if style.Name != "" {
		if _, ok := s.book.styles.named[style.Name]; !ok {
			return fmt.Errorf("unknown style %q", style.Name)
		}
	}
	if style.GradientPath && (style.GradientAngle != 0 || len(style.GradientStops) == 0 && style.GradientEnd == "") {
		return fmt.Errorf("path gradient needs colors and no rotation")
	}
	for _, edge := range []float64{style.GradientLeft, style.GradientRight, style.GradientTop, style.GradientBottom} {
		if !finite(edge) || edge < 0 || edge > 1 || edge != 0 && !style.GradientPath {
			return fmt.Errorf("invalid path gradient offset")
		}
	}
	if !checkColor(style.GradientEnd) || !finite(style.GradientAngle) || style.GradientAngle < 0 || style.GradientAngle > 360 {
		return fmt.Errorf("invalid gradient")
	}
	if len(style.GradientStops) > 0 {
		if len(style.GradientStops) < 2 {
			return fmt.Errorf("invalid gradient")
		}
		prev := 0.0
		for _, stop := range style.GradientStops {
			if !finite(stop.Position) || stop.Position < 0 || stop.Position > 1 || stop.Position < prev || stop.Color == "" || !checkColor(stop.Color) {
				return fmt.Errorf("invalid gradient")
			}
			prev = stop.Position
		}
	} else if style.GradientEnd != "" && style.FillColor == "" {
		return fmt.Errorf("invalid gradient")
	}
	if !validText(style.FontName) || !validText(style.NumberFormat) || !checkColor(style.FillColor) || !checkColor(style.BackgroundColor) || !checkColor(style.FontColor) || !finite(style.FontSize) || style.FontSize < 0 || style.FontSize > 409 ||
		!validOption(style.Pattern, patternOptions) ||
		!validOption(style.VertAlign, "baseline superscript subscript") ||
		style.FontFamily < 0 || style.FontFamily > 14 || style.FontCharset < 0 || style.FontCharset > 255 ||
		style.TextRotation < 0 || style.TextRotation > 180 || style.Indent < 0 || style.Indent > 250 ||
		!validOption(style.Horizontal, "general left center right fill justify centerContinuous distributed") ||
		!validOption(style.Vertical, "top center bottom justify distributed") {
		return fmt.Errorf("%s: invalid cell style", ref)
	}
	for _, edge := range []Border{style.Left, style.Right, style.Top, style.Bottom, style.Diagonal, style.InsideHorizontal, style.InsideVertical} {
		if !checkColor(edge.Color) || !validOption(edge.Style, "thin medium dashed dotted thick double hair mediumDashed dashDot mediumDashDot dashDotDot mediumDashDotDot slantDashDot") {
			return fmt.Errorf("%s: invalid border", ref)
		}
	}
	c, exists := s.cells[p]
	if !exists {
		s.put(p, Cell{"n", nil})
	}
	if c.DataType == "d" {
		format := s.style(p).NumberFormat
		if style.NumberFormat == "" {
			style.NumberFormat = format
		}
		if dateKind(style.NumberFormat) != dateKind(format) {
			return fmt.Errorf("%s: incompatible date format", ref)
		}
	}
	s.touch(p)
	if !styleEqual(style, s.style(p)) {
		s.styleIDs[p] = s.book.styles.register(style)
	}
	return nil
}

type styleTable struct {
	slicerStyles  []slicerStyleRecord
	named         map[string]Style
	baseNames     map[string]int
	addedNames    []string
	values        []Style
	ids           map[string]int
	original      string
	originalCount int
	baseDXF       int
	dxfs          []string
}

func (t *styleTable) get(id int) Style {
	if len(t.values) == 0 {
		return Style{NumberFormat: "General"}
	}
	return t.values[id]
}

func (t *styleTable) register(v Style) int {
	if v.NumberFormat == "" {
		v.NumberFormat = "General"
	}
	if len(t.values) == 0 {
		t.values = []Style{{NumberFormat: "General"}}
	}
	if t.ids == nil {
		t.ids = make(map[string]int)
		// Imported styles may differ in properties outside the public model.
		// 导入的样式可能在公开模型未涵盖的属性上存在差异。
		if t.originalCount == 0 {
			t.ids[styleKey(t.values[0])] = 0
		}
	}
	key := styleKey(v)
	if id, ok := t.ids[key]; ok {
		return id
	}
	id := len(t.values)
	t.ids[key] = id
	t.values = append(t.values, v)
	return id
}

var builtin = map[int]string{
	0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
	14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm",
	37: "#,##0_);(#,##0)", 38: "#,##0_);[Red](#,##0)", 39: "#,##0.00_);(#,##0.00)", 40: "#,##0.00_);[Red](#,##0.00)",
	45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
}

type numberFormat struct {
	ID   int    `xml:"numFmtId,attr"`
	Code string `xml:"formatCode,attr"`
}
type colorXML struct {
	Tint    float64 `xml:"tint,attr,omitempty"`
	Theme   *int    `xml:"theme,attr,omitempty"`
	RGB     string  `xml:"rgb,attr,omitempty"`
	Indexed *int    `xml:"indexed,attr,omitempty"`
}
type valXML struct {
	Value string `xml:"val,attr"`
}
type sizeXML struct {
	Value float64 `xml:"val,attr"`
}
type fontXML struct {
	Outline   *valXML   `xml:"outline,omitempty"`
	Shadow    *valXML   `xml:"shadow,omitempty"`
	Name      *valXML   `xml:"name,omitempty"`
	Charset   *valXML   `xml:"charset,omitempty"`
	Family    *valXML   `xml:"family,omitempty"`
	Bold      *valXML   `xml:"b,omitempty"`
	Italic    *valXML   `xml:"i,omitempty"`
	Strike    *valXML   `xml:"strike,omitempty"`
	Color     *colorXML `xml:"color,omitempty"`
	Size      *sizeXML  `xml:"sz,omitempty"`
	Underline *valXML   `xml:"u,omitempty"`
	VertAlign *valXML   `xml:"vertAlign,omitempty"`
}
type patternXML struct {
	Type       string    `xml:"patternType,attr,omitempty"`
	Color      *colorXML `xml:"fgColor,omitempty"`
	Background *colorXML `xml:"bgColor,omitempty"`
}
type fillXML struct {
	Pattern  *patternXML  `xml:"patternFill,omitempty"`
	Gradient *gradientXML `xml:"gradientFill,omitempty"`
}
type edgeXML struct {
	Style string    `xml:"style,attr,omitempty"`
	Color *colorXML `xml:"color,omitempty"`
}
type borderXML struct {
	Up         bool    `xml:"diagonalUp,attr,omitempty"`
	Down       bool    `xml:"diagonalDown,attr,omitempty"`
	Left       edgeXML `xml:"left"`
	Right      edgeXML `xml:"right"`
	Top        edgeXML `xml:"top"`
	Bottom     edgeXML `xml:"bottom"`
	Diagonal   edgeXML `xml:"diagonal"`
	Vertical   edgeXML `xml:"vertical"`
	Horizontal edgeXML `xml:"horizontal"`
}
type alignmentXML struct {
	Horizontal   string `xml:"horizontal,attr,omitempty"`
	Vertical     string `xml:"vertical,attr,omitempty"`
	Wrap         bool   `xml:"wrapText,attr,omitempty"`
	TextRotation int    `xml:"textRotation,attr,omitempty"`
	ShrinkToFit  bool   `xml:"shrinkToFit,attr,omitempty"`
	Indent       int    `xml:"indent,attr,omitempty"`
}
type xfXML struct {
	Base            int             `xml:"xfId,attr,omitempty"`
	Format          int             `xml:"numFmtId,attr"`
	Font            int             `xml:"fontId,attr"`
	Fill            int             `xml:"fillId,attr"`
	Border          int             `xml:"borderId,attr"`
	Alignment       *alignmentXML   `xml:"alignment,omitempty"`
	Protection      *cellProtection `xml:"protection,omitempty"`
	ApplyProtection bool            `xml:"applyProtection,attr,omitempty"`
	Apply           bool            `xml:"applyAlignment,attr,omitempty"`
}
type styleXML struct {
	XMLName xml.Name       `xml:"styleSheet"`
	NS      string         `xml:"xmlns,attr,omitempty"`
	Formats []numberFormat `xml:"numFmts>numFmt"`
	Fonts   []fontXML      `xml:"fonts>font"`
	Fills   []fillXML      `xml:"fills>fill"`
	Borders []borderXML    `xml:"borders>border"`
	Bases   []xfXML        `xml:"cellStyleXfs>xf"`
	Cells   []xfXML        `xml:"cellXfs>xf"`
	Names   []namedXML     `xml:"cellStyles>cellStyle"`
}
type namedXML struct {
	Name    string `xml:"name,attr"`
	ID      int    `xml:"xfId,attr"`
	Builtin int    `xml:"builtinId,attr"`
}

func enabled(v *valXML) bool {
	return v != nil && v.Value != "0" && v.Value != "false" && v.Value != "none"
}
func rgb(c *colorXML) string {
	if c == nil {
		return ""
	}
	base := baseColor(c)
	if base != "" && c.Tint != 0 {
		return base + "@" + strconv.FormatFloat(c.Tint, 'f', -1, 64)
	}
	return base
}
func baseColor(c *colorXML) string {
	if c.Theme != nil {
		return "theme:" + strconv.Itoa(*c.Theme)
	}
	if c.Indexed != nil {
		return "indexed:" + strconv.Itoa(*c.Indexed)
	}
	return c.RGB
}
func (e edgeXML) border() Border { return Border{e.Style, rgb(e.Color)} }

func (t *styleTable) load(data []byte) error {
	var doc styleXML
	if err := xml.Unmarshal(data, &doc); err != nil {
		return err
	}
	formats := map[int]string{}
	for _, f := range doc.Formats {
		formats[f.ID] = f.Code
	}
	t.named = map[string]Style{}
	t.baseNames = map[string]int{}
	names := map[int]string{}
	for _, n := range doc.Names {
		t.baseNames[n.Name] = n.ID
		if n.Name != "Normal" {
			names[n.ID] = n.Name
		}
	}
	for i, x := range append(doc.Cells, doc.Bases...) {
		v := Style{NumberFormat: formats[x.Format]}
		if v.NumberFormat == "" {
			v.NumberFormat = builtin[x.Format]
		}
		if v.NumberFormat == "" {
			v.NumberFormat = "General"
		}
		if x.Font >= 0 && x.Font < len(doc.Fonts) {
			f := doc.Fonts[x.Font]
			v.Outline, v.Shadow = enabled(f.Outline), enabled(f.Shadow)
			v.Bold, v.Italic, v.Underline, v.Strike = enabled(f.Bold), enabled(f.Italic), enabled(f.Underline), enabled(f.Strike)
			v.FontColor = rgb(f.Color)
			if f.Name != nil {
				v.FontName = f.Name.Value
			}
			if f.Size != nil {
				v.FontSize = f.Size.Value
			}
			if f.Family != nil {
				if n, err := strconv.Atoi(f.Family.Value); err == nil {
					v.FontFamily = n
				}
			}
			if f.Charset != nil {
				if n, err := strconv.Atoi(f.Charset.Value); err == nil {
					v.FontCharset = n
				}
			}
			if f.VertAlign != nil {
				v.VertAlign = f.VertAlign.Value
			}
		}
		if x.Fill >= 0 && x.Fill < len(doc.Fills) {
			fill := doc.Fills[x.Fill]
			if fill.Pattern != nil {
				v.FillColor = rgb(fill.Pattern.Color)
				v.BackgroundColor = rgb(fill.Pattern.Background)
				if fill.Pattern.Type != "" && fill.Pattern.Type != "none" {
					v.Pattern = fill.Pattern.Type
				}
			}
			if g := fill.Gradient; g != nil && len(g.Stops) > 1 {
				v.FillColor = rgb(g.Stops[0].Color)
				v.GradientEnd = rgb(g.Stops[len(g.Stops)-1].Color)
				v.GradientAngle = g.Degree
				v.GradientPath = g.Type == "path"
				v.GradientLeft, v.GradientRight, v.GradientTop, v.GradientBottom = g.Left, g.Right, g.Top, g.Bottom
				standard := len(g.Stops) == 2 && g.Stops[0].Position == 0 && g.Stops[1].Position == 1
				if !standard {
					for _, stop := range g.Stops {
						v.GradientStops = append(v.GradientStops, GradientStop{stop.Position, rgb(stop.Color)})
					}
				}
			}
		}
		if x.Border >= 0 && x.Border < len(doc.Borders) {
			b := doc.Borders[x.Border]
			v.DiagonalUp, v.DiagonalDown = b.Up, b.Down
			v.Diagonal, v.InsideVertical, v.InsideHorizontal = b.Diagonal.border(), b.Vertical.border(), b.Horizontal.border()
			v.Left, v.Right, v.Top, v.Bottom = b.Left.border(), b.Right.border(), b.Top.border(), b.Bottom.border()
		}
		if x.Protection != nil {
			v.Unlocked = !x.Protection.Locked
			v.FormulaHidden = x.Protection.Hidden
		}
		if a := x.Alignment; a != nil {
			v.Horizontal, v.Vertical, v.WrapText = a.Horizontal, a.Vertical, a.Wrap
			v.TextRotation, v.ShrinkToFit, v.Indent = a.TextRotation, a.ShrinkToFit, a.Indent
		}
		if i >= len(doc.Cells) {
			id := i - len(doc.Cells)
			v.Name = names[id]
			if v.Name != "" {
				t.named[v.Name] = v
			}
			continue
		}
		v.Name = names[x.Base]
		t.values = append(t.values, v)
	}
	var diff struct {
		Styles []struct{} `xml:"dxfs>dxf"`
	}
	if err := xml.Unmarshal(data, &diff); err != nil {
		return err
	}
	t.baseDXF = len(diff.Styles)
	t.original = string(data)
	t.originalCount = len(t.values)
	return nil
}

func flag(b bool) *valXML {
	if b {
		return &valXML{"1"}
	}
	return nil
}
func color(c string) *colorXML {
	base, tint, ok := strings.Cut(c, "@")
	v := baseColorXML(base)
	if ok && v != nil {
		v.Tint, _ = strconv.ParseFloat(tint, 64)
	}
	return v
}
func baseColorXML(c string) *colorXML {
	if c == "" {
		return nil
	}
	if strings.HasPrefix(c, "theme:") {
		n, _ := strconv.Atoi(c[6:])
		return &colorXML{Theme: &n}
	}
	if strings.HasPrefix(c, "indexed:") {
		n, _ := strconv.Atoi(c[8:])
		return &colorXML{Indexed: &n}
	}
	if len(c) == 6 {
		c = "FF" + c
	}
	return &colorXML{RGB: strings.ToUpper(c)}
}
func (b Border) xml() edgeXML { return edgeXML{b.Style, color(b.Color)} }

func (t *styleTable) marshal() (string, error) {
	if t.original != "" && len(t.values) == t.originalCount {
		return t.original, nil
	}
	doc := styleXML{NS: mainNS, Bases: []xfXML{{}}, Names: []namedXML{{Name: "Normal"}}}
	doc.Fills = []fillXML{{Pattern: &patternXML{Type: "none"}}, {Pattern: &patternXML{Type: "gray125"}}}
	doc.Borders = []borderXML{{}}
	var base styleXML
	if t.original != "" {
		if err := xml.Unmarshal([]byte(t.original), &base); err != nil {
			return "", err
		}
		if len(base.Fills) > 0 {
			doc.Fills = nil
		}
		if len(base.Borders) > 0 {
			doc.Borders = nil
		}
	}
	formats := map[string]int{}
	for id, code := range builtin {
		formats[code] = id
	}
	nextFormat := 164
	for _, f := range base.Formats {
		formats[f.Code] = f.ID
		nextFormat = max(nextFormat, f.ID+1)
	}
	fills := map[string]int{styleKey(Style{}): 0}
	fonts := map[string]int{}
	borders := map[string]int{styleKey(Style{}): 0}
	for _, v := range t.values[t.originalCount:] {
		id, ok := formats[v.NumberFormat]
		if !ok {
			id = nextFormat + len(doc.Formats)
			formats[v.NumberFormat] = id
			doc.Formats = append(doc.Formats, numberFormat{id, v.NumberFormat})
		}
		x := xfXML{Format: id, Base: t.baseNames[v.Name]}
		if v.Unlocked || v.FormulaHidden {
			x.ApplyProtection = true
			x.Protection = &cellProtection{!v.Unlocked, v.FormulaHidden}
		}
		fontKey := styleKey(Style{FontName: v.FontName, FontSize: v.FontSize, Bold: v.Bold, Italic: v.Italic, Underline: v.Underline, Strike: v.Strike, Outline: v.Outline, Shadow: v.Shadow, FontColor: v.FontColor, VertAlign: v.VertAlign, FontFamily: v.FontFamily, FontCharset: v.FontCharset})
		if _, ok := fonts[fontKey]; !ok {
			f := fontXML{Bold: flag(v.Bold), Italic: flag(v.Italic), Strike: flag(v.Strike), Outline: flag(v.Outline), Shadow: flag(v.Shadow), Color: color(v.FontColor)}
			if v.Underline {
				f.Underline = &valXML{"single"}
			}
			if v.FontName != "" {
				f.Name = &valXML{v.FontName}
			}
			if v.FontSize > 0 {
				f.Size = &sizeXML{v.FontSize}
			}
			if v.FontFamily > 0 {
				f.Family = &valXML{strconv.Itoa(v.FontFamily)}
			}
			if v.FontCharset > 0 {
				f.Charset = &valXML{strconv.Itoa(v.FontCharset)}
			}
			if v.VertAlign != "" {
				f.VertAlign = &valXML{v.VertAlign}
			}
			fonts[fontKey] = len(base.Fonts) + len(doc.Fonts)
			doc.Fonts = append(doc.Fonts, f)
		}
		x.Font = fonts[fontKey]
		fk := styleKey(Style{FillColor: v.FillColor, BackgroundColor: v.BackgroundColor, Pattern: v.Pattern, GradientEnd: v.GradientEnd, GradientAngle: v.GradientAngle, GradientStops: v.GradientStops, GradientPath: v.GradientPath, GradientLeft: v.GradientLeft, GradientRight: v.GradientRight, GradientTop: v.GradientTop, GradientBottom: v.GradientBottom})
		if _, ok := fills[fk]; !ok {
			fills[fk] = len(base.Fills) + len(doc.Fills)
			fill := fillXML{}
			if len(v.GradientStops) > 0 || v.GradientEnd != "" {
				stops := v.GradientStops
				if len(stops) == 0 {
					stops = []GradientStop{{0, v.FillColor}, {1, v.GradientEnd}}
				}
				xs := make([]stopXML, len(stops))
				for i, stop := range stops {
					xs[i] = stopXML{stop.Position, color(stop.Color)}
				}
				g := &gradientXML{Degree: v.GradientAngle, Stops: xs}
				if v.GradientPath {
					g.Type = "path"
					g.Left, g.Right, g.Top, g.Bottom = v.GradientLeft, v.GradientRight, v.GradientTop, v.GradientBottom
				}
				fill = fillXML{Gradient: g}
			} else {
				pattern := v.Pattern
				if pattern == "" {
					pattern = "solid"
				}
				fill = fillXML{Pattern: &patternXML{Type: pattern, Color: color(v.FillColor), Background: color(v.BackgroundColor)}}
			}
			doc.Fills = append(doc.Fills, fill)
		}
		x.Fill = fills[fk]
		key := styleKey(Style{Left: v.Left, Right: v.Right, Top: v.Top, Bottom: v.Bottom, Diagonal: v.Diagonal, InsideVertical: v.InsideVertical, InsideHorizontal: v.InsideHorizontal, DiagonalUp: v.DiagonalUp, DiagonalDown: v.DiagonalDown})
		if _, ok := borders[key]; !ok {
			borders[key] = len(base.Borders) + len(doc.Borders)
			doc.Borders = append(doc.Borders, borderXML{v.DiagonalUp, v.DiagonalDown, v.Left.xml(), v.Right.xml(), v.Top.xml(), v.Bottom.xml(), v.Diagonal.xml(), v.InsideVertical.xml(), v.InsideHorizontal.xml()})
		}
		x.Border = borders[key]
		if v.WrapText || v.Horizontal != "" || v.Vertical != "" || v.TextRotation != 0 || v.ShrinkToFit || v.Indent != 0 {
			x.Apply = true
			x.Alignment = &alignmentXML{v.Horizontal, v.Vertical, v.WrapText, v.TextRotation, v.ShrinkToFit, v.Indent}
		}
		doc.Cells = append(doc.Cells, x)
	}
	if t.original != "" {
		return extendStyles(t.original, base, doc)
	}
	data, err := xml.Marshal(doc)
	return string(data), err
}
