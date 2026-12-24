package openpyxl

import (
	"fmt"
	"strings"
)

type gradientXML struct {
	Type   string    `xml:"type,attr,omitempty"`
	Left   float64   `xml:"left,attr,omitempty"`
	Right  float64   `xml:"right,attr,omitempty"`
	Top    float64   `xml:"top,attr,omitempty"`
	Bottom float64   `xml:"bottom,attr,omitempty"`
	Degree float64   `xml:"degree,attr"`
	Stops  []stopXML `xml:"stop"`
}
type stopXML struct {
	Position float64   `xml:"position,attr"`
	Color    *colorXML `xml:"color"`
}

func (b *Workbook) AddNamedStyle(name string, style Style) error {
	if strings.TrimSpace(name) == "" || !validText(name) || strings.EqualFold(name, "Normal") {
		return fmt.Errorf("invalid style name")
	}
	t := &b.styles
	for n := range t.named {
		if strings.EqualFold(n, name) {
			return fmt.Errorf("duplicate style %q", name)
		}
	}
	temp := NewWorkbook()
	s, _ := temp.AddSheet("test")
	style.Name = ""
	if err := s.SetStyle("A1", style); err != nil {
		return err
	}
	if t.named == nil {
		t.named = map[string]Style{}
	}
	if t.baseNames == nil {
		t.baseNames = map[string]int{}
	}
	next := 1
	for _, id := range t.baseNames {
		next = max(next, id+1)
	}
	style.Name = name
	t.named[name] = style
	t.baseNames[name] = next
	t.addedNames = append(t.addedNames, name)
	t.register(style)
	return nil
}

func (s *Worksheet) SetNamedStyle(ref, name string) error {
	if name == "Normal" {
		return s.SetStyle(ref, s.book.styles.get(0))
	}
	v, ok := s.book.styles.named[name]
	if !ok {
		return fmt.Errorf("unknown named style %q", name)
	}
	return s.SetStyle(ref, v)
}

func (t *styleTable) withNames() (string, error) {
	raw, err := t.marshal()
	if err != nil || len(t.addedNames) == 0 {
		return raw, err
	}
	d, err := splitXML(raw)
	if err != nil {
		return "", err
	}
	group := func(tag string) (document, error) {
		raw := d.get(tag)
		if raw == "" {
			raw = "<" + tag + "/>"
		}
		return splitXML(raw)
	}
	bases, err := group("cellStyleXfs")
	if err != nil {
		return "", err
	}
	cells, err := group("cellXfs")
	if err != nil {
		return "", err
	}
	names, err := group("cellStyles")
	if err != nil {
		return "", err
	}
	for _, name := range t.addedNames {
		v := t.named[name]
		if v.NumberFormat == "" {
			v.NumberFormat = "General"
		}
		index := t.ids[styleKey(v)]
		if index >= len(cells.blocks) {
			return "", fmt.Errorf("invalid named style")
		}
		id := t.baseNames[name]
		for len(bases.blocks) < id {
			bases.blocks = append(bases.blocks, xmlBlock{"xf", "<xf/>"})
		}
		bases.blocks = append(bases.blocks, xmlBlock{"xf", setAttr(cells.blocks[index].raw, "xfId", "")})
		names.blocks = append(names.blocks, xmlBlock{"cellStyle", fmt.Sprintf(`<cellStyle name="%s" xfId="%d"/>`, escape(name), id)})
	}
	for tag, g := range map[string]document{"cellStyleXfs": bases, "cellStyles": names} {
		g.head = setAttr(g.head, "count", fmt.Sprint(len(g.blocks)))
		d.put(tag, g.String())
	}
	return d.String(), nil
}

// NamedStyles lists the available cell style names.
// NamedStyles 列出可用的单元格样式名称。
func (b *Workbook) NamedStyles() []string {
	return append([]string{"Normal"}, sortedKeys(b.styles.named)...)
}
