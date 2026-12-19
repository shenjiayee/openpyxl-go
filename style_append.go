package openpyxl

import (
	"encoding/xml"
	"fmt"
	"strings"
)

// Keep existing style records byte-for-byte, including namespace-sensitive
// extensions, indexed colors, protection, gradients and named styles.
// 逐字节保留已有样式记录，包括依赖命名空间的扩展、索引色、保护设置、渐变和命名样式。
type styleSection struct {
	name     string
	count    int
	children string
}

func section[T any](name, tag string, existing int, items []T) (styleSection, error) {
	var buf strings.Builder
	enc := xml.NewEncoder(&buf)
	for _, item := range items {
		if err := enc.EncodeElement(item, xml.StartElement{Name: xml.Name{Local: tag}}); err != nil {
			return styleSection{}, err
		}
	}
	if err := enc.Close(); err != nil {
		return styleSection{}, err
	}
	return styleSection{name, existing + len(items), buf.String()}, nil
}

// 单元格通过位置索引引用样式，样式又引用字体、填充和边框。
// 在各集合末尾追加记录，避免重排导致旧单元格指向其他格式。
// Cells reference styles by index, and styles index fonts, fills and borders.
// Append to each collection so existing cells retain their original formatting.
func extendStyles(src string, base, extra styleXML) (string, error) {
	formats, err := section("numFmts", "numFmt", len(base.Formats), extra.Formats)
	if err != nil {
		return "", err
	}
	fonts, err := section("fonts", "font", len(base.Fonts), extra.Fonts)
	if err != nil {
		return "", err
	}
	fills, err := section("fills", "fill", len(base.Fills), extra.Fills)
	if err != nil {
		return "", err
	}
	borders, err := section("borders", "border", len(base.Borders), extra.Borders)
	if err != nil {
		return "", err
	}
	cells, err := section("cellXfs", "xf", len(base.Cells), extra.Cells)
	if err != nil {
		return "", err
	}
	sections := []styleSection{formats, fonts, fills, borders, {}, cells}
	order := map[string]int{"numFmts": 0, "fonts": 1, "fills": 2, "borders": 3, "cellStyleXfs": 4, "cellXfs": 5}
	var out strings.Builder
	write := func(s styleSection, original string) {
		fmt.Fprintf(&out, `<%s xmlns="%s" count="%d">`, s.name, mainNS, s.count)
		out.WriteString(original)
		out.WriteString(s.children)
		fmt.Fprintf(&out, "</%s>", s.name)
	}
	dec := xml.NewDecoder(strings.NewReader(src))
	next := 0
	for {
		start := dec.InputOffset()
		token, err := dec.Token()
		if err != nil {
			return "", err
		}
		var index int
		switch t := token.(type) {
		case xml.StartElement:
			if t.Name.Local == "styleSheet" {
				out.WriteString(src[start:dec.InputOffset()])
				continue
			}
			var known bool
			index, known = order[t.Name.Local]
			if !known {
				index = len(sections)
			}
		case xml.EndElement:
			index = len(sections)
		default:
			out.WriteString(src[start:dec.InputOffset()])
			continue
		}
		for next < index {
			if sections[next].children != "" {
				write(sections[next], "")
			}
			next++
		}
		if index == len(sections) {
			out.WriteString(src[start:])
			return out.String(), nil
		}
		if index < next {
			return "", fmt.Errorf("out-of-order style collection")
		}
		next = index + 1
		var content struct {
			Raw string `xml:",innerxml"`
		}
		element := token.(xml.StartElement)
		if err := dec.DecodeElement(&content, &element); err != nil {
			return "", err
		}
		if sections[index].children == "" {
			out.WriteString(src[start:dec.InputOffset()])
		} else {
			write(sections[index], content.Raw)
		}
	}
}
