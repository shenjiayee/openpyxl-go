package openpyxl

import (
	"fmt"
	"slices"
	"strconv"
	"strings"
)

const slicerStylesURI = "{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}"

type slicerStyleRecord struct {
	name         string
	body, header int
}

// AddSlicerStyle registers a named style for the whole control and its header.
// AddSlicerStyle 注册用于切片器整体及标题的命名样式。
func (b *Workbook) AddSlicerStyle(name, bodyFill, headerFill, font string) error {
	if !validText(name) || strings.TrimSpace(name) == "" || bodyFill == "" || headerFill == "" || !checkColor(bodyFill) || !checkColor(headerFill) || !checkColor(font) {
		return fmt.Errorf("invalid slicer style")
	}
	t := &b.styles
	for _, v := range t.slicerStyles {
		if strings.EqualFold(v.name, name) {
			return fmt.Errorf("duplicate slicer style")
		}
	}
	if t.original != "" {
		root, err := splitXML(t.original)
		if err != nil {
			return err
		}
		if raw := root.get("tableStyles"); raw != "" {
			tables, err := splitXML(raw)
			if err != nil {
				return err
			}
			for _, item := range tables.blocks {
				if strings.EqualFold(attr(item.raw, "name"), name) {
					return fmt.Errorf("duplicate style %q", name)
				}
			}
		}
	}
	if len(t.values) == 0 {
		t.register(Style{})
	}
	add := func(fill string) int {
		id := t.baseDXF + len(t.dxfs)
		text := ""
		if font != "" {
			text = "<font><color " + colorAttribute(font) + "/></font>"
		}
		t.dxfs = append(t.dxfs, `<dxf>`+text+`<fill><patternFill patternType="solid"><fgColor `+colorAttribute(fill)+`/><bgColor `+colorAttribute(fill)+`/></patternFill></fill></dxf>`)
		return id
	}
	t.slicerStyles = append(t.slicerStyles, slicerStyleRecord{name, add(bodyFill), add(headerFill)})
	return nil
}
func (t *styleTable) writeSlicerStyles(d *document) error {
	if len(t.slicerStyles) == 0 {
		return nil
	}
	group := func(raw, base string) (document, error) {
		if raw == "" {
			raw = base
		}
		return splitXML(raw)
	}
	tables, err := group(d.get("tableStyles"), "<tableStyles/>")
	if err != nil {
		return err
	}
	extensions, err := group(d.get("extLst"), "<extLst/>")
	if err != nil {
		return err
	}
	i := slices.IndexFunc(extensions.blocks, func(v xmlBlock) bool { return strings.EqualFold(attr(v.raw, "uri"), slicerStylesURI) })
	if i < 0 {
		i = len(extensions.blocks)
		extensions.blocks = append(extensions.blocks, xmlBlock{"ext", `<ext uri="` + slicerStylesURI + `"/>`})
	}
	ext, err := splitXML(extensions.blocks[i].raw)
	if err != nil {
		return err
	}
	styles, err := group(ext.get("slicerStyles"), `<x14:slicerStyles xmlns:x14="`+slicerNS+`" defaultSlicerStyle="SlicerStyleLight1"/>`)
	if err != nil {
		return err
	}
	for _, v := range t.slicerStyles {
		tables.blocks = append(tables.blocks, xmlBlock{"tableStyle", fmt.Sprintf(`<tableStyle name="%s" pivot="0" table="0" count="2"><tableStyleElement type="wholeTable" dxfId="%d"/><tableStyleElement type="headerRow" dxfId="%d"/></tableStyle>`, escape(v.name), v.body, v.header)})
		styles.blocks = append(styles.blocks, xmlBlock{"slicerStyle", `<x14:slicerStyle xmlns:x14="` + slicerNS + `" name="` + escape(v.name) + `"/>`})
	}
	tables.head = setAttr(tables.head, "count", strconv.Itoa(len(tables.blocks)))
	ext.put("slicerStyles", styles.String())
	extensions.blocks[i].raw = ext.String()
	d.put("tableStyles", tables.String())
	d.put("extLst", extensions.String())
	return nil
}
