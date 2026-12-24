package openpyxl

import (
	"encoding/xml"
	"fmt"
	"slices"
	"strings"
)

const sparkURI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"

// Sparkline describes a line, column or stacked (win/loss) chart in a cell.
// Sparkline 表示单元格内的折线、柱形或盈亏迷你图。
type Sparkline struct{ Cell, Formula, Type, Color string }

func (s *Worksheet) sparkExtensions() (document, error) {
	if s.chartOnly {
		return document{}, s.gridError()
	}
	raw := s.extras.sparkXML
	if raw == "" && s.file != "" {
		d, err := splitXML(s.book.source[s.file])
		if err != nil {
			return document{}, err
		}
		raw = d.get("extLst")
	}
	if raw == "" {
		raw = "<extLst/>"
	}
	return splitXML(raw)
}

func sparkGroups(root *document) (int, document, document, error) {
	i := slices.IndexFunc(root.blocks, func(v xmlBlock) bool { return strings.EqualFold(attr(v.raw, "uri"), sparkURI) })
	raw := `<ext uri="` + sparkURI + `" xmlns:x14="` + slicerNS + `"><x14:sparklineGroups/></ext>`
	if i >= 0 {
		raw = root.blocks[i].raw
	}
	ext, err := splitXML(raw)
	if err != nil {
		return i, ext, document{}, err
	}
	groups, err := splitXML(ext.get("sparklineGroups"))
	return i, ext, groups, err
}

// Sparklines lists the cell destinations and source formulas in document order.
// Sparklines 按文档顺序返回目标单元格和源公式。
func (s *Worksheet) Sparklines() ([]Sparkline, error) {
	d, err := s.sparkExtensions()
	if err != nil {
		return nil, err
	}
	_, _, groups, err := sparkGroups(&d)
	if err != nil {
		return nil, err
	}
	var out []Sparkline
	for _, g := range groups.blocks {
		if g.tag != "sparklineGroup" {
			continue
		}
		var v struct {
			Color struct {
				RGB string `xml:"rgb,attr"`
			} `xml:"colorSeries"`
			Items []struct {
				Cell    string `xml:"sqref"`
				Formula string `xml:"f"`
			} `xml:"sparklines>sparkline"`
		}
		if err := xml.Unmarshal([]byte(g.raw), &v); err != nil {
			return nil, err
		}
		kind := attr(g.raw, "type")
		if kind == "" {
			kind = "line"
		}
		for _, item := range v.Items {
			out = append(out, Sparkline{item.Cell, item.Formula, kind, v.Color.RGB})
		}
	}
	return out, nil
}

// SetSparkline creates or replaces a single cell chart. Formulas omit the leading equals sign.
// SetSparkline 新建或替换单元格迷你图，公式省略开头的等号。
func (s *Worksheet) SetSparkline(v Sparkline) error {
	if v.Type == "" {
		v.Type = "line"
	}
	if v.Color == "" {
		v.Color = "FF376092"
	}
	if !validOption(v.Type, "line column stacked") || !checkColor(v.Color) || strings.ContainsAny(v.Color, "@:") || !validText(v.Formula) || strings.TrimSpace(v.Formula) == "" || strings.HasPrefix(v.Formula, "=") {
		return fmt.Errorf("invalid sparkline")
	}
	return s.updateSpark(v.Cell, &v)
}

// DeleteSparkline removes one cell from its group.
// DeleteSparkline 从组中移除一个单元格的迷你图。
func (s *Worksheet) DeleteSparkline(cell string) error { return s.updateSpark(cell, nil) }
func (s *Worksheet) updateSpark(cell string, v *Sparkline) error {
	pos, err := parseRef(cell)
	if err != nil {
		return err
	}
	d, err := s.sparkExtensions()
	if err != nil {
		return err
	}
	i, ext, groups, err := sparkGroups(&d)
	if err != nil {
		return err
	}
	found := false
	for j, b := range groups.blocks {
		if b.tag != "sparklineGroup" {
			continue
		}
		group, err := splitXML(b.raw)
		if err != nil {
			return err
		}
		lines, err := splitXML(group.get("sparklines"))
		if err != nil {
			return err
		}
		for k, line := range lines.blocks {
			if line.tag != "sparkline" {
				continue
			}
			var item struct {
				Cell string `xml:"sqref"`
			}
			if err := xml.Unmarshal([]byte(line.raw), &item); err != nil {
				return err
			}
			if !strings.EqualFold(strings.ReplaceAll(item.Cell, "$", ""), pos.String()) {
				continue
			}
			found = true
			lines.blocks = slices.Delete(lines.blocks, k, k+1)
			if len(lines.blocks) == 0 {
				groups.blocks = slices.Delete(groups.blocks, j, j+1)
			} else {
				group.put("sparklines", lines.String())
				groups.blocks[j].raw = group.String()
			}
			break
		}
		if found {
			break
		}
	}
	if v == nil && !found {
		return fmt.Errorf("no sparkline at %s", pos)
	}
	if v != nil {
		raw := fmt.Sprintf(`<x14:sparklineGroup xmlns:x14="%s" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" type="%s"><x14:colorSeries rgb="%s"/><x14:sparklines><x14:sparkline><xm:f>%s</xm:f><xm:sqref>%s</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`, slicerNS, v.Type, color(v.Color).RGB, escape(v.Formula), pos)
		groups.blocks = append(groups.blocks, xmlBlock{"sparklineGroup", raw})
	}
	if len(groups.blocks) == 0 {
		d.blocks = slices.Delete(d.blocks, i, i+1)
	} else {
		ext.put("sparklineGroups", groups.String())
		if i < 0 {
			d.blocks = append(d.blocks, xmlBlock{"ext", ext.String()})
		} else {
			d.blocks[i].raw = ext.String()
		}
	}
	s.extras.sparkXML = d.String()
	return nil
}

// Only replace the sparkline extension. Slicers may have changed independently.
// 仅替换迷你图扩展，避免覆盖独立修改的切片器。
func (s *Worksheet) mergeSparks(d *document) error {
	current := d.get("extLst")
	if current == "" {
		current = "<extLst/>"
	}
	root, err := splitXML(current)
	if err != nil {
		return err
	}
	updates, err := s.sparkExtensions()
	if err != nil {
		return err
	}
	isSpark := func(b xmlBlock) bool { return strings.EqualFold(attr(b.raw, "uri"), sparkURI) }
	root.blocks = slices.DeleteFunc(root.blocks, isSpark)
	for _, b := range updates.blocks {
		if isSpark(b) {
			root.blocks = append(root.blocks, b)
		}
	}
	if len(root.blocks) == 0 {
		deleteBlocks(d, "extLst")
	} else {
		d.put("extLst", root.String())
	}
	return nil
}
func (s *Worksheet) mapExtensions(m *refMapping, local bool, stage func(func())) error {
	if local {
		entries, err := s.ThreadComments()
		if err != nil {
			return err
		}
		var kept []ThreadComment
		changed := false
		for _, c := range entries {
			next, err := rewriteSqref(c.Cell, m, true)
			if err != nil {
				return err
			}
			if next != c.Cell {
				changed = true
				c.Cell = next
				if c.raw != "" {
					c.raw = setAttr(c.raw, "ref", next)
				}
			}
			if next != "" {
				kept = append(kept, c)
			}
		}
		if changed {
			stage(func() { s.extras.threads = kept; s.extras.threadsChanged = true })
		}
	}
	if s.extras.sparkXML == "" && !strings.Contains(s.book.source[s.file], "sparklineGroup") {
		return nil
	}
	root, err := s.sparkExtensions()
	if err != nil {
		return err
	}
	i, ext, groups, err := sparkGroups(&root)
	if err != nil || i < 0 {
		return err
	}
	for j, g := range groups.blocks {
		if g.tag != "sparklineGroup" {
			continue
		}
		group, err := splitXML(g.raw)
		if err != nil {
			return err
		}
		lines, err := splitXML(group.get("sparklines"))
		if err != nil {
			return err
		}
		for k, b := range lines.blocks {
			if b.tag != "sparkline" {
				continue
			}
			line, err := splitXML(b.raw)
			if err != nil {
				return err
			}
			for _, key := range []string{"f", "sqref"} {
				raw := line.get(key)
				if raw == "" {
					continue
				}
				var old string
				if err := xml.Unmarshal([]byte(raw), &old); err != nil {
					return err
				}
				next := old
				if key == "f" {
					next, err = rewriteFormulaRefs(old, s.name, m)
				} else if local {
					next, err = rewriteSqref(old, m, true)
				}
				if err != nil {
					return err
				}
				if next == "" || next == "#REF!" {
					line.blocks = nil
					break
				}
				if next != old {
					line.put(key, setElementText(raw, escape(next)))
				}
			}
			if len(line.blocks) == 0 {
				lines.blocks[k].raw = ""
			} else {
				lines.blocks[k].raw = line.String()
			}
		}
		lines.blocks = deleteEmptyBlocks(lines.blocks)
		if len(lines.blocks) == 0 {
			groups.blocks[j].raw = ""
		} else {
			group.put("sparklines", lines.String())
			groups.blocks[j].raw = group.String()
		}
	}
	groups.blocks = deleteEmptyBlocks(groups.blocks)
	if len(groups.blocks) == 0 {
		root.blocks = slices.Delete(root.blocks, i, i+1)
	} else {
		ext.put("sparklineGroups", groups.String())
		root.blocks[i].raw = ext.String()
	}
	stage(func() { s.extras.sparkXML = root.String() })
	return nil
}
