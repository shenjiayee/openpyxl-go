package openpyxl

import (
	"fmt"
	"slices"
	"strconv"
	"strings"
)

// ConditionalFormat describes one rule. Multiple rules can share a range.
// ConditionalFormat 表示一条条件格式规则，多条规则可以共用同一区域。
type ConditionalFormat struct {
	Range, Type string
	Priority    int
	XML         string
}

func (s *Worksheet) formatDocument() (document, error) {
	if s.chartOnly {
		return document{}, s.gridError()
	}
	if s.file == "" {
		return document{}, nil
	}
	return splitXML(s.book.source[s.file])
}

// ConditionalFormats returns standard worksheet rules in document order.
// ConditionalFormats 按文档顺序返回当前工作表的标准条件格式规则。
func (s *Worksheet) ConditionalFormats() ([]ConditionalFormat, error) {
	d, err := s.formatDocument()
	if err != nil {
		return nil, err
	}
	s.appendFormats(&d)
	var out []ConditionalFormat
	for _, g := range d.blocks {
		if g.tag != "conditionalFormatting" {
			continue
		}
		group, err := splitXML(g.raw)
		if err != nil {
			return nil, err
		}
		for _, r := range group.blocks {
			if r.tag != "cfRule" {
				continue
			}
			priority, _ := strconv.Atoi(attr(r.raw, "priority"))
			out = append(out, ConditionalFormat{attr(g.raw, "sqref"), attr(r.raw, "type"), priority, r.raw})
		}
	}
	return out, nil
}

// ClearConditionalFormatting removes groups with exactly the specified sqref.
// ClearConditionalFormatting 删除 sqref 与指定区域完全匹配的规则组。
func (s *Worksheet) ClearConditionalFormatting(ref string) error {
	d, err := s.formatDocument()
	if err != nil {
		return err
	}
	normalize := func(v string) string { return strings.Join(strings.Fields(strings.ReplaceAll(v, "$", "")), " ") }
	ref = normalize(ref)
	if ref == "" {
		return fmt.Errorf("empty conditional formatting range")
	}
	matches := func(v string) bool { return strings.EqualFold(ref, normalize(v)) }
	before := len(d.blocks)
	d.blocks = slices.DeleteFunc(d.blocks, func(b xmlBlock) bool { return b.tag == "conditionalFormatting" && matches(attr(b.raw, "sqref")) })
	if len(d.blocks) != before {
		s.book.source[s.file] = d.String()
	}
	e := &s.extras
	e.scales = slices.DeleteFunc(e.scales, func(v ColorScale) bool { return matches(v.Range) })
	e.rules = slices.DeleteFunc(e.rules, func(v conditionalRule) bool { return matches(v.Range) })
	e.visuals = slices.DeleteFunc(e.visuals, func(v visualRule) bool { return matches(v.ref) })
	return nil
}
