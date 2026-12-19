package openpyxl

import (
	"fmt"
	"slices"
	"strings"
)

// SetChartTitle changes only the title of a chart, including on a chart sheet.
// An empty title suppresses Excel's automatically generated title.
// SetChartTitle 仅修改图表标题，也适用于独立图表页。传入空字符串可禁止 Excel 自动生成标题。
func (s *Worksheet) SetChartTitle(index int, title string) error {
	if index < 0 || !validText(title) {
		return fmt.Errorf("invalid chart index or title")
	}
	if file := s.extras.drawingFile; file != "" {
		d, err := splitXML(s.book.source[file])
		if err != nil {
			return err
		}
		for _, b := range d.blocks {
			id, kind, _, err := objectInfo(b.raw)
			if err != nil {
				return err
			}
			if id == "" {
				continue
			}
			if index > 0 {
				index--
				continue
			}
			if kind != "chart" {
				return fmt.Errorf("expected chart")
			}
			path, err := s.book.source.target(file, id)
			if err != nil {
				return err
			}
			updated, err := withChartTitle(s.book.source[path], title)
			if err != nil {
				return err
			}
			s.book.source[path] = updated
			return nil
		}
	}
	if index >= len(s.extras.drawings) || s.extras.drawings[index].format != "chart" {
		return fmt.Errorf("expected chart")
	}
	v := &s.extras.drawings[index]
	updated, err := withChartTitle(v.data, title)
	if err != nil {
		return err
	}
	v.data = updated
	return nil
}

func withChartTitle(raw, title string) (string, error) {
	root, err := splitXML(raw)
	if err != nil {
		return "", err
	}
	chart, err := splitXML(root.get("chart"))
	if err != nil {
		return "", err
	}
	chart.blocks = slices.DeleteFunc(chart.blocks, func(b xmlBlock) bool { return b.tag == "title" || b.tag == "autoTitleDeleted" })
	if title == "" {
		chart.blocks = slices.Insert(chart.blocks, 0, xmlBlock{"autoTitleDeleted", `<autoTitleDeleted xmlns="` + chartNS + `" val="1"/>`})
	} else {
		v := strings.Replace(chartTitle(title), "<title>", `<title xmlns="`+chartNS+`" xmlns:a="`+artNS+`">`, 1)
		chart.blocks = slices.Insert(chart.blocks, 0, xmlBlock{"title", v})
	}
	root.put("chart", chart.String())
	return root.String(), nil
}
