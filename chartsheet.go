package openpyxl

import "fmt"

// AddChartSheet creates a dedicated chart tab backed by data in another worksheet.
// AddChartSheet 创建独立图表页，数据来自另一张工作表。
func (b *Workbook) AddChartSheet(name, source string, c Chart) (*Worksheet, error) {
	src, err := b.Sheet(source)
	if err != nil {
		return nil, err
	}
	if src.chartOnly {
		return nil, fmt.Errorf("a chart sheet cannot supply data")
	}
	tmp := Worksheet{name: src.name}
	if err := tmp.AddChart("A1", c); err != nil {
		return nil, err
	}
	dst, err := b.AddSheet(name)
	if err != nil {
		return nil, err
	}
	dst.chartOnly = true
	dst.extras.drawings = tmp.extras.drawings
	dst.extras.drawings[0].anchor = position{}
	return dst, nil
}

func (s *Worksheet) IsChartSheet() bool { return s.chartOnly }

func (s *Worksheet) gridError() error { return fmt.Errorf("%q is a chart sheet without cells", s.name) }

func (s *Worksheet) writeChartSheet(p parts, file string) error {
	raw := p[file]
	if raw == "" {
		raw = `<chartsheet xmlns="` + mainNS + `"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>`
	}
	d, err := splitXML(raw)
	if err != nil {
		return err
	}
	if err := s.writeView(&d); err != nil {
		return err
	}
	if err := s.writeDrawings(p, file, &d); err != nil {
		return err
	}
	p[file] = d.String()
	return nil
}
