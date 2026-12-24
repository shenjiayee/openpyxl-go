package openpyxl

import (
	"encoding/xml"
	"fmt"
	"maps"
	"slices"
	"strings"
)

// PivotLayout reads the row, column, filter and measure settings of a tabular pivot.
// PivotLayout 读取表格型透视表的行、列、筛选和度量配置。
func (s *Worksheet) PivotLayout(name string) (PivotOptions, error) {
	for _, v := range s.extras.pivots {
		if strings.EqualFold(v.Name, name) {
			return clonePivotOptions(s.extras.pivotOptions[v.Name]), nil
		}
	}
	var opts PivotOptions
	list, err := s.PivotTables()
	if err != nil {
		return opts, err
	}
	for _, v := range list {
		if strings.EqualFold(v.Name, name) && !strings.EqualFold(v.SourceSheet, s.name) {
			opts.SourceSheet = v.SourceSheet
		}
	}
	for _, file := range s.extras.pivotFiles {
		raw := s.book.source[file]
		if !strings.EqualFold(attr(raw, "name"), name) {
			continue
		}
		info, err := s.book.pivotInfo(name)
		if err != nil {
			return opts, err
		}
		type axis struct {
			X int `xml:"x,attr"`
		}
		var d struct {
			Rows   []axis `xml:"rowFields>field"`
			Cols   []axis `xml:"colFields>field"`
			Fields []struct {
				Subtotal bool `xml:"defaultSubtotal,attr"`
				Items    []struct {
					Index  *int `xml:"x,attr"`
					Hidden bool `xml:"h,attr"`
				} `xml:"items>item"`
			} `xml:"pivotFields>pivotField"`
			Data []struct {
				Field int    `xml:"fld,attr"`
				Op    string `xml:"subtotal,attr"`
				Name  string `xml:"name,attr"`
			} `xml:"dataFields>dataField"`
		}
		if err := xml.Unmarshal([]byte(raw), &d); err != nil {
			return opts, err
		}
		valid := func(i int) bool { return i >= 0 && i < len(info.headers) }
		opts.Rows = []string{}
		opts.Columns = []string{}
		for _, r := range d.Rows {
			if r.X == -2 {
				continue
			}
			if !valid(r.X) {
				return opts, fmt.Errorf("invalid pivot row")
			}
			opts.Rows = append(opts.Rows, info.headers[r.X])
			if r.X < len(d.Fields) && d.Fields[r.X].Subtotal {
				opts.RowSubtotals = true
			}
		}
		for _, c := range d.Cols {
			if c.X == -2 {
				continue
			}
			if !valid(c.X) {
				return opts, fmt.Errorf("invalid pivot column")
			}
			opts.Columns = append(opts.Columns, info.headers[c.X])
			if c.X < len(d.Fields) && d.Fields[c.X].Subtotal {
				opts.ColumnSubtotals = true
			}
		}
		opts.RowSubtotals = opts.RowSubtotals && len(opts.Rows) > 1
		opts.ColumnSubtotals = opts.ColumnSubtotals && len(opts.Columns) > 1
		for _, m := range d.Data {
			if !valid(m.Field) {
				return opts, fmt.Errorf("invalid pivot measure")
			}
			opts.Measures = append(opts.Measures, PivotMeasure{info.headers[m.Field], m.Op, m.Name})
		}
		opts.Include = map[string][]string{}
		for i, f := range d.Fields {
			if !valid(i) {
				return opts, fmt.Errorf("invalid pivot field")
			}
			labels := slices.Clone(info.shared[i])
			for _, item := range f.Items {
				if item.Hidden && item.Index != nil && *item.Index >= 0 && *item.Index < len(labels) {
					labels[*item.Index] = ""
				}
			}
			selected := slices.DeleteFunc(labels, func(v string) bool { return v == "" })
			if len(selected) < len(info.shared[i]) {
				opts.Include[info.headers[i]] = selected
			}
		}
		return opts, nil
	}
	return opts, fmt.Errorf("unknown pivot %q", name)
}

// SetPivotLayout rebuilds a worksheet-backed pivot and its linked slicers atomically.
// SetPivotLayout 重建工作表数据源的透视表和关联切片器，失败时撤销全部修改。
func (s *Worksheet) SetPivotLayout(name string, opts PivotOptions) error {
	list, err := s.PivotTables()
	if err != nil {
		return err
	}
	idx := slices.IndexFunc(list, func(v PivotInfo) bool { return strings.EqualFold(v.Name, name) })
	if idx < 0 {
		return fmt.Errorf("unknown pivot %q", name)
	}
	v := list[idx]
	if opts.SourceSheet == "" {
		opts.SourceSheet = v.SourceSheet
	}
	if opts.SourceSheet == "" {
		return fmt.Errorf("missing pivot worksheet source")
	}
	var old region
	if idx < len(s.extras.pivotFiles) {
		d, err := splitXML(s.book.source[s.extras.pivotFiles[idx]])
		if err != nil {
			return err
		}
		old, err = cellRegion(attr(d.get("location"), "ref"))
		if err != nil {
			return err
		}
	} else {
		old = s.pivotAreas[idx-len(s.extras.pivotFiles)]
	}
	source, err := cellRegion(v.Source)
	if err != nil || strings.EqualFold(opts.SourceSheet, s.name) && old.overlaps(source) {
		return fmt.Errorf("invalid or overlapping pivot source")
	}
	// Stage edits on a copy so failed validation cannot detach existing caches.
	// 在副本上完成校验，防止失败时移除已有缓存。
	b := *s.book
	b.sheets = make([]*Worksheet, len(s.book.sheets))
	var dst *Worksheet
	for i, orig := range s.book.sheets {
		tmp := *orig
		tmp.book = &b
		tmp.extras.slicers = slices.Clone(orig.extras.slicers)
		b.sheets[i] = &tmp
		if orig == s {
			dst = &tmp
		}
	}
	if dst == nil {
		return fmt.Errorf("worksheet is detached")
	}
	dst.cells = maps.Clone(s.cells)
	dst.changed = maps.Clone(s.changed)
	dst.rich = maps.Clone(s.rich)
	dst.pivotAreas = slices.Clone(s.pivotAreas)
	dst.extras.pivotFiles = slices.Clone(s.extras.pivotFiles)
	dst.extras.pivots = slices.Clone(s.extras.pivots)
	dst.extras.pivotOptions = maps.Clone(s.extras.pivotOptions)
	linked := map[*Worksheet][]Slicer{}
	for _, sh := range b.sheets {
		controls, err := sh.Slicers()
		if err != nil {
			return err
		}
		for _, c := range controls {
			if strings.EqualFold(c.Pivot, name) {
				c.Selected = nil
				linked[sh] = append(linked[sh], c)
				if err := sh.DeleteSlicer(c.Name); err != nil {
					return err
				}
			}
		}
	}
	if err := dst.DeletePivotTable(name); err != nil {
		return err
	}
	for p := range dst.cells {
		if old.contains(p) {
			delete(dst.cells, p)
			delete(dst.rich, p)
			dst.touch(p)
		}
	}
	dst.recalculateSize()
	if err := dst.AddPivotWithOptions(PivotTable{v.Name, v.Source, v.Destination}, opts); err != nil {
		return err
	}
	for sh, controls := range linked {
		for _, c := range controls {
			if err := sh.AddSlicer(c); err != nil {
				return err
			}
		}
	}
	original := s.book
	original.source = b.source
	for i, sh := range original.sheets {
		sh.extras.slicers = b.sheets[i].extras.slicers
	}
	dst.book = original
	*s = *dst
	return nil
}

// SetSlicerSelection applies a label filter. An empty list clears it.
// SetSlicerSelection 按标签筛选，空列表清除对应字段的筛选。
func (s *Worksheet) SetSlicerSelection(name string, labels []string) error {
	controls, err := s.Slicers()
	if err != nil {
		return err
	}
	for _, c := range controls {
		if !strings.EqualFold(c.Name, name) {
			continue
		}
		info, err := s.book.pivotInfo(c.Pivot)
		if err != nil {
			return err
		}
		field := slices.Index(info.headers, c.Field)
		if field < 0 {
			return fmt.Errorf("unknown field")
		}
		for _, label := range labels {
			if !slices.Contains(info.shared[field], label) {
				return fmt.Errorf("unknown label %q", label)
			}
		}
		opts, err := info.sheet.PivotLayout(c.Pivot)
		if err != nil {
			return err
		}
		delete(opts.Filters, c.Field)
		delete(opts.Include, c.Field)
		if len(labels) > 0 {
			if opts.Include == nil {
				opts.Include = map[string][]string{}
			}
			opts.Include[c.Field] = slices.Clone(labels)
		}
		return info.sheet.SetPivotLayout(c.Pivot, opts)
	}
	return fmt.Errorf("unknown slicer %q", name)
}

// AddPivotFromWorkbook copies a range of values into a hidden sheet and creates
// a pivot on that snapshot. Load formula sources with DataOnly for cached values.
// AddPivotFromWorkbook 将外部区域的值复制到隐藏页并据此创建透视表。
// 公式源请用 DataOnly 加载缓存值。
func (s *Worksheet) AddPivotFromWorkbook(v PivotTable, opts PivotOptions, src *Worksheet, snapshot string) error {
	if src == nil || src.chartOnly || s.chartOnly {
		return fmt.Errorf("expected worksheets")
	}
	area, err := parseRegion(v.Source)
	if err != nil {
		return err
	}
	if err := s.book.checkName(snapshot, nil); err != nil {
		return err
	}
	temp := NewWorkbook()
	copySheet, err := temp.AddSheet(snapshot)
	if err != nil {
		return err
	}
	for p, c := range src.cells {
		if !area.contains(p) {
			continue
		}
		if c.DataType == "f" {
			return fmt.Errorf("load cached pivot values at %s", p)
		}
		copySheet.put(p, c)
	}
	copySheet.book = s.book
	copySheet.state = "hidden"
	opts.SourceSheet = snapshot
	before := s.book.sheets
	s.book.sheets = append(before, copySheet)
	if err := s.AddPivotWithOptions(v, opts); err != nil {
		s.book.sheets = before
		return err
	}
	s.book.reordered = true
	return nil
}
