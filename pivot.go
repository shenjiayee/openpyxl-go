package openpyxl

import (
	"fmt"
	"maps"
	"math"
	"slices"
	"sort"
	"strconv"
	"strings"
)

// PivotTable groups text labels and sums numbers in an adjacent column.
// Source includes a header row. Destination is the top-left output cell.
// PivotTable 按文本标签分组，对相邻列的数值求和。Source 包含表头，Destination 指定输出区域的左上角。
type PivotTable struct{ Name, Source, Destination string }

// PivotOptions groups all but the last column. Use either Filters or
// Include for each field. Include accepts multiple labels per field.
// PivotOptions 使用最后一列之前的所有列分组。每个字段可选用 Filters 或 Include，后者支持多个标签。
type PivotOptions struct {
	Include   map[string][]string
	Aggregate string
	Filters   map[string]string
}

func (o PivotOptions) hidden(field, label string) bool {
	if wanted, ok := o.Filters[field]; ok {
		return wanted != label
	}
	labels, ok := o.Include[field]
	return ok && !slices.Contains(labels, label)
}

type pivotData struct {
	first            position
	headers          []string
	values           [][]string
	labels           [][]int
	totals           []float64
	total            float64
	records, caption string
	opts             PivotOptions
}
type accumulator struct {
	sum, min, max, product, mean, m2 float64
	n                                int
}

func (a *accumulator) add(n float64) {
	if a.n == 0 {
		a.product = 1
		a.min = n
		a.max = n
	}
	a.min = min(a.min, n)
	a.max = max(a.max, n)
	a.sum += n
	a.n++
	a.product *= n
	// 按 Welford 算法更新均值和离差平方和。第一个差值使用旧均值，
	// 第二个使用新均值，避免大数相减造成精度损失。
	// Welford's update uses the old mean for the first difference and the new
	// mean for the second. This avoids subtracting two large, nearly equal sums.
	delta := n - a.mean
	a.mean += delta / float64(a.n)
	a.m2 += delta * (n - a.mean)
}
func (a accumulator) result(op string) float64 {
	switch op {
	case "min":
		return a.min
	case "max":
		return a.max
	case "product":
		return a.product
	case "var", "stdDev", "varp", "stdDevp":
		div := a.n
		if !strings.HasSuffix(op, "p") {
			div--
		}
		if div == 0 {
			return math.NaN()
		}
		v := a.m2 / float64(div)
		if strings.HasPrefix(op, "stdDev") {
			return math.Sqrt(v)
		}
		return v
	case "count", "countNums":
		return float64(a.n)
	case "average":
		return a.sum / float64(a.n)
	}
	return a.sum
}

func (s *Worksheet) pivotData(v PivotTable) (pivotData, error) {
	opts, advanced := s.extras.pivotOptions[v.Name]
	if opts.Aggregate == "" {
		opts.Aggregate = "sum"
	}
	data := pivotData{opts: opts}
	area, err := parseRegion(v.Source)
	k := area.last.col - area.first.col
	if err != nil || k < 1 || !advanced && k != 1 || area.last.row <= area.first.row || !validOption(opts.Aggregate, "sum count average min max countNums product var varp stdDev stdDevp") {
		return data, fmt.Errorf("invalid pivot source or aggregate")
	}
	data.first, err = parseRef(v.Destination)
	if err != nil || data.first.col+k > maxCol || !validText(v.Name) || strings.TrimSpace(v.Name) == "" {
		return data, fmt.Errorf("invalid pivot destination or name")
	}
	seen := map[string]bool{}
	filters := maps.Clone(opts.Filters)
	if filters == nil {
		filters = map[string]string{}
	}
	for field, labels := range opts.Include {
		if _, ok := filters[field]; ok || len(labels) == 0 {
			return data, fmt.Errorf("invalid or conflicting pivot filter %q", field)
		}
		filters[field] = ""
	}
	indices := make([]map[string]int, k)
	data.values = make([][]string, k)
	for i := 0; i <= k; i++ {
		title, ok := s.cells[position{area.first.row, area.first.col + i}].Value.(string)
		if !ok || title == "" || seen[strings.ToLower(title)] {
			return data, fmt.Errorf("expected unique text headers")
		}
		seen[strings.ToLower(title)] = true
		data.headers = append(data.headers, title)
		if i < k {
			indices[i] = map[string]int{}
			delete(filters, title)
		}
	}
	if len(filters) > 0 {
		return data, fmt.Errorf("unknown pivot filter")
	}
	data.caption = strings.ToUpper(opts.Aggregate[:1]) + opts.Aggregate[1:] + " of " + data.headers[k]
	groups := map[string]*accumulator{}
	var records strings.Builder
	var total accumulator
	for row := area.first.row + 1; row <= area.last.row; row++ {
		records.WriteString("<r>")
		key := make([]int, k)
		include := true
		for i := 0; i < k; i++ {
			c := s.cells[position{row, area.first.col + i}]
			label, ok := c.Value.(string)
			if !ok || c.DataType != "s" || label == "" {
				return data, fmt.Errorf("expected text label at row %d", row)
			}
			if opts.hidden(data.headers[i], label) {
				include = false
			}
			index, ok := indices[i][label]
			if !ok {
				index = len(indices[i])
				indices[i][label] = index
				data.values[i] = append(data.values[i], label)
			}
			key[i] = index
			fmt.Fprintf(&records, `<x v="%d"/>`, index)
		}
		num, ok := s.cells[position{row, area.last.col}].Value.(float64)
		if !ok {
			return data, fmt.Errorf("expected number at row %d", row)
		}
		fmt.Fprintf(&records, `<n v="%s"/></r>`, strconv.FormatFloat(num, 'g', -1, 64))
		if !include {
			continue
		}
		id := fmt.Sprint(key)
		if groups[id] == nil {
			groups[id] = &accumulator{}
			data.labels = append(data.labels, key)
		}
		groups[id].add(num)
		total.add(num)
	}
	if total.n == 0 {
		return data, fmt.Errorf("no rows match pivot filters")
	}
	sort.SliceStable(data.labels, func(i, j int) bool {
		for h, v := range data.labels[i] {
			if v != data.labels[j][h] {
				return v < data.labels[j][h]
			}
		}
		return false
	})
	for _, key := range data.labels {
		x := groups[fmt.Sprint(key)].result(opts.Aggregate)
		if !finite(x) {
			return data, fmt.Errorf("undefined or overflowing pivot aggregate")
		}
		data.totals = append(data.totals, x)
	}
	data.total = total.result(opts.Aggregate)
	if !finite(data.total) || data.first.row+len(groups)+1 > maxRow {
		return data, fmt.Errorf("pivot exceeds worksheet or numeric limits")
	}
	data.records = records.String()
	return data, nil
}

func (s *Worksheet) AddPivotWithOptions(v PivotTable, opts PivotOptions) error {
	if s.extras.pivotOptions == nil {
		s.extras.pivotOptions = map[string]PivotOptions{}
	}
	if _, ok := s.extras.pivotOptions[v.Name]; ok {
		return fmt.Errorf("duplicate pivot")
	}
	opts.Filters = maps.Clone(opts.Filters)
	opts.Include = maps.Clone(opts.Include)
	for field, labels := range opts.Include {
		opts.Include[field] = slices.Clone(labels)
	}
	s.extras.pivotOptions[v.Name] = opts
	if err := s.AddPivotTable(v); err != nil {
		delete(s.extras.pivotOptions, v.Name)
		return err
	}
	return nil
}

func (s *Worksheet) AddPivotTable(v PivotTable) error {
	if s.chartOnly {
		return s.gridError()
	}
	for _, sheet := range s.book.sheets {
		for _, file := range sheet.extras.pivotFiles {
			if strings.EqualFold(attr(s.book.source[file], "name"), v.Name) {
				return fmt.Errorf("duplicate pivot name")
			}
		}
		for _, existing := range sheet.extras.pivots {
			if strings.EqualFold(existing.Name, v.Name) {
				return fmt.Errorf("duplicate pivot name")
			}
		}
	}
	return s.addPivot(v)
}
func (s *Worksheet) addPivot(v PivotTable) error {
	data, err := s.pivotData(v)
	if err != nil {
		return err
	}
	for i := 0; i < len(data.labels)+2; i++ {
		for j := range data.headers {
			p := position{data.first.row + i, data.first.col + j}
			if s.cells[p].Value != nil || s.covered(p) {
				return fmt.Errorf("pivot destination %s occupied", p)
			}
			for _, m := range s.merges {
				if m.contains(p) {
					return fmt.Errorf("pivot destination %s merged", p)
				}
			}
		}
	}
	put := func(row, col int, c Cell) {
		p := position{data.first.row + row, data.first.col + col}
		s.touch(p)
		s.put(p, c)
	}
	k := len(data.headers) - 1
	for j, title := range data.headers[:k] {
		put(0, j, Cell{"s", title})
	}
	put(0, k, Cell{"s", data.caption})
	for i, row := range data.labels {
		for j, index := range row {
			put(i+1, j, Cell{"s", data.values[j][index]})
		}
		put(i+1, k, Cell{"n", data.totals[i]})
	}
	put(len(data.labels)+1, 0, Cell{"s", "Grand Total"})
	put(len(data.labels)+1, k, Cell{"n", data.total})
	s.pivotAreas = append(s.pivotAreas, region{data.first, position{data.first.row + len(data.labels) + 1, data.first.col + k}})
	s.extras.pivots = append(s.extras.pivots, v)
	return nil
}

func (s *Worksheet) writePivots(p parts, bookFile string, book *document, file string) error {
	for _, v := range s.extras.pivots {
		data, err := s.pivotData(v)
		if err != nil {
			return err
		}
		cache := p.allocate("xl/pivotCache/pivotCacheDefinition", ".xml")
		table := p.allocate("xl/pivotTables/pivotTable", ".xml")
		records := p.allocate("xl/pivotCache/pivotCacheRecords", ".xml")
		for _, part := range []struct{ name, kind string }{{cache, "pivotCacheDefinition"}, {table, "pivotTable"}, {records, "pivotCacheRecords"}} {
			if err := p.override(part.name, spreadsheetType+part.kind+"+xml"); err != nil {
				return err
			}
		}
		cacheRef, err := p.link(bookFile, cache, "pivotCacheDefinition")
		if err != nil {
			return err
		}
		if _, err := p.link(file, table, "pivotTable"); err != nil {
			return err
		}
		if _, err := p.link(table, cache, "pivotCacheDefinition"); err != nil {
			return err
		}
		recordsRef, err := p.link(cache, records, "pivotCacheRecords")
		if err != nil {
			return err
		}
		src := book.get("pivotCaches")
		if src == "" {
			src = "<pivotCaches/>"
		}
		caches, err := splitXML(src)
		if err != nil {
			return err
		}
		id := 1
		for _, block := range caches.blocks {
			n, _ := strconv.Atoi(attr(block.raw, "cacheId"))
			id = max(id, n+1)
		}
		caches.blocks = append(caches.blocks, xmlBlock{"pivotCache", fmt.Sprintf(`<pivotCache xmlns:r="%s" cacheId="%d" r:id="%s"/>`, relNS, id, cacheRef)})
		book.put("pivotCaches", caches.String())
		book.order("fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst")
		var fields, cacheFields, axes, rows strings.Builder
		k := len(data.headers) - 1
		for col, values := range data.values {
			var shared, items strings.Builder
			for j, label := range values {
				fmt.Fprintf(&shared, `<s v="%s"/>`, escape(label))

				fmt.Fprintf(&items, `<item x="%d" h="%t"/>`, j, data.opts.hidden(data.headers[col], label))
			}
			fmt.Fprintf(&cacheFields, `<cacheField name="%s"><sharedItems count="%d">%s</sharedItems></cacheField>`, escape(data.headers[col]), len(values), shared.String())
			fmt.Fprintf(&fields, `<pivotField axis="axisRow" showAll="0" compact="0" outline="0" defaultSubtotal="0"><items count="%d">%s</items></pivotField>`, len(values), items.String())
			fmt.Fprintf(&axes, `<field x="%d"/>`, col)
		}
		for _, row := range data.labels {
			rows.WriteString("<i>")
			for _, idx := range row {
				fmt.Fprintf(&rows, `<x v="%d"/>`, idx)
			}
			rows.WriteString("</i>")
		}
		area, _ := parseRegion(v.Source)
		count := area.last.row - area.first.row
		p[records] = fmt.Sprintf(`<pivotCacheRecords xmlns="%s" count="%d">%s</pivotCacheRecords>`, mainNS, count, data.records)
		p[cache] = fmt.Sprintf(`<pivotCacheDefinition xmlns="%s" xmlns:r="%s" r:id="%s" refreshOnLoad="1" recordCount="%d"><cacheSource type="worksheet"><worksheetSource ref="%s" sheet="%s"/></cacheSource><cacheFields count="%d">%s<cacheField name="%s"><sharedItems containsString="0" containsNumber="1" containsSemiMixedTypes="0"/></cacheField></cacheFields></pivotCacheDefinition>`, mainNS, relNS, recordsRef, count, v.Source, escape(s.name), k+1, cacheFields.String(), escape(data.headers[k]))
		last := position{data.first.row + len(data.labels) + 1, data.first.col + k}
		p[table] = fmt.Sprintf(`<pivotTableDefinition xmlns="%s" name="%s" cacheId="%d" dataCaption="Values" compact="0" compactData="0" updatedVersion="6" createdVersion="6" minRefreshableVersion="3"><location ref="%s:%s" firstHeaderRow="1" firstDataRow="1" firstDataCol="%d"/><pivotFields count="%d">%s<pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="%d">%s</rowFields><rowItems count="%d">%s<i t="grand"><x/></i></rowItems><colItems count="1"><i t="data"><x/></i></colItems><dataFields count="1"><dataField name="%s" fld="%d" subtotal="%s"/></dataFields></pivotTableDefinition>`, mainNS, escape(v.Name), id, data.first, last, k, k+1, fields.String(), k, axes.String(), len(data.labels)+1, rows.String(), escape(data.caption), k, data.opts.Aggregate)
	}
	return nil
}

// Rebuild derived values on a private copy in case source cells changed after AddPivotTable.
// 添加透视表后源数据可能改变，因此导出时在独立副本中重新计算派生值。
func (s *Worksheet) forExport() (*Worksheet, error) {
	if len(s.pivotAreas) == 0 {
		return s, nil
	}
	// 源数据可能在创建透视表后变化。清除副本中的旧输出并重新分组，
	// 避免保存失败或重复保存时改动调用方持有的单元格。
	// Source values may have changed since pivot creation. Clear and recompute
	// output on a copy so failed or repeated exports leave caller-visible cells intact.
	out := *s
	out.cells = maps.Clone(s.cells)
	out.changed = maps.Clone(s.changed)
	out.extras.pivots = nil
	out.pivotAreas = nil
	for _, r := range s.pivotAreas {
		for i := r.first.row; i <= r.last.row; i++ {
			for j := r.first.col; j <= r.last.col; j++ {
				delete(out.cells, position{i, j})
			}
		}
	}
	for _, v := range s.extras.pivots {
		if err := out.addPivot(v); err != nil {
			return nil, err
		}
	}
	return &out, nil
}
