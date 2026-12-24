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

// PivotTable groups text labels and evaluates numeric columns.
// Source includes a header row. Destination is the top-left output cell.
// PivotTable 按文本标签分组并计算数值列。Source 包含表头，Destination 指定输出区域的左上角。
type PivotTable struct{ Name, Source, Destination string }

// PivotMeasure selects a numeric source field for one pivot value column.
// Aggregate defaults to PivotOptions.Aggregate, then "sum". Name defaults to
// "<Aggregate> of <field>". The same field can appear with different aggregates.
// PivotMeasure 选择一个数值源字段作为一个透视值列。Aggregate 默认使用 PivotOptions.Aggregate，再默认 sum。
// Name 默认 "<聚合> of <字段>"。同一字段可以使用不同聚合方式重复出现。
type PivotMeasure struct {
	Field, Aggregate, Name string
}

// PivotOptions configures grouping, filtering and measures. Rows and Columns
// select dimension fields; when both are nil, all dimension fields become row
// fields. A nil Rows slice with explicit Columns uses the remaining dimension
// fields as rows. Dimension fields not placed in Rows or Columns are stored in
// the cache but not displayed. Use either Filters or Include for each field.
// Include accepts multiple labels per field.
// PivotOptions 配置分组、筛选和度量值。Rows 和 Columns 选择维度字段；两者均为 nil 时所有维度字段作为行字段。
// Rows 为 nil 且显式指定 Columns 时，其余维度字段作为行字段。未放入 Rows 或 Columns 的维度字段保存在缓存中但不显示。
// 每个字段可选用 Filters 或 Include，后者支持多个标签。
type PivotOptions struct {
	// SourceSheet selects another worksheet in this workbook. Empty uses the destination sheet.
	// SourceSheet 指定同一工作簿内的数据源工作表，留空使用目标工作表。
	SourceSheet string
	// ColumnSubtotals adds a subtotal after each nested column group.
	// ColumnSubtotals 在每个嵌套列组之后添加小计。
	ColumnSubtotals bool
	// RowSubtotals adds a subtotal after each nested row group.
	// RowSubtotals 在各层行组末尾添加小计。
	RowSubtotals bool
	Include      map[string][]string
	Aggregate    string
	Filters      map[string]string
	Rows         []string
	Columns      []string
	Measures     []PivotMeasure
}

func (o PivotOptions) hidden(field, label string) bool {
	if wanted, ok := o.Filters[field]; ok {
		return wanted != label
	}
	labels, ok := o.Include[field]
	return ok && !slices.Contains(labels, label)
}

type measureSpec struct {
	field              int
	aggregate, caption string
}

type placedCell struct {
	row, col int
	cell     Cell
}

type pivotData struct {
	first     position
	headers   []string
	shared    [][]string
	isMeasure []bool
	isText    []bool
	rowFields []int
	colFields []int
	measures  []measureSpec
	rowKeys   [][]int
	colKeys   [][]int
	opt       PivotOptions
	records   string
	recordNum int
	cells     []placedCell
	width     int
	height    int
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

// HasDataModel reports whether the package contains Power Pivot model parts.
// HasDataModel 返回工作簿包中是否包含 Power Pivot 数据模型部件。

func (b *Workbook) HasDataModel() bool {
	if b.modelData != "" {
		return true
	}
	for name := range b.source {
		if strings.HasPrefix(name, "xl/model/") {
			return true
		}
	}
	return false
}

const aggregates = "sum count average min max countNums product var varp stdDev stdDevp"

func aggregateCaption(op, field string) string {
	return strings.ToUpper(op[:1]) + op[1:] + " of " + field
}

func compareIndex(a, b []int) int {
	for i := range a {
		if a[i] != b[i] {
			if a[i] < b[i] {
				return -1
			}
			return 1
		}
	}
	return 0
}

func clonePivotOptions(opts PivotOptions) PivotOptions {
	out := opts
	out.Filters = maps.Clone(opts.Filters)
	out.Include = maps.Clone(opts.Include)
	for field, labels := range out.Include {
		out.Include[field] = slices.Clone(labels)
	}
	if opts.Rows != nil {
		out.Rows = append([]string{}, opts.Rows...)
	}
	if opts.Columns != nil {
		out.Columns = append([]string{}, opts.Columns...)
	}
	if opts.Measures != nil {
		out.Measures = append([]PivotMeasure(nil), opts.Measures...)
	}
	return out
}

func (s *Worksheet) pivotData(v PivotTable) (pivotData, error) {
	opts, _ := s.extras.pivotOptions[v.Name]
	opts = clonePivotOptions(opts)
	if opts.Aggregate == "" {
		opts.Aggregate = "sum"
	}
	if !validOption(opts.Aggregate, aggregates) {
		return pivotData{}, fmt.Errorf("invalid pivot aggregate")
	}
	src := s
	if opts.SourceSheet != "" && !strings.EqualFold(opts.SourceSheet, s.name) {
		var err error
		src, err = s.book.Sheet(opts.SourceSheet)
		if err != nil || src.chartOnly {
			return pivotData{}, fmt.Errorf("invalid pivot source sheet %q", opts.SourceSheet)
		}
	}
	opts.SourceSheet = src.name
	data := pivotData{opt: opts}
	area, err := parseRegion(v.Source)
	if err != nil || area.last.row <= area.first.row || area.last.col <= area.first.col {
		return data, fmt.Errorf("invalid pivot source or aggregate")
	}
	data.first, err = parseRef(v.Destination)
	if err != nil || !validText(v.Name) || strings.TrimSpace(v.Name) == "" {
		return data, fmt.Errorf("invalid pivot destination or name")
	}
	nFields := area.last.col - area.first.col + 1
	data.headers = make([]string, nFields)
	data.shared = make([][]string, nFields)
	data.isMeasure = make([]bool, nFields)
	headerIdx := map[string]int{}
	for i := 0; i < nFields; i++ {
		p := position{area.first.row, area.first.col + i}
		c := src.cells[p]
		title, ok := c.Value.(string)
		if !ok || c.DataType != "s" || title == "" {
			return data, fmt.Errorf("expected unique text headers")
		}
		key := strings.ToLower(title)
		if _, dup := headerIdx[key]; dup {
			return data, fmt.Errorf("expected unique text headers")
		}
		headerIdx[key] = i + 1
		data.headers[i] = title
	}
	lookup := func(name string) (int, bool) {
		idx, ok := headerIdx[strings.ToLower(name)]
		return idx - 1, ok
	}
	var measures []measureSpec
	if len(opts.Measures) == 0 {
		field := nFields - 1
		data.isMeasure[field] = true
		measures = append(measures, measureSpec{field, opts.Aggregate, aggregateCaption(opts.Aggregate, data.headers[field])})
	} else {
		captions := map[string]bool{}
		for _, m := range opts.Measures {
			idx, ok := lookup(m.Field)
			if !ok {
				return data, fmt.Errorf("unknown pivot measure field %q", m.Field)
			}
			agg := m.Aggregate
			if agg == "" {
				agg = opts.Aggregate
			}
			if !validOption(agg, aggregates) {
				return data, fmt.Errorf("invalid pivot aggregate %q", agg)
			}
			caption := m.Name
			if caption == "" {
				caption = aggregateCaption(agg, data.headers[idx])
			}
			if strings.TrimSpace(caption) == "" || !validText(caption) || captions[strings.ToLower(caption)] {
				return data, fmt.Errorf("duplicate or invalid pivot measure name %q", caption)
			}
			captions[strings.ToLower(caption)] = true
			data.isMeasure[idx] = true
			measures = append(measures, measureSpec{idx, agg, caption})
		}
	}
	data.measures = measures
	// Classify fields and collect source rows. Numeric fields not selected as
	// measures stay in the cache as numbers and cannot be layout dimensions.
	fieldType := make([]int, nFields)
	data.isText = make([]bool, nFields)
	for j := range fieldType {
		if data.isMeasure[j] {
			fieldType[j] = 2
		}
	}
	type rawRow struct{ vals []any }
	rawRows := make([]rawRow, 0, area.last.row-area.first.row)
	for row := area.first.row + 1; row <= area.last.row; row++ {
		vals := make([]any, nFields)
		for j := 0; j < nFields; j++ {
			c := src.cells[position{row, area.first.col + j}]
			if data.isMeasure[j] {
				num, ok := c.Value.(float64)
				if !ok || !finite(num) {
					return data, fmt.Errorf("expected number at row %d", row)
				}
				vals[j] = num
				continue
			}
			if label, ok := c.Value.(string); ok && c.DataType == "s" && label != "" {
				if fieldType[j] == 2 {
					return data, fmt.Errorf("mixed field types at row %d", row)
				}
				fieldType[j] = 1
				vals[j] = label
				continue
			}
			if num, ok := c.Value.(float64); ok && finite(num) {
				if fieldType[j] == 1 {
					return data, fmt.Errorf("mixed field types at row %d", row)
				}
				fieldType[j] = 2
				vals[j] = num
				continue
			}
			return data, fmt.Errorf("expected text label or number at row %d", row)
		}
		rawRows = append(rawRows, rawRow{vals})
	}
	for j := range data.isText {
		data.isText[j] = fieldType[j] == 1
	}
	var dims []int
	for i := range data.headers {
		if !data.isMeasure[i] && data.isText[i] {
			dims = append(dims, i)
		}
	}
	if len(dims) == 0 {
		return data, fmt.Errorf("pivot needs a dimension field")
	}
	used := map[int]bool{}
	parseFields := func(names []string) ([]int, error) {
		var out []int
		for _, name := range names {
			idx, ok := lookup(name)
			if !ok {
				return nil, fmt.Errorf("unknown pivot field %q", name)
			}
			if data.isMeasure[idx] {
				return nil, fmt.Errorf("pivot field %q is a measure", name)
			}
			if !data.isText[idx] {
				return nil, fmt.Errorf("pivot field %q is not a text dimension", name)
			}
			if used[idx] {
				return nil, fmt.Errorf("duplicate pivot field %q", name)
			}
			used[idx] = true
			out = append(out, idx)
		}
		return out, nil
	}
	cols, err := parseFields(opts.Columns)
	if err != nil {
		return data, err
	}
	var rows []int
	switch {
	case opts.Rows == nil && opts.Columns == nil:
		rows = append(rows, dims...)
	case opts.Rows == nil:
		for _, j := range dims {
			if !used[j] {
				rows = append(rows, j)
			}
		}
	default:
		rows, err = parseFields(opts.Rows)
		if err != nil {
			return data, err
		}
	}
	if len(rows) == 0 {
		return data, fmt.Errorf("pivot needs at least one row field")
	}
	data.rowFields, data.colFields = rows, cols

	filters := map[string]string{}
	include := map[string][]string{}
	canonical := func(field string) (string, error) {
		idx, ok := lookup(field)
		if !ok {
			return "", fmt.Errorf("unknown pivot filter %q", field)
		}
		if data.isMeasure[idx] {
			return "", fmt.Errorf("pivot filter %q is a measure", field)
		}
		if !data.isText[idx] {
			return "", fmt.Errorf("pivot filter %q is not a text dimension", field)
		}
		return data.headers[idx], nil
	}
	for field, wanted := range opts.Filters {
		name, err := canonical(field)
		if err != nil {
			return data, err
		}
		if _, ok := filters[name]; ok || !validText(wanted) {
			return data, fmt.Errorf("invalid or conflicting pivot filter %q", field)
		}
		filters[name] = wanted
	}
	for field, labels := range opts.Include {
		name, err := canonical(field)
		if err != nil {
			return data, err
		}
		if _, ok := filters[name]; ok || len(labels) == 0 {
			return data, fmt.Errorf("invalid or conflicting pivot filter %q", field)
		}
		for _, label := range labels {
			if !validText(label) {
				return data, fmt.Errorf("invalid pivot filter label")
			}
		}
		include[name] = append([]string(nil), labels...)
	}
	data.opt.Filters, data.opt.Include = filters, include

	type sourceRow struct {
		labelIdx []int
		numbers  []float64
	}
	labelIndex := make([]map[string]int, nFields)
	var rowsData []sourceRow
	for _, raw := range rawRows {
		rd := sourceRow{labelIdx: make([]int, nFields), numbers: make([]float64, nFields)}
		for j := 0; j < nFields; j++ {
			if !data.isText[j] {
				rd.numbers[j] = raw.vals[j].(float64)
				continue
			}
			label := raw.vals[j].(string)
			if labelIndex[j] == nil {
				labelIndex[j] = map[string]int{}
			}
			idx, ok := labelIndex[j][label]
			if !ok {
				idx = len(data.shared[j])
				labelIndex[j][label] = idx
				data.shared[j] = append(data.shared[j], label)
			}
			rd.labelIdx[j] = idx
		}
		rowsData = append(rowsData, rd)
	}
	var records strings.Builder
	for _, rd := range rowsData {
		records.WriteString("<r>")
		for j := 0; j < nFields; j++ {
			if !data.isText[j] {
				fmt.Fprintf(&records, `<n v="%s"/>`, strconv.FormatFloat(rd.numbers[j], 'g', -1, 64))
			} else {
				fmt.Fprintf(&records, `<x v="%d"/>`, rd.labelIdx[j])
			}
		}
		records.WriteString("</r>")
	}
	data.records, data.recordNum = records.String(), len(rowsData)

	keyString := func(idx []int) string {
		var b strings.Builder
		for i, v := range idx {
			if i > 0 {
				b.WriteByte(',')
			}
			b.WriteString(strconv.Itoa(v))
		}
		return b.String()
	}
	type rowGroup struct {
		idx   []int
		cells map[string][]accumulator
	}
	rowGroups := map[string]*rowGroup{}
	colGroups := map[string][]int{}
	colTotals := map[string][]accumulator{}
	if opts.RowSubtotals && len(rows) < 2 {
		return data, fmt.Errorf("row subtotals require two or more row fields")
	}
	if opts.ColumnSubtotals && len(cols) < 2 {
		return data, fmt.Errorf("subtotals need at least two column fields")
	}
	for _, rd := range rowsData {
		includeRow := true
		for j := 0; j < nFields; j++ {
			if data.isText[j] && data.opt.hidden(data.headers[j], data.shared[j][rd.labelIdx[j]]) {
				includeRow = false
				break
			}
		}
		if !includeRow {
			continue
		}
		rk := make([]int, len(rows))
		for i, f := range rows {
			rk[i] = rd.labelIdx[f]
		}
		ck := make([]int, len(cols))
		for i, f := range cols {
			ck[i] = rd.labelIdx[f]
		}
		startDepth := len(rk)
		if opts.RowSubtotals {
			startDepth = 1
		}
		for rowDepth := startDepth; rowDepth <= len(rk); rowDepth++ {
			rks := keyString(rk[:rowDepth])
			group := rowGroups[rks]
			if group == nil {
				group = &rowGroup{idx: rk[:rowDepth], cells: map[string][]accumulator{}}
				rowGroups[rks] = group
			}
			// Aggregate original observations for every prefix, including weighted means.
			// 各层小计直接汇总原始记录，避免对分组均值再次取平均。
			firstDepth := len(ck)
			if opts.ColumnSubtotals {
				firstDepth = 1
			}
			for depth := firstDepth; depth <= len(ck); depth++ {
				cks := keyString(ck[:depth])
				if _, ok := colGroups[cks]; !ok {
					colGroups[cks] = ck[:depth]
					colTotals[cks] = make([]accumulator, len(measures))
				}
				acc := group.cells[cks]
				if acc == nil {
					acc = make([]accumulator, len(measures))
					group.cells[cks] = acc
				}
				for mi, m := range measures {
					num := rd.numbers[m.field]
					acc[mi].add(num)
					if rowDepth == len(rk) {
						colTotals[cks][mi].add(num)
					}
				}
			}
		}
	}
	if len(rowGroups) == 0 {
		return data, fmt.Errorf("no rows match pivot filters")
	}
	type keyEntry struct {
		key string
		idx []int
	}
	rowList := make([]keyEntry, 0, len(rowGroups))
	for key, group := range rowGroups {
		rowList = append(rowList, keyEntry{key, group.idx})
	}
	before := func(a, b []int) bool {
		n := min(len(a), len(b))
		if cmp := compareIndex(a[:n], b[:n]); cmp != 0 {
			return cmp < 0
		}
		return len(a) > len(b)
	}
	sort.Slice(rowList, func(i, j int) bool { return before(rowList[i].idx, rowList[j].idx) })
	colList := make([]keyEntry, 0, len(colGroups))
	for key, idx := range colGroups {
		colList = append(colList, keyEntry{key, idx})
	}
	sort.Slice(colList, func(i, j int) bool {
		return before(colList[i].idx, colList[j].idx)
	})
	for _, entry := range rowList {
		data.rowKeys = append(data.rowKeys, entry.idx)
	}
	for _, entry := range colList {
		data.colKeys = append(data.colKeys, entry.idx)
	}
	R, C, M := len(rows), len(cols), len(measures)
	headerRows := 1
	if C > 0 {
		headerRows = 2
	}
	data.width = R + len(colList)*M
	data.height = headerRows + len(rowList) + 1
	if data.first.col+data.width-1 > maxCol || data.first.row+data.height-1 > maxRow {
		return data, fmt.Errorf("pivot exceeds worksheet or numeric limits")
	}
	add := func(row, col int, c Cell) {
		data.cells = append(data.cells, placedCell{row, col, c})
	}
	for i, f := range rows {
		add(0, i, Cell{"s", data.headers[f]})
	}
	if C > 0 {
		for gi, entry := range colList {
			parts := make([]string, len(entry.idx))
			for i, f := range cols[:len(entry.idx)] {
				parts[i] = data.shared[f][entry.idx[i]]
			}
			caption := strings.Join(parts, " / ")
			if len(entry.idx) < len(cols) {
				caption += " Total"
			}
			add(0, R+gi*M, Cell{"s", caption})
		}
		for gi := range colList {
			for mi, m := range measures {
				add(1, R+gi*M+mi, Cell{"s", m.caption})
			}
		}
	} else {
		for mi, m := range measures {
			add(0, R+mi, Cell{"s", m.caption})
		}
	}
	for ri, entry := range rowList {
		row := headerRows + ri
		for i, f := range rows[:len(entry.idx)] {
			label := data.shared[f][entry.idx[i]]
			if len(entry.idx) < R && i == len(entry.idx)-1 {
				label += " Total"
			}
			add(row, i, Cell{"s", label})
		}
		group := rowGroups[entry.key]
		for gi, col := range colList {
			accs := group.cells[col.key]
			for mi, m := range measures {
				if accs == nil || accs[mi].n == 0 {
					continue
				}
				x := accs[mi].result(m.aggregate)
				if !finite(x) {
					return data, fmt.Errorf("undefined or overflowing pivot aggregate")
				}
				add(row, R+gi*M+mi, Cell{"n", x})
			}
		}
	}
	totalRow := headerRows + len(rowList)
	add(totalRow, 0, Cell{"s", "Grand Total"})
	for gi, col := range colList {
		accs := colTotals[col.key]
		for mi, m := range measures {
			x := accs[mi].result(m.aggregate)
			if !finite(x) {
				return data, fmt.Errorf("undefined or overflowing pivot aggregate")
			}
			add(totalRow, R+gi*M+mi, Cell{"n", x})
		}
	}
	return data, nil
}

func (s *Worksheet) AddPivotWithOptions(v PivotTable, opts PivotOptions) error {
	if s.extras.pivotOptions == nil {
		s.extras.pivotOptions = map[string]PivotOptions{}
	}
	if _, ok := s.extras.pivotOptions[v.Name]; ok {
		return fmt.Errorf("duplicate pivot")
	}
	s.extras.pivotOptions[v.Name] = clonePivotOptions(opts)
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
	area := region{data.first, position{data.first.row + data.height - 1, data.first.col + data.width - 1}}
	for _, existing := range s.pivotAreas {
		if existing.overlaps(area) {
			return fmt.Errorf("pivot destination overlaps existing pivot")
		}
	}
	for row := area.first.row; row <= area.last.row; row++ {
		for col := area.first.col; col <= area.last.col; col++ {
			p := position{row, col}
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
	for _, placed := range data.cells {
		p := position{data.first.row + placed.row, data.first.col + placed.col}
		s.touch(p)
		s.put(p, placed.cell)
	}
	s.pivotAreas = append(s.pivotAreas, area)
	s.extras.pivots = append(s.extras.pivots, v)
	return nil
}

func fieldIn(fields []int, idx int) bool { return slices.Contains(fields, idx) }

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
		var fields, cacheFields, colAxes, rowAxes strings.Builder
		for col := 0; col < len(data.headers); col++ {
			name := escape(data.headers[col])
			if !data.isText[col] {
				fmt.Fprintf(&cacheFields, `<cacheField name="%s"><sharedItems containsString="0" containsNumber="1" containsSemiMixedTypes="0"/></cacheField>`, name)
				if data.isMeasure[col] {
					fmt.Fprintf(&fields, `<pivotField dataField="1" showAll="0"/>`)
				} else {
					fmt.Fprintf(&fields, `<pivotField showAll="0"/>`)
				}
				continue
			}
			values := data.shared[col]
			var shared, items strings.Builder
			for j, label := range values {
				fmt.Fprintf(&shared, `<s v="%s"/>`, escape(label))
				fmt.Fprintf(&items, `<item x="%d" h="%t"/>`, j, data.opt.hidden(data.headers[col], label))
			}
			fmt.Fprintf(&cacheFields, `<cacheField name="%s"><sharedItems count="%d">%s</sharedItems></cacheField>`, name, len(values), shared.String())
			axis := ""
			if fieldIn(data.rowFields, col) {
				axis = ` axis="axisRow"`
			} else if fieldIn(data.colFields, col) {
				axis = ` axis="axisCol"`
			}
			subtotal := data.opt.ColumnSubtotals && fieldIn(data.colFields, col) && data.colFields[len(data.colFields)-1] != col
			subtotal = subtotal || data.opt.RowSubtotals && fieldIn(data.rowFields, col) && data.rowFields[len(data.rowFields)-1] != col
			count := len(values)
			if subtotal {
				count++
				items.WriteString(`<item t="default"/>`)
			}
			fmt.Fprintf(&fields, `<pivotField%s showAll="0" compact="0" outline="0" defaultSubtotal="%t"><items count="%d">%s</items></pivotField>`, axis, subtotal, count, items.String())
		}
		for _, f := range data.rowFields {
			fmt.Fprintf(&rowAxes, `<field x="%d"/>`, f)
		}
		for _, f := range data.colFields {
			fmt.Fprintf(&colAxes, `<field x="%d"/>`, f)
		}
		var rowItems strings.Builder
		for _, key := range data.rowKeys {
			if len(key) < len(data.rowFields) {
				rowItems.WriteString(`<i t="default">`)
			} else {
				rowItems.WriteString("<i>")
			}
			for _, x := range key {
				fmt.Fprintf(&rowItems, `<x v="%d"/>`, x)
			}
			rowItems.WriteString("</i>")
		}
		rowItems.WriteString(`<i t="grand"><x/></i>`)
		var colItems strings.Builder
		colItemsCount := 1
		if len(data.colFields) == 0 {
			colItems.WriteString(`<i t="data"><x/></i>`)
		} else {
			for _, key := range data.colKeys {
				if len(key) < len(data.colFields) {
					colItems.WriteString(`<i t="default">`)
				} else {
					colItems.WriteString("<i>")
				}
				for _, x := range key {
					fmt.Fprintf(&colItems, `<x v="%d"/>`, x)
				}
				colItems.WriteString("</i>")
			}
			colItems.WriteString(`<i t="grand"><x/></i>`)
			colItemsCount = len(data.colKeys) + 1
		}
		var dataFields strings.Builder
		fmt.Fprintf(&dataFields, `<dataFields count="%d">`, len(data.measures))
		for _, m := range data.measures {
			fmt.Fprintf(&dataFields, `<dataField name="%s" fld="%d" subtotal="%s"/>`, escape(m.caption), m.field, m.aggregate)
		}
		dataFields.WriteString("</dataFields>")
		colPart := ""
		if len(data.colFields) > 0 {
			colPart = fmt.Sprintf(`<colFields count="%d">%s</colFields>`, len(data.colFields), colAxes.String())
		}
		p[records] = fmt.Sprintf(`<pivotCacheRecords xmlns="%s" count="%d">%s</pivotCacheRecords>`, mainNS, data.recordNum, data.records)
		p[cache] = fmt.Sprintf(`<pivotCacheDefinition xmlns="%s" xmlns:r="%s" r:id="%s" refreshOnLoad="1" recordCount="%d"><cacheSource type="worksheet"><worksheetSource ref="%s" sheet="%s"/></cacheSource><cacheFields count="%d">%s</cacheFields></pivotCacheDefinition>`, mainNS, relNS, recordsRef, data.recordNum, escape(v.Source), escape(data.opt.SourceSheet), len(data.headers), cacheFields.String())
		last := position{data.first.row + data.height - 1, data.first.col + data.width - 1}
		headerRows := 1
		if len(data.colFields) > 0 {
			headerRows = 2
		}
		p[table] = fmt.Sprintf(`<pivotTableDefinition xmlns="%s" name="%s" cacheId="%d" dataCaption="Values" compact="0" compactData="0" updatedVersion="6" createdVersion="6" minRefreshableVersion="3"><location ref="%s:%s" firstHeaderRow="1" firstDataRow="%d" firstDataCol="%d"/><pivotFields count="%d">%s</pivotFields><rowFields count="%d">%s</rowFields><rowItems count="%d">%s</rowItems>%s<colItems count="%d">%s</colItems>%s</pivotTableDefinition>`,
			mainNS, escape(v.Name), id, data.first, last, headerRows, len(data.rowFields), len(data.headers), fields.String(),
			len(data.rowFields), rowAxes.String(), len(data.rowKeys)+1, rowItems.String(), colPart, colItemsCount, colItems.String(), dataFields.String())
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
