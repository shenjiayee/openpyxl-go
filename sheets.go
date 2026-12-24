package openpyxl

import (
	"encoding/xml"
	"fmt"
	"maps"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

func (b *Workbook) Sheet(name string) (*Worksheet, error) {
	for _, s := range b.sheets {
		if strings.EqualFold(s.name, name) {
			return s, nil
		}
	}
	return nil, fmt.Errorf("unknown sheet %q", name)
}
func (b *Workbook) SheetNames() []string {
	result := make([]string, len(b.sheets))
	for i, s := range b.sheets {
		result[i] = s.name
	}
	return result
}

func (b *Workbook) RenameSheet(old, name string) error {
	s, err := b.Sheet(old)
	if err != nil {
		return err
	}
	if err := b.checkName(name, s); err != nil {
		return err
	}
	for _, sh := range b.sheets {
		for key, opts := range sh.extras.pivotOptions {
			if strings.EqualFold(opts.SourceSheet, s.name) {
				opts.SourceSheet = name
				sh.extras.pivotOptions[key] = opts
			}
		}
	}
	b.replaceSheetRefs(s.name, name)
	s.name = name
	return nil
}

// MoveSheet moves a sheet to a zero-based position.
// MoveSheet 将工作表移动到指定位置，索引从 0 开始。
func (b *Workbook) MoveSheet(name string, index int) error {
	s, err := b.Sheet(name)
	if err != nil {
		return err
	}
	if index < 0 || index >= len(b.sheets) {
		return fmt.Errorf("invalid sheet index %d", index)
	}
	b.active = b.ActiveSheet()
	i := slices.Index(b.sheets, s)
	b.sheets = slices.Delete(b.sheets, i, i+1)
	b.sheets = slices.Insert(b.sheets, index, s)
	b.reordered = true
	return nil
}

func (b *Workbook) DeleteSheet(name string) error {
	s, err := b.Sheet(name)
	if err != nil {
		return err
	}
	if len(b.sheets) == 1 || b.otherVisible(s) == nil {
		return fmt.Errorf("cannot remove the last sheet")
	}
	if b.active == s {
		b.active = b.otherVisible(s)
	}
	i := slices.Index(b.sheets, s)
	b.sheets = slices.Delete(b.sheets, i, i+1)
	b.replaceSheetRefs(s.name, "")
	b.reordered = true
	return nil
}

// CopySheet copies cells, styles, merges, dimensions, notes and hyperlinks.
// Tables, pivots and drawings stay on the source sheet.
// CopySheet 复制单元格、样式、合并区域、行列尺寸、批注和超链接。表格、透视表和绘图对象仅保留在源页。
func (b *Workbook) CopySheet(source, name string) (*Worksheet, error) {
	src, err := b.Sheet(source)
	if err != nil {
		return nil, err
	}
	if src.chartOnly {
		return nil, src.gridError()
	}
	dst, err := b.AddSheet(name)
	if err != nil {
		return nil, err
	}
	dst.rich = maps.Clone(src.rich)
	dst.cells = maps.Clone(src.cells)
	dst.styleIDs = maps.Clone(src.styleIDs)
	dst.rows, dst.cols = src.rows, src.cols
	dst.merges = slices.Clone(src.merges)
	dst.rowDims = maps.Clone(src.rowDims)
	dst.colDims = maps.Clone(src.colDims)
	dst.page = src.PageSetup()
	dst.pageChanged = true
	dst.extras.comments = maps.Clone(src.extras.comments)
	dst.extras.links = maps.Clone(src.extras.links)
	dst.extras.notesChanged = map[position]bool{}
	dst.extras.linksChanged = map[position]bool{}
	for p := range dst.extras.comments {
		dst.extras.notesChanged[p] = true
	}
	for p := range dst.extras.links {
		dst.extras.linksChanged[p] = true
	}
	return dst, nil
}

func quoteSheet(name string) string { return "'" + strings.ReplaceAll(name, "'", "''") + "'" }

const sheetToken = `(?:'(?:[^']|'')*'|[\pL\pN_.]+)`

var qualifiedRef = regexp.MustCompile(`"(?:[^"]|"")*"|(?:` + sheetToken + `:)?` + sheetToken + `!`)
var spanPrefix = regexp.MustCompile(`^(?:` + sheetToken + `:` + sheetToken + `|'(?:[^']|'')*:(?:[^']|'')*')!`)

// A sheet span is one qualifier, even when its endpoints resemble cell references.
// 跨页范围是一个完整限定符，即使端点看起来像单元格引用。
func sheetSpan(expr string, start int) int {
	if start > 0 && (isSheetChar(expr[start-1]) || expr[start-1] == '!') {
		return 0
	}
	if !isSheetChar(expr[start]) && expr[start] != '\'' {
		return 0
	}
	return len(spanPrefix.FindString(expr[start:]))
}
func spanNames(prefix string) (string, string) {
	unquote := func(s string) string { return strings.ReplaceAll(strings.Trim(s, "'"), "''", "'") }
	a, b, _ := strings.Cut(prefix, ":")
	return unquote(a), unquote(b)
}

func rewriteRefs(text, from, to string) string {
	var out strings.Builder
	end := 0
	for _, idx := range qualifiedRef.FindAllStringIndex(text, -1) {
		start, stop := idx[0], idx[1]
		token := text[start:stop]
		// 跳过公式中的字符串常量以及紧跟外部工作簿标记的表名。
		// 例如重命名本地 Data 时，应保留 [1]Data!A1 和引号内的文本。
		// Skip string literals and names following an external workbook qualifier.
		// Renaming the local Data sheet must preserve [1]Data!A1 and quoted text.
		if token[0] == '"' || start > 0 && text[start-1] == ']' {
			continue
		}
		prefix := token[:len(token)-1]
		// In S!A1:S!B2 the colon separates two qualified cells.
		// S!A1:S!B2 的冒号分隔两个带工作表名的单元格。
		if start > 0 && text[start-1] == '!' && token[0] != '\'' {
			if k := strings.IndexByte(prefix, ':'); k >= 0 {
				start += k + 1
				prefix = prefix[k+1:]
			}
		}
		replacement := to
		if strings.Contains(prefix, ":") {
			if strings.Contains(prefix, "[") {
				continue
			}
			a, b := spanNames(prefix)
			switch {
			case strings.EqualFold(a, from):
				a = to
			case strings.EqualFold(b, from):
				b = to
			default:
				continue
			}
			replacement = a + ":" + b
		} else if !strings.EqualFold(prefix, from) && !strings.EqualFold(prefix, quoteSheet(from)) {
			continue
		}
		out.WriteString(text[end:start])
		if to == "" {
			out.WriteString("#REF!")
		} else {
			out.WriteString(quoteSheet(replacement))
			out.WriteByte('!')
		}
		end = stop
	}
	out.WriteString(text[end:])
	return out.String()
}
func (b *Workbook) replaceSheetRefs(from, to string) {
	for key, text := range b.settings.names {
		b.settings.names[key] = rewriteRefs(text, from, to)
	}
	b.renames = append(b.renames, [2]string{from, to})
	for _, s := range b.sheets {
		for p, c := range s.cells {
			if c.DataType != "f" {
				continue
			}
			switch v := c.Value.(type) {
			case string:
				c.Value = rewriteRefs(v, from, to)
			case ArrayFormula:
				v.Formula = rewriteRefs(v.Formula, from, to)
				c.Value = v
			}
			if c != s.cells[p] {
				s.cells[p] = c
				s.touch(p)
			}
		}
		for pos, target := range s.extras.links {
			if strings.HasPrefix(target, "#") {
				next := rewriteRefs(target, from, to)
				if next != target {
					if s.extras.linksChanged == nil {
						s.extras.linksChanged = map[position]bool{}
					}
					s.extras.linksChanged[pos] = true
					s.extras.links[pos] = next
				}
			}
		}
		for i := range s.extras.validations {
			v := &s.extras.validations[i]
			v.Formula1 = rewriteRefs(v.Formula1, from, to)
			v.Formula2 = rewriteRefs(v.Formula2, from, to)
		}
		for i := range s.extras.rules {
			r := &s.extras.rules[i]
			r.Formula = rewriteRefs(r.Formula, from, to)
		}
		if s.extras.sparkXML != "" {
			s.extras.sparkXML = updateChartRefs(s.extras.sparkXML, from, to)
		}
		if raw := b.source[s.file]; raw != "" {
			if strings.Contains(raw, "sparklineGroup") {
				if doc, err := splitXML(raw); err == nil && doc.get("extLst") != "" {
					doc.put("extLst", updateChartRefs(doc.get("extLst"), from, to))
					raw = doc.String()
				}
			}
			b.source[s.file] = rewriteFormulaXML(ruleRef, raw, from, to)
		}
		for i := range s.extras.drawings {
			obj := &s.extras.drawings[i]
			if obj.format == "chart" {
				obj.data = updateChartRefs(obj.data, from, to)
			}
		}
	}
}

var ruleRef = regexp.MustCompile(`<(?:[\w.-]+:)?formula[12]?>[^<]*</(?:[\w.-]+:)?formula[12]?>`)
var cacheSourceRef = regexp.MustCompile(`<(?:[\w.-]+:)?worksheetSource\s[^>]*>`)
var chartRef = regexp.MustCompile(`<(?:[\w.-]+:)?f>[^<]*</(?:[\w.-]+:)?f>`)

func updateChartRefs(raw, from, to string) string {
	return rewriteFormulaXML(chartRef, raw, from, to)
}
func rewriteFormulaXML(pattern *regexp.Regexp, raw, from, to string) string {
	return pattern.ReplaceAllStringFunc(raw, func(element string) string {
		var v string
		if xml.Unmarshal([]byte(element), &v) != nil {
			return element
		}
		i, j := strings.IndexByte(element, '>'), strings.LastIndexByte(element, '<')
		next := rewriteRefs(v, from, to)
		if next == v {
			return element
		}
		return element[:i+1] + escape(next) + element[j:]
	})
}

// Replace one unqualified attribute without reserializing extension namespaces.
// 仅替换指定的无命名空间属性，避免重新序列化扩展命名空间。
func setAttr(src, key, value string) string {
	end := strings.IndexByte(src, '>')
	if end < 0 {
		return src
	}
	if end > 0 && src[end-1] == '/' {
		end--
	}
	pattern := regexp.MustCompile(`\s` + regexp.QuoteMeta(key) + `\s*=\s*("[^"]*"|'[^']*')`)
	val := ""
	if value != "" {
		val = " " + key + `="` + escape(value) + `"`
	}
	if loc := pattern.FindStringIndex(src[:end]); loc != nil {
		return src[:loc[0]] + val + src[loc[1]:]
	}
	return src[:end] + val + src[end:]
}

func (b *Workbook) syncSheets(p parts, book *document, bookPath string, ids map[*Worksheet]string) error {
	if !b.reordered && len(b.renames) == 0 {
		return nil
	}
	list, err := splitXML(book.get("sheets"))
	if err != nil {
		return err
	}
	records := map[string]xmlBlock{}
	for _, item := range list.blocks {
		records[attr(item.raw, "id")] = item
	}
	list.blocks = nil
	indices := map[int]int{}
	active := -1
	for i, s := range b.sheets {
		id := ids[s]
		if s.file != "" {
			id = s.relID
			indices[s.originalIndex] = i
		}
		item, ok := records[id]
		if !ok {
			return fmt.Errorf("missing sheet relationship %q", id)
		}
		item.raw = setAttr(item.raw, "name", s.name)
		item.raw = setAttr(item.raw, "state", s.state)
		if state := attr(item.raw, "state"); active < 0 && (state == "" || state == "visible") {
			active = i
		}
		list.blocks = append(list.blocks, item)
		delete(records, id)
	}
	if active < 0 {
		return fmt.Errorf("workbook needs a visible sheet")
	}
	book.put("sheets", list.String())
	if b.reordered {
		active = slices.Index(b.sheets, b.ActiveSheet())
		if book.get("bookViews") == "" {
			book.put("bookViews", `<bookViews><workbookView/></bookViews>`)
		}
		views, err := splitXML(book.get("bookViews"))
		if err != nil {
			return err
		}
		for i, view := range views.blocks {
			if view.tag != "workbookView" {
				continue
			}
			views.blocks[i].raw = setAttr(setAttr(view.raw, "activeTab", strconv.Itoa(active)), "firstSheet", "0")
		}
		book.put("bookViews", views.String())
	}
	if raw := book.get("definedNames"); raw != "" {
		defs, err := splitXML(raw)
		if err != nil {
			return err
		}
		for i, v := range defs.blocks {
			if scope := attr(v.raw, "localSheetId"); scope != "" {
				n, _ := strconv.Atoi(scope)
				dst, ok := indices[n]
				if !ok {
					defs.blocks[i].raw = ""
					continue
				}
				v.raw = setAttr(v.raw, "localSheetId", strconv.Itoa(dst))
			}
			var text string
			if err := xml.Unmarshal([]byte(v.raw), &text); err != nil {
				return err
			}
			for _, pair := range b.renames {
				text = rewriteRefs(text, pair[0], pair[1])
			}
			if j := strings.LastIndex(v.raw, "</"); j >= 0 {
				v.raw = v.raw[:strings.IndexByte(v.raw, '>')+1] + escape(text) + v.raw[j:]
			}
			defs.blocks[i] = v
		}
		book.put("definedNames", defs.String())
	}
	for file, data := range p {
		if strings.HasPrefix(file, "xl/pivotCache/") && strings.HasSuffix(file, ".xml") && b.source[file] != "" {
			p[file] = cacheSourceRef.ReplaceAllStringFunc(data, func(tag string) string {
				if attr(tag, "id") != "" {
					return tag
				}
				for _, pair := range b.renames {
					if pair[1] != "" && strings.EqualFold(attr(tag, "sheet"), pair[0]) {
						tag = setAttr(tag, "sheet", pair[1])
					}
				}
				return tag
			})
		}
		if strings.HasPrefix(file, "xl/charts/") && strings.HasSuffix(file, ".xml") && b.source[file] != "" {
			for _, pair := range b.renames {
				data = updateChartRefs(data, pair[0], pair[1])
			}
			p[file] = data
		}
	}
	if len(records) == 0 {
		return nil
	}
	return p.removeSheets(bookPath, book, records)
}
