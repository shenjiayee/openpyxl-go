package openpyxl

import (
	"fmt"
	"regexp"
	"strconv"
	"strings"
)

// Table describes a named Excel table with a header row.
// Table 表示包含表头行的命名 Excel 表格。
type Table struct{ Name, Range, Style string }

var tableName = regexp.MustCompile(`^[\pL_][\pL\pN_.]*$`)
var tableStyle = regexp.MustCompile(`^TableStyle(Light([1-9]|1[0-9]|2[01])|Medium([1-9]|1[0-9]|2[0-8])|Dark([1-9]|1[01]))$`)

func (s *Worksheet) Tables() []Table { return append([]Table(nil), s.extras.tables...) }

func (s *Worksheet) tableColumns(area region) (string, error) {
	seen := map[string]bool{}
	var columns strings.Builder
	for col := area.first.col; col <= area.last.col; col++ {
		p := position{area.first.row, col}
		c := s.cells[p]
		title, ok := c.Value.(string)
		if !ok || c.DataType != "s" || strings.TrimSpace(title) == "" || seen[strings.ToLower(title)] {
			return "", fmt.Errorf("table requires unique text headers at %s", p)
		}
		seen[strings.ToLower(title)] = true
		fmt.Fprintf(&columns, `<tableColumn id="%d" name="%s"/>`, col-area.first.col+1, escape(title))
	}
	return columns.String(), nil
}
func (a region) overlaps(b region) bool {
	return a.first.row <= b.last.row && b.first.row <= a.last.row && a.first.col <= b.last.col && b.first.col <= a.last.col
}

func (s *Worksheet) AddTable(v Table) error {
	if s.chartOnly {
		return s.gridError()
	}
	area, err := parseRegion(v.Range)
	if err != nil {
		return err
	}
	if _, e := parseRef(v.Name); e == nil || !tableName.MatchString(v.Name) || len([]rune(v.Name)) > 255 || strings.EqualFold(v.Name, "r") || strings.EqualFold(v.Name, "c") {
		return fmt.Errorf("invalid table name %q", v.Name)
	}
	if v.Style == "" {
		v.Style = "TableStyleMedium2"
	}
	if !tableStyle.MatchString(v.Style) {
		return fmt.Errorf("invalid table style")
	}
	if _, err := s.tableColumns(area); err != nil {
		return err
	}
	for _, sheet := range s.book.sheets {
		for _, other := range sheet.extras.tables {
			if strings.EqualFold(other.Name, v.Name) {
				return fmt.Errorf("duplicate table %q", v.Name)
			}
			if sheet == s {
				r, _ := parseRegion(other.Range)
				if area.overlaps(r) {
					return fmt.Errorf("table overlaps %s", other.Name)
				}
			}
		}
	}
	for _, r := range s.merges {
		if area.overlaps(r) {
			return fmt.Errorf("table intersects merged cells")
		}
	}
	s.extras.tables = append(s.extras.tables, v)
	return nil
}

func (s *Worksheet) writeTables(p parts, file string, d *document) error {
	e := s.extras
	for i, target := range e.tableFiles {
		ref := e.tables[i].Range
		if attr(p[target], "ref") == ref {
			continue
		}
		table, err := splitXML(p[target])
		if err != nil {
			return err
		}
		table.head = setAttr(table.head, "ref", ref)
		if filter := table.get("autoFilter"); filter != "" {
			table.put("autoFilter", setAttr(filter, "ref", ref))
		}
		p[target] = table.String()
	}
	if len(e.tables) == e.oldTables {
		return nil
	}
	src := d.get("tableParts")
	if src == "" {
		src = "<tableParts/>"
	}
	group, err := splitXML(src)
	if err != nil {
		return err
	}
	maxID := 0
	for name, body := range p {
		if strings.HasPrefix(name, "xl/tables/") && strings.HasSuffix(name, ".xml") {
			n, _ := strconv.Atoi(attr(body, "id"))
			maxID = max(maxID, n)
		}
	}
	for _, v := range e.tables[e.oldTables:] {
		area, _ := parseRegion(v.Range)
		cols, err := s.tableColumns(area)
		if err != nil {
			return err
		}
		maxID++
		target := p.allocate("xl/tables/table", ".xml")
		if err := p.override(target, spreadsheetType+"table+xml"); err != nil {
			return err
		}
		id, err := p.link(file, target, "table")
		if err != nil {
			return err
		}
		p[target] = fmt.Sprintf(`<table xmlns="%s" id="%d" name="%s" displayName="%s" ref="%s" totalsRowShown="0"><autoFilter ref="%s"/><tableColumns count="%d">%s</tableColumns><tableStyleInfo name="%s" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`, mainNS, maxID, v.Name, v.Name, v.Range, v.Range, area.last.col-area.first.col+1, cols, v.Style)
		group.blocks = append(group.blocks, xmlBlock{"tablePart", `<tablePart xmlns:r="` + relNS + `" r:id="` + id + `"/>`})
	}
	group.head = fmt.Sprintf(`<tableParts count="%d">`, len(group.blocks))
	group.tail = "</tableParts>"
	d.put("tableParts", group.String())
	return nil
}

// RenameTableColumn updates the header and matching structured references in cell formulas.
// RenameTableColumn 修改表头，并同步单元格公式中匹配的结构化引用。
func (s *Worksheet) RenameTableColumn(table, oldName, newName string) error {
	if strings.TrimSpace(newName) == "" || !validText(newName) || len([]rune(newName)) > 255 {
		return fmt.Errorf("invalid table header")
	}
	for i, v := range s.extras.tables {
		if !strings.EqualFold(v.Name, table) {
			continue
		}
		r, err := parseRegion(v.Range)
		if err != nil {
			return err
		}
		var header position
		for col := r.first.col; col <= r.last.col; col++ {
			p := position{r.first.row, col}
			label, _ := s.cells[p].Value.(string)
			if strings.EqualFold(label, oldName) {
				header = p
			} else if strings.EqualFold(label, newName) {
				return fmt.Errorf("duplicate table header")
			}
		}
		if header.col == 0 || oldName == "" {
			return fmt.Errorf("unknown table column")
		}
		var file, updated string
		if i < len(s.extras.tableFiles) {
			file = s.extras.tableFiles[i]
			doc, err := splitXML(s.book.source[file])
			if err != nil {
				return err
			}
			columns, err := splitXML(doc.get("tableColumns"))
			if err != nil {
				return err
			}
			index := header.col - r.first.col
			if index >= len(columns.blocks) || columns.blocks[index].tag != "tableColumn" {
				return fmt.Errorf("inconsistent table columns")
			}
			columns.blocks[index].raw = setAttr(columns.blocks[index].raw, "name", newName)
			doc.put("tableColumns", columns.String())
			updated = doc.String()
		}
		if err := s.setAt(header, newName); err != nil {
			return err
		}
		if file != "" {
			s.book.source[file] = updated
		}
		for _, sh := range s.book.sheets {
			for p, c := range sh.cells {
				if c.DataType != "f" {
					continue
				}
				rename := func(expr string) string {
					return renameStructured(expr, table, oldName, newName, sh == s && r.contains(p))
				}
				switch f := c.Value.(type) {
				case string:
					c.Value = rename(f)
				case ArrayFormula:
					f.Formula = rename(f.Formula)
					c.Value = f
				}
				if c != sh.cells[p] {
					sh.cells[p] = c
					sh.touch(p)
				}
			}
		}
		return nil
	}
	return fmt.Errorf("unknown table %q", table)
}

func renameStructured(expr, table, oldName, newName string, local bool) string {
	tokens, err := TokenizeFormula(expr)
	if err != nil {
		return expr
	}
	encode := strings.NewReplacer("'", "''", "[", "'[", "]", "']", "#", "'#", "@", "'@")
	old, newText := encode.Replace(oldName), encode.Replace(newName)
	var out strings.Builder
	for i, t := range tokens {
		text := t.Text
		if t.Kind == "reference" && strings.HasPrefix(text, "[") {
			applies := local
			if i > 0 && tokens[i-1].Kind == "reference" {
				applies = strings.EqualFold(tokens[i-1].Text, table)
				if i >= 2 && strings.HasPrefix(tokens[i-2].Text, "[") {
					applies = false
				}
			}
			if applies {
				// Match only leaf column selectors, preserving qualifiers such as #Headers.
				// 只替换最内层列选择器，保留 #Headers 等限定符。
				for j := 0; j < len(text); {
					if text[j] == '\'' && j+1 < len(text) {
						out.WriteString(text[j : j+2])
						j += 2
						continue
					}
					if text[j] == '[' {
						start := j + 1
						if start < len(text) && text[start] == '@' {
							start++
						}
						end := start
						for end < len(text) && text[end] != '[' && text[end] != ']' {
							if text[end] == '\'' && end+1 < len(text) {
								end++
							}
							end++
						}
						if end < len(text) && text[end] == ']' && strings.EqualFold(text[start:end], old) {
							out.WriteString(text[j:start])
							out.WriteString(newText)
							j = end
							continue
						}
					}
					out.WriteByte(text[j])
					j++
				}
				continue
			}
		}
		out.WriteString(text)
	}
	return out.String()
}
