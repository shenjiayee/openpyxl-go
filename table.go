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
