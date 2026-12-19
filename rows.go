package openpyxl

import (
	"sort"
	"strconv"
)

// Retain row attributes, rich text and extension data for untouched cells.
// 保留行属性以及未修改单元格的富文本和扩展数据。
func mergeRows(original, replacement string, s *Worksheet, dataOnly bool) (string, error) {
	old, err := splitXML(original)
	if err != nil {
		return "", err
	}
	fresh, err := splitXML(replacement)
	if err != nil {
		return "", err
	}
	rows := map[int]string{}
	for _, r := range fresh.blocks {
		n, _ := strconv.Atoi(attr(r.raw, "r"))
		rows[n] = r.raw
	}
	row := 0
	for _, r := range old.blocks {
		if r.tag != "row" {
			continue
		}
		row++
		if n, _ := strconv.Atoi(attr(r.raw, "r")); n > 0 {
			row = n
		}
		before, err := splitXML(r.raw)
		if err != nil {
			return "", err
		}
		after := document{}
		if rows[row] != "" {
			after, err = splitXML(rows[row])
			if err != nil {
				return "", err
			}
		}
		cells := map[position]string{}
		for _, c := range before.blocks {
			if c.tag != "c" {
				after.blocks = append(after.blocks, c)
				continue
			}
			pos, err := parseRef(attr(c.raw, "r"))
			// 复用未修改单元格的原始 XML 可保留扩展属性。公式可能已经展开或改写，
			// 只读缓存值模式也必须使用新生成的内容，否则会把原公式写回。
			// Reuse untouched XML to retain extension attributes. Formulas may have been
			// expanded or rewritten, and data-only exports must not restore source formulas.
			if err == nil && !dataOnly && !s.changed[pos] && !s.covered(pos) && s.cells[pos].DataType != "f" {
				cells[pos] = c.raw
			}
		}
		for i, c := range after.blocks {
			pos, err := parseRef(attr(c.raw, "r"))
			if err == nil && cells[pos] != "" {
				after.blocks[i].raw = cells[pos]
			}
		}
		if _, ok := s.rowDims[row]; ok || s.rowsChanged {
			if after.head == "" {
				delete(rows, row)
				continue
			}
			before.head = after.head
			before.tail = after.tail
		}
		before.blocks = after.blocks
		rows[row] = before.String()
	}
	keys := make([]int, 0, len(rows))
	for i := range rows {
		keys = append(keys, i)
	}
	sort.Ints(keys)
	old.blocks = nil
	for _, i := range keys {
		old.blocks = append(old.blocks, xmlBlock{"row", rows[i]})
	}
	return old.String(), nil
}
