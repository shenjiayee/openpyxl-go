package openpyxl

import (
	"fmt"
	"maps"
	"strings"
)

// Append writes one complete row. Validation errors leave the sheet unchanged.
// Append 写入完整的一行。校验失败时工作表保持原状。
func (s *Worksheet) Append(values ...any) error {
	if s.chartOnly {
		return s.gridError()
	}
	if len(values) > maxCol || s.rows >= maxRow {
		return fmt.Errorf("row exceeds Excel dimensions")
	}
	row := s.rows + 1
	tmp := *s
	tmp.rich = nil
	tmp.cells = map[position]Cell{}
	tmp.changed = nil
	tmp.styleIDs = map[position]int{}
	for i, v := range values {
		if err := tmp.setAt(position{row, i + 1}, v); err != nil {
			return err
		}
	}
	for p, c := range tmp.cells {
		s.touch(p)
		s.put(p, c)
	}
	maps.Copy(s.styleIDs, tmp.styleIDs)
	s.rows = max(s.rows, row)
	return nil
}

func cellRegion(ref string) (region, error) {
	if !strings.Contains(ref, ":") {
		p, err := parseRef(ref)
		return region{p, p}, err
	}
	return parseRegion(ref)
}

// Range visits cells in row-major order, including blanks. Return an error to stop.
// Range 按行遍历区域内的所有单元格，包括空白单元格。回调返回错误时停止。
func (s *Worksheet) Range(ref string, visit func(string, Cell) error) error {
	if s.chartOnly {
		return s.gridError()
	}
	r, err := cellRegion(ref)
	if err != nil {
		return err
	}
	if visit == nil {
		return fmt.Errorf("nil range callback")
	}
	for row := r.first.row; row <= r.last.row; row++ {
		for col := r.first.col; col <= r.last.col; col++ {
			p := position{row, col}
			c, ok := s.cells[p]
			if !ok {
				c = Cell{"n", nil}
			}
			if err := visit(p.String(), c); err != nil {
				return err
			}
		}
	}
	return nil
}

func (s *Worksheet) InsertRows(at, count int) error { return s.shift(true, true, at, count) }
func (s *Worksheet) DeleteRows(at, count int) error { return s.shift(true, false, at, count) }
func (s *Worksheet) InsertCols(at, count int) error { return s.shift(false, true, at, count) }
func (s *Worksheet) DeleteCols(at, count int) error { return s.shift(false, false, at, count) }

type transform func(position) (position, bool)

func validPos(p position) bool { return p.row >= 1 && p.row <= maxRow && p.col >= 1 && p.col <= maxCol }

func (s *Worksheet) shift(rows, insert bool, at, count int) error {
	if s.chartOnly {
		return s.gridError()
	}
	limit := maxCol
	if rows {
		limit = maxRow
	}
	if at < 1 || at > limit || count < 1 || count > limit-at+1 {
		return fmt.Errorf("invalid edit at %d count %d", at, count)
	}
	shift := func(n int) (int, bool) {
		if n < at {
			return n, true
		}
		if insert {
			return n + count, true
		}
		if n < at+count {
			return 0, false
		}
		return n - count, true
	}
	move := func(p position) (position, bool) {
		var ok bool
		if rows {
			p.row, ok = shift(p.row)
		} else {
			p.col, ok = shift(p.col)
		}
		return p, ok
	}
	dims := s.colDims
	if rows {
		dims = s.rowDims
	}
	if !rows && insert {
		for _, t := range s.extras.tables {
			r, err := cellRegion(t.Range)
			if err == nil && at > r.first.col && at <= r.last.col {
				return fmt.Errorf("inserted columns would add a blank column to table %s", t.Name)
			}
		}
	}
	next := map[int]Dimension{}
	for n, d := range dims {
		if i, keep := shift(n); keep {
			if i > limit {
				return fmt.Errorf("dimension outside worksheet")
			}
			next[i] = d
		}
	}
	var mapping *refMapping
	var tableMap func(region) (region, refStatus)
	axisMap := axisRangeMap(insert, at, count)
	if rows {
		mapping = rowShiftMapping(s.name, insert, at, count)
		tableMap = func(r region) (region, refStatus) {
			f, l, st := axisMap(r.first.row, r.last.row)
			if st == refGone {
				return r, refGone
			}
			r.first.row, r.last.row = f, l
			return r, st
		}
	} else {
		mapping = colShiftMapping(s.name, insert, at, count)
		tableMap = func(r region) (region, refStatus) {
			f, l, st := axisMap(r.first.col, r.last.col)
			if st == refGone {
				return r, refGone
			}
			r.first.col, r.last.col = f, l
			return r, st
		}
	}
	if err := s.applyRefMap(mapping, nil, false); err != nil {
		return err
	}
	if err := s.transform(move, false, tableMap); err != nil {
		return err
	}
	if err := s.applyRefMap(mapping, nil, true); err != nil {
		return err
	}
	if rows {
		s.rowDims = next
		s.rowsChanged = true
	} else {
		s.colDims = next
		s.colsChanged = true
	}
	return nil
}

// MoveRange moves a rectangle by signed offsets, replacing the destination.
// Only relative references in formulas within the moved range are translated.
// MoveRange 按带符号的行列偏移量移动矩形区域并覆盖目标位置。
// 启用公式平移时，仅调整移动区域内公式的相对引用。
func (s *Worksheet) MoveRange(ref string, rows, cols int, translate bool) error {
	if s.chartOnly {
		return s.gridError()
	}
	r, err := cellRegion(ref)
	if err != nil {
		return err
	}
	offset := func(p position) position { return position{p.row + rows, p.col + cols} }
	dst := region{offset(r.first), offset(r.last)}
	if !validPos(dst.first) || !validPos(dst.last) {
		return fmt.Errorf("range outside worksheet")
	}
	// Reject partial edits before remapping any data. Corner checks alone
	// miss a destination contained entirely inside a larger region.
	// 重映射数据前先排除会拆分区域的操作。仅检查角点会漏掉目标完全位于较大区域内部的情况。
	validate := func(area region) error {
		if r.contains(area.first) && r.contains(area.last) {
			return nil
		}
		if r.overlaps(area) || dst.overlaps(area) && !(dst.contains(area.first) && dst.contains(area.last)) {
			return fmt.Errorf("move splits range at %s", area.first)
		}
		return nil
	}
	for _, area := range s.merges {
		if err := validate(area); err != nil {
			return err
		}
	}
	for _, area := range s.pivotAreas {
		if r.overlaps(area) || dst.overlaps(area) {
			return fmt.Errorf("move overlaps pivot output")
		}
	}
	for _, c := range s.cells {
		var ref string
		switch v := c.Value.(type) {
		case ArrayFormula:
			ref = v.Range
		case DataTableFormula:
			ref = v.Range
		default:
			continue
		}
		area, err := cellRegion(ref)
		if err != nil {
			return err
		}
		if err := validate(area); err != nil {
			return err
		}
	}
	mapping := moveRefMapping(s.name, r, rows, cols)
	skipBefore := func(sh *Worksheet, p position) bool { return sh == s && r.contains(p) }
	skipAfter := func(sh *Worksheet, p position) bool { return sh == s && dst.contains(p) }
	if err := s.applyRefMap(mapping, skipBefore, false); err != nil {
		return err
	}
	if err := s.transform(func(p position) (position, bool) {
		if r.contains(p) {
			return offset(p), true
		}
		return p, !dst.contains(p)
	}, translate, nil); err != nil {
		return err
	}
	return s.applyRefMap(mapping, skipAfter, true)
}

func remap[V any](src map[position]V, move transform) (map[position]V, error) {
	dst := make(map[position]V, len(src))
	for p, v := range src {
		q, keep := move(p)
		if !keep {
			continue
		}
		if !validPos(q) {
			return nil, fmt.Errorf("moving %s would exceed worksheet bounds", p)
		}
		dst[q] = v
	}
	return dst, nil
}

func (s *Worksheet) transform(move transform, translate bool, tableMap func(region) (region, refStatus)) error {
	cells, err := remap(s.cells, move)
	if err != nil {
		return err
	}
	styles, err := remap(s.styleIDs, move)
	if err != nil {
		return err
	}
	notes, err := remap(s.extras.comments, move)
	if err != nil {
		return err
	}
	links, err := remap(s.extras.links, move)
	if err != nil {
		return err
	}
	var merges []region
	for _, r := range s.merges {
		first, a := move(r.first)
		last, b := move(r.last)
		if !a && !b {
			continue
		}
		if !a || !b || !validPos(last) || !validPos(first) || first.row > last.row || first.col > last.col {
			return fmt.Errorf("edit splits a merged region at %s", r.first)
		}
		merges = append(merges, region{first, last})
	}
	for _, r := range s.pivotAreas {
		for _, p := range []position{r.first, r.last} {
			if q, ok := move(p); !ok || q != p {
				return fmt.Errorf("edit intersects pivot output")
			}
		}
	}
	tables := append([]Table(nil), s.extras.tables...)
	for i, v := range tables {
		area, err := cellRegion(v.Range)
		if err != nil {
			return err
		}
		if tableMap != nil {
			next, st := tableMap(area)
			if st == refGone || st == refSplit {
				return fmt.Errorf("edit would invalidate table %s", v.Name)
			}
			if st == refChanged {
				tables[i].Range = next.first.String() + ":" + next.last.String()
			}
			continue
		}
		a, left := move(area.first)
		b, right := move(area.last)
		if !left || !right || !validPos(a) || !validPos(b) || a.row > b.row || b.col-a.col != area.last.col-area.first.col {
			return fmt.Errorf("edit would invalidate table %s", v.Name)
		}
		if area.first != a || area.last != b {
			tables[i].Range = a.String() + ":" + b.String()
		}
	}
	for p, c := range s.cells {
		q, keep := move(p)
		if c.DataType != "f" {
			continue
		}
		switch f := c.Value.(type) {
		case string:
			if !keep || p == q {
				continue
			}
			if translate {
				value, err := (sharedFormula{p, f}).translate(q)
				if err != nil {
					return err
				}
				c.Value = value
			}
		case ArrayFormula, DataTableFormula:
			var ref string
			switch v := f.(type) {
			case ArrayFormula:
				ref = v.Range
			case DataTableFormula:
				ref = v.Range
			}
			area, err := cellRegion(ref)
			if err != nil {
				return err
			}
			last, kept := move(area.last)
			if !keep && !kept {
				continue
			}
			if !keep || !kept || !validPos(last) || last.row-q.row != area.last.row-p.row || last.col-q.col != area.last.col-p.col {
				return fmt.Errorf("edit splits formula at %s", p)
			}
			if q == p {
				continue
			}
			ref = q.String()
			if q != last {
				ref += ":" + last.String()
			}
			switch v := f.(type) {
			case ArrayFormula:
				v.Range = ref
				if translate {
					v.Formula, err = (sharedFormula{p, v.Formula}).translate(q)
					if err != nil {
						return err
					}
				}
				c.Value = v
			case DataTableFormula:
				v.Range = ref
				c.Value = v
			}
		}
		cells[q] = c
	}
	// 先完成所有可能失败的范围检查和公式平移，再提交变更。
	// 源地址与目标地址都要标记，否则合并原始 XML 时可能恢复已经移走的值。
	// Finish fallible range checks and formula translation before committing.
	// Mark both ends of each move so the XML merge cannot restore a vacated cell.
	for p := range s.cells {
		q, keep := move(p)
		if !keep || q != p {
			s.touch(p)
			if keep {
				s.touch(q)
			}
		}
	}
	s.extras.tables = tables
	e := &s.extras
	if e.notesChanged == nil {
		e.notesChanged = map[position]bool{}
	}
	if e.linksChanged == nil {
		e.linksChanged = map[position]bool{}
	}
	for p := range e.comments {
		q, keep := move(p)
		if !keep || q != p {
			e.notesChanged[p] = true
			if keep {
				e.notesChanged[q] = true
			}
		}
	}
	for p := range e.links {
		q, keep := move(p)
		if !keep || q != p {
			e.linksChanged[p] = true
			if keep {
				e.linksChanged[q] = true
			}
		}
	}
	e.comments, e.links = notes, links
	s.rich, _ = remap(s.rich, move)
	s.cells, s.styleIDs, s.merges = cells, styles, merges
	s.recalculateSize()
	s.dirty = true
	return nil
}
