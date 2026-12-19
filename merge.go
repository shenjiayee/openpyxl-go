package openpyxl

import (
	"fmt"
	"strings"
)

type region struct{ first, last position }

func parseRegion(ref string) (region, error) {
	a, b, ok := strings.Cut(ref, ":")
	first, e1 := parseRef(a)
	last, e2 := parseRef(b)
	if !ok || e1 != nil || e2 != nil || first.row > last.row || first.col > last.col || first == last {
		return region{}, fmt.Errorf("invalid merged range %q", ref)
	}
	return region{first, last}, nil
}

func (r region) contains(p position) bool {
	return r.first.row <= p.row && p.row <= r.last.row && r.first.col <= p.col && p.col <= r.last.col
}
func (s *Worksheet) covered(p position) bool {
	for _, r := range s.merges {
		if r.first != p && r.contains(p) {
			return true
		}
	}
	return false
}

// MergeCells keeps the top-left value and discards other values in the range.
// MergeCells 保留左上角单元格的值，丢弃区域内其他单元格的值。
func (s *Worksheet) MergeCells(ref string) error {
	if s.chartOnly {
		return s.gridError()
	}
	r, err := parseRegion(ref)
	if err != nil {
		return err
	}
	for _, table := range s.extras.tables {
		area, _ := parseRegion(table.Range)
		if area.overlaps(r) {
			return fmt.Errorf("merge overlaps table %s", table.Name)
		}
	}
	for _, area := range s.pivotAreas {
		if area.overlaps(r) {
			return fmt.Errorf("merge overlaps pivot")
		}
	}
	for _, m := range s.merges {
		if r == m {
			return nil
		}
		if r.overlaps(m) {
			return fmt.Errorf("overlapping merge %s", ref)
		}
	}
	clearCell := func(p position) {
		if p == r.first {
			return
		}
		delete(s.rich, p)
		if s.styleIDs[p] != 0 {
			s.cells[p] = Cell{"n", nil}
		} else {
			delete(s.cells, p)
		}
	}
	// Iterate the smaller of the rectangle and the sparse cell map.
	// 比较矩形区域的单元格数与稀疏映射的条目数，遍历较小的一方。
	area := int64(r.last.row-r.first.row+1) * int64(r.last.col-r.first.col+1)
	if area < int64(len(s.cells)) {
		for row := r.first.row; row <= r.last.row; row++ {
			for col := r.first.col; col <= r.last.col; col++ {
				clearCell(position{row, col})
			}
		}
	} else {
		for p := range s.cells {
			if r.contains(p) {
				clearCell(p)
			}
		}
	}
	s.dirty = true
	s.merges = append(s.merges, r)
	s.rows = max(s.rows, r.last.row)
	s.cols = max(s.cols, r.last.col)
	return nil
}

func (s *Worksheet) MergedRanges() []string {
	refs := make([]string, len(s.merges))
	for i, r := range s.merges {
		refs[i] = r.first.String() + ":" + r.last.String()
	}
	return refs
}

func (s *Worksheet) UnmergeCells(ref string) error {
	r, err := parseRegion(ref)
	if err != nil {
		return err
	}
	for i, m := range s.merges {
		if m == r {
			s.dirty = true
			s.merges = append(s.merges[:i], s.merges[i+1:]...)
			s.recalculateSize()
			return nil
		}
	}
	return fmt.Errorf("range %s is not merged", ref)
}
