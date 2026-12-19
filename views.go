package openpyxl

import (
	"fmt"
	"slices"
	"strconv"
	"strings"
)

// SheetView describes the first view of a worksheet. A blank selection uses A1.
// SheetView 描述工作表的首个视图。未指定选区时使用 A1。
type SheetView struct {
	ShowGridLines bool
	Selection     string
	Zoom          int
}

func (b *Workbook) ActiveSheet() *Worksheet {
	if b.active != nil {
		return b.active
	}
	for _, s := range b.sheets {
		if s.Visibility() == "visible" {
			return s
		}
	}
	return nil
}

func (b *Workbook) SetActiveSheet(name string) error {
	s, err := b.Sheet(name)
	if err != nil {
		return err
	}
	if s.Visibility() != "visible" {
		return fmt.Errorf("cannot activate hidden sheet %q", name)
	}
	b.active = s
	b.reordered = true
	return nil
}
func (b *Workbook) SheetIndex(name string) (int, error) {
	s, err := b.Sheet(name)
	if err != nil {
		return -1, err
	}
	return slices.Index(b.sheets, s), nil
}

func (s *Worksheet) Visibility() string {
	if s.state == "" {
		return "visible"
	}
	return s.state
}

func (s *Worksheet) SetVisibility(state string) error {
	if state != "visible" && state != "hidden" && state != "veryHidden" {
		return fmt.Errorf("invalid sheet state %q", state)
	}
	if state != "visible" && s.book.ActiveSheet() == s {
		next := s.book.otherVisible(s)
		if next == nil {
			return fmt.Errorf("cannot hide last visible sheet")
		}
		s.book.active = next
	}
	s.state = state
	s.book.reordered = true
	return nil
}
func (b *Workbook) otherVisible(skip *Worksheet) *Worksheet {
	for _, s := range b.sheets {
		if s != skip && s.Visibility() == "visible" {
			return s
		}
	}
	return nil
}

func (s *Worksheet) View() SheetView { return s.view }
func (s *Worksheet) SetView(v SheetView) error {
	if s.chartOnly {
		return s.gridError()
	}
	if v.Zoom != 0 && (v.Zoom < 10 || v.Zoom > 400) {
		return fmt.Errorf("zoom must be between 10 and 400")
	}
	if v.Selection != "" && !validRange(v.Selection) {
		return fmt.Errorf("invalid selection")
	}
	s.view = v
	s.viewChanged = true
	return nil
}

func (s *Worksheet) writeView(d *document) error {
	if !s.viewChanged && !s.book.reordered {
		return nil
	}
	raw := d.get("sheetViews")
	if raw == "" {
		raw = `<sheetViews><sheetView workbookViewId="0"/></sheetViews>`
	}
	group, err := splitXML(raw)
	if err != nil {
		return err
	}
	src := group.get("sheetView")
	if src == "" {
		src = `<sheetView workbookViewId="0"/>`
	}
	view, err := splitXML(src)
	if err != nil {
		return err
	}
	if s.book.reordered {
		active := s.book.ActiveSheet()
		view.head = setAttr(view.head, "tabSelected", strconv.FormatBool(active != nil && active.name == s.name))
	}
	if s.viewChanged {
		view.head = setAttr(view.head, "showGridLines", strconv.FormatBool(s.view.ShowGridLines))
		zoom := ""
		if s.view.Zoom != 0 {
			zoom = strconv.Itoa(s.view.Zoom)
		}
		view.head = setAttr(view.head, "zoomScale", zoom)
		selection := s.view.Selection
		if selection == "" {
			selection = "A1"
		}
		first, _, _ := strings.Cut(selection, ":")
		pane := attr(view.get("pane"), "activePane")
		raw := fmt.Sprintf(`<selection activeCell="%s" sqref="%s"/>`, first, selection)
		if pane != "" {
			raw = setAttr(raw, "pane", pane)
		}
		for i, item := range view.blocks {
			if item.tag == "selection" {
				view.blocks[i].raw = ""
			}
		}
		view.put("selection", raw)
		view.order("pane selection pivotSelection extLst")
	}
	group.put("sheetView", view.String())
	d.put("sheetViews", group.String())
	return nil
}

// SetPrintTitles specifies repeating rows and columns, for example "1:2", "A:B".
// An empty argument clears the corresponding title.
// SetPrintTitles 设置打印时重复的行和列，如 "1:2" 和 "A:B"。传入空字符串可清除对应设置。
func (s *Worksheet) SetPrintTitles(rows, cols string) error {
	if s.chartOnly {
		return s.gridError()
	}
	var refs []string
	if rows != "" {
		a, b, ok := strings.Cut(rows, ":")
		i, e1 := strconv.Atoi(a)
		j, e2 := strconv.Atoi(b)
		if !ok || e1 != nil || e2 != nil || i < 1 || j < i || j > maxRow {
			return fmt.Errorf("invalid repeated rows")
		}
		refs = append(refs, fmt.Sprintf("$%d:$%d", i, j))
	}
	if cols != "" {
		a, b, ok := strings.Cut(strings.ToUpper(cols), ":")
		i, e1 := parseRef(a + "1")
		j, e2 := parseRef(b + "1")
		if !ok || e1 != nil || e2 != nil || i.row != 1 || j.row != 1 || i.col > j.col {
			return fmt.Errorf("invalid repeated columns")
		}
		refs = append(refs, "$"+a+":$"+b)
	}
	s.titles = refs
	s.titlesChanged = true
	return nil
}

// IterRows and IterCols return each row or column in the requested rectangle,
// including blank cells. A non-nil callback error stops iteration.
// IterRows 和 IterCols 逐行或逐列返回矩形区域内的单元格，包括空白单元格。回调返回错误时停止遍历。
func (s *Worksheet) IterRows(ref string, visit func(int, []Cell) error) error {
	return s.iterAxis(ref, true, visit)
}
func (s *Worksheet) IterCols(ref string, visit func(int, []Cell) error) error {
	return s.iterAxis(ref, false, visit)
}
func (s *Worksheet) iterAxis(ref string, rows bool, visit func(int, []Cell) error) error {
	if s.chartOnly {
		return s.gridError()
	}
	if visit == nil {
		return fmt.Errorf("nil callback")
	}
	r, err := cellRegion(ref)
	if err != nil {
		return err
	}
	a, b, start, end := r.first.row, r.last.row, r.first.col, r.last.col
	if !rows {
		a, b, start, end = start, end, a, b
	}
	for i := a; i <= b; i++ {
		cells := make([]Cell, end-start+1)
		for j := start; j <= end; j++ {
			p := position{i, j}
			if !rows {
				p = position{j, i}
			}
			c, ok := s.cells[p]
			if !ok {
				c = Cell{"n", nil}
			}
			cells[j-start] = c
		}
		if err := visit(i, cells); err != nil {
			return err
		}
	}
	return nil
}
