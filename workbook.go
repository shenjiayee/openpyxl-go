package openpyxl

import (
	"fmt"
	"math"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"
)

// Workbook keeps worksheets in workbook order.
// Workbook 按工作簿中的顺序保存工作表。
type Workbook struct {
	modelData           string
	active              *Worksheet
	settings            bookSettings
	reordered           bool
	renames             [][2]string
	sheets              []*Worksheet
	styles              styleTable
	date1904            bool
	source              parts
	bookPath, stylePath string
	dataOnly            bool
}

type Worksheet struct {
	chartOnly                             bool
	state                                 string
	view                                  SheetView
	viewChanged, titlesChanged            bool
	titles                                []string
	rich                                  map[position][]TextRun
	protection                            *string
	relID                                 string
	originalIndex                         int
	rowDims, colDims                      map[int]Dimension
	page                                  PageSetup
	pageChanged, rowsChanged, colsChanged bool
	book                                  *Workbook
	file                                  string
	dirty                                 bool
	hasFormula                            bool
	pivotAreas                            []region
	changed                               map[position]bool
	extras                                sheetFeatures
	styleIDs                              map[position]int
	merges                                []region
	name                                  string
	cells                                 map[position]Cell
	rows, cols                            int
}

type position struct{ row, col int }

// Cell uses openpyxl type codes. Numbers are float64 and formulas include "=".
// Cell 使用 openpyxl 类型代码。数值使用 float64，公式包含前导等号。
type Cell struct {
	DataType string
	Value    any
}

// Formula distinguishes an Excel expression from literal text.
// Formula 用于区分 Excel 表达式和普通文本。
type Formula string

func NewWorkbook() *Workbook             { return &Workbook{} }
func (b *Workbook) Sheets() []*Worksheet { return append([]*Worksheet(nil), b.sheets...) }
func (s *Worksheet) Name() string        { return s.name }

// Size returns the last occupied row and column, or (0,0) for an empty sheet.
// Size 返回最后一个被占用的行号和列号，空工作表返回 (0, 0)。
func (s *Worksheet) Size() (int, int) { return s.rows, s.cols }

func finite(v float64) bool { return !math.IsNaN(v) && !math.IsInf(v, 0) }
func validText(v string) bool {
	return utf8.ValidString(v) && !strings.ContainsFunc(v, func(r rune) bool {
		return r < 32 && r != '\t' && r != '\r' && r != '\n' || r == 0xfffe || r == 0xffff
	})
}

func (b *Workbook) checkName(name string, except *Worksheet) error {
	if name == "" || !validText(name) || utf8.RuneCountInString(name) > 31 || strings.ContainsAny(name, "[]:*?/\\") || strings.HasPrefix(name, "'") || strings.HasSuffix(name, "'") {
		return fmt.Errorf("invalid sheet name %q", name)
	}
	for _, s := range b.sheets {
		if s != except && strings.EqualFold(s.name, name) {
			return fmt.Errorf("duplicate sheet %q", name)
		}
	}
	return nil
}
func (b *Workbook) AddSheet(name string) (*Worksheet, error) {
	if err := b.checkName(name, nil); err != nil {
		return nil, err
	}
	s := &Worksheet{rowDims: map[int]Dimension{}, colDims: map[int]Dimension{}, book: b, styleIDs: make(map[position]int), name: name, cells: make(map[position]Cell)}
	s.view = SheetView{ShowGridLines: true, Selection: "A1", Zoom: 100}
	b.sheets = append(b.sheets, s)
	return s, nil
}

const maxRow = 1048576
const maxCol = 16384

func parseRef(ref string) (position, error) {
	var p position
	i := 0
	for i < len(ref) && i < 3 {
		c := ref[i]
		if c >= 'a' && c <= 'z' {
			c -= 32
		}
		if c < 'A' || c > 'Z' {
			break
		}
		p.col = p.col*26 + int(c-'A') + 1
		i++
	}
	if i > 0 && p.col <= maxCol && i < len(ref) && ref[i] >= '1' && ref[i] <= '9' {
		row, err := strconv.Atoi(ref[i:])
		if err == nil && row <= maxRow {
			p.row = row
			return p, nil
		}
	}
	return position{}, fmt.Errorf("invalid cell reference %q", ref)
}

func (p position) appendTo(dst []byte) []byte {
	var col [16]byte
	i := len(col)
	for n := p.col; n > 0; n /= 26 {
		n--
		i--
		col[i] = byte('A' + n%26)
	}
	return strconv.AppendInt(append(dst, col[i:]...), int64(p.row), 10)
}
func (p position) String() string {
	var buf [12]byte
	return string(p.appendTo(buf[:0]))
}

func (s *Worksheet) Cell(ref string) (Cell, error) {
	if s.chartOnly {
		return Cell{}, s.gridError()
	}
	p, err := parseRef(ref)
	if err != nil {
		return Cell{}, err
	}
	if c, ok := s.cells[p]; ok {
		return c, nil
	}
	return Cell{"n", nil}, nil
}

// SetCell accepts nil, string, bool, int, float64, time.Time, time.Duration or Formula. Nil records a blank cell.
// SetCell 接受 nil、string、bool、int、float64、time.Time、time.Duration 或 Formula。nil 表示空白单元格。
func (s *Worksheet) SetCell(ref string, value any) error {
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	return s.setAt(p, value)
}
func (s *Worksheet) setAt(p position, value any) error {
	if s.chartOnly {
		return s.gridError()
	}
	for _, r := range s.pivotAreas {
		if r.contains(p) {
			return fmt.Errorf("%s: managed pivot output", p)
		}
	}
	if s.covered(p) {
		return fmt.Errorf("%s: only the top left of a merged range is writable", p)
	}
	c := Cell{"n", value}
	format := ""
	switch v := value.(type) {
	case nil:
	case int:
		if int64(v) > 1<<53 || int64(v) < -(1<<53) {
			return fmt.Errorf("%s: integer exceeds exact range", p)
		}
		c.Value = float64(v)
	case float64:
		if !finite(v) {
			return fmt.Errorf("%s: invalid number", p)
		}
	case time.Time:
		if v.Year() < 0 || v.Year() > 9999 || v.Year() == 0 && (v.Month() != 1 || v.Day() != 1) {
			return fmt.Errorf("%s: invalid Excel date", p)
		}
		c = Cell{"d", wallTime(v)}
		format = "yyyy-mm-dd hh:mm:ss.000"
		if v.Year() == 0 {
			format = "hh:mm:ss.000"
		}
	case time.Duration:
		c = Cell{"d", v.Round(time.Millisecond)}
		format = "[h]:mm:ss.000"
	case bool:
		c.DataType = "b"
	case string:
		if !validText(v) || utf8.RuneCountInString(v) > 32767 {
			return fmt.Errorf("%s: invalid text", p)
		}
		c.DataType = "s"
	case DataTableFormula:
		if err := v.validate(p); err != nil {
			return err
		}
		c = Cell{"f", v}
	case ArrayFormula:
		if err := v.validate(p); err != nil {
			return err
		}
		c = Cell{"f", v}
	case Formula:
		if len(v) < 2 || v[0] != '=' || !validText(string(v)) {
			return fmt.Errorf("%s: invalid formula", p)
		}
		c = Cell{"f", string(v)}
	default:
		return fmt.Errorf("%s: unsupported value %T", p, value)
	}
	style := s.style(p)
	if format != "" && dateKind(style.NumberFormat) != dateKind(format) {
		style.NumberFormat = format
		s.styleIDs[p] = s.book.styles.register(style)
	} else if c.DataType == "n" && value != nil && dateKind(style.NumberFormat) != 0 {
		style.NumberFormat = "General"
		s.styleIDs[p] = s.book.styles.register(style)
	}
	delete(s.rich, p)
	s.touch(p)
	s.put(p, c)
	return nil
}

func (s *Worksheet) put(p position, c Cell) {
	old := s.cells[p]
	s.cells[p] = c
	if old.DataType == "f" && formulaRef(old) != "" && formulaRef(old) != formulaRef(c) {
		s.recalculateSize()
		return
	}
	s.includeCell(p, c)
}

func formulaRef(c Cell) string {
	switch f := c.Value.(type) {
	case ArrayFormula:
		return f.Range
	case DataTableFormula:
		return f.Range
	}
	return ""
}

// Array and What-If formulas occupy their declared rectangle even when the file
// only stores the anchor. Appending must skip their entire output range.
// 即使文件只记录锚点，数组公式和模拟运算表公式也占用声明的整个矩形区域。追加行时必须跳过全部输出区域。
func (s *Worksheet) includeCell(p position, c Cell) {
	if c.DataType == "f" {
		if ref := formulaRef(c); ref != "" {
			if r, err := cellRegion(ref); err == nil {
				p = r.last
			}
		}
	}
	s.rows = max(s.rows, p.row)
	s.cols = max(s.cols, p.col)
}
func (s *Worksheet) recalculateSize() {
	s.rows, s.cols = 0, 0
	for p, c := range s.cells {
		s.includeCell(p, c)
	}
	for _, r := range s.merges {
		s.includeCell(r.last, Cell{})
	}
}
func (s *Worksheet) touch(p position) {
	s.dirty = true
	if s.file == "" {
		return
	}
	if s.changed == nil {
		s.changed = map[position]bool{}
	}
	s.changed[p] = true
}
