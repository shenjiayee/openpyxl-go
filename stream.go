package openpyxl

import (
	"archive/zip"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"strconv"
)

// ReadOnlyWorkbook holds workbook metadata and shared strings, and opens sheets on demand.
// ReadOnlyWorkbook 保存工作簿元数据和共享字符串，按需打开工作表。
type ReadOnlyWorkbook struct {
	rich       map[int][]TextRun
	z          *zip.ReadCloser
	styleKinds []int
	book       *Workbook
	parts      map[string]string
	shared     []string
	options    ReadOptions
}

// RowCell identifies a physically present cell with a one-based column index.
// RowCell 表示文件中实际存储的单元格，列号从 1 开始。
type RowCell struct {
	Runs   []TextRun
	Column int
	Cell
	Style   Style
	styleID int
}

func (r *ReadOnlyWorkbook) Close() error {
	if r.z == nil {
		return nil
	}
	err := r.z.Close()
	r.z = nil
	return err
}

func (r *ReadOnlyWorkbook) SheetNames() []string {
	names := make([]string, len(r.book.sheets))
	for i, s := range r.book.sheets {
		names[i] = s.name
	}
	return names
}

// Rows visits stored rows in file order. Gaps are represented by row and column indices.
// Returning an error stops iteration immediately. Each call starts a fresh scan.
// Rows 按文件顺序访问已保存的行，行列编号的间隔反映空缺位置。
// 回调返回错误时立即停止。每次调用都会重新扫描。
func (r *ReadOnlyWorkbook) Rows(name string, visit func(row int, cells []RowCell) error) error {
	if visit == nil {
		return fmt.Errorf("nil row callback")
	}
	for _, s := range r.book.sheets {
		if s.name == name {
			if s.chartOnly {
				return s.gridError()
			}
			return r.scan(s, visit, nil)
		}
	}
	return fmt.Errorf("unknown worksheet %q", name)
}

type rawRow struct {
	Index int       `xml:"r,attr"`
	Cells []rawCell `xml:"c"`
}

func (r *ReadOnlyWorkbook) scan(s *Worksheet, visit func(int, []RowCell) error, merge func(string) error) error {
	if r.z == nil {
		return os.ErrClosed
	}
	f, err := r.z.Open(r.parts[s.name])
	if err != nil {
		return err
	}
	defer f.Close()
	dec := xml.NewDecoder(f)
	shared := map[int]sharedFormula{}
	row := 0
	var stack []string
	root, hasData := false, false
	for {
		token, err := dec.Token()
		if err == io.EOF {
			if !root || !hasData {
				return fmt.Errorf("missing worksheet or sheetData")
			}
			return nil
		}
		if err != nil {
			return err
		}
		switch start := token.(type) {
		case xml.EndElement:
			stack = stack[:len(stack)-1]
		case xml.StartElement:
			name := start.Name.Local
			if len(stack) == 0 {
				if root || name != "worksheet" {
					return fmt.Errorf("expected worksheet")
				}
				root = true
			}
			if len(stack) == 1 && name == "sheetData" {
				hasData = true
			}
			// 仅处理 sheetData 直属的行，避免把扩展中的同名元素当成数据。
			// DecodeElement 会读完整个行节点，后面的 continue 跳过常规入栈步骤。
			// Accept only direct rows of sheetData to exclude similarly named extensions.
			// DecodeElement consumes the closing tag too, so continue without pushing the row.
			if len(stack) == 2 && stack[1] == "sheetData" && name == "row" {
				var line rawRow
				if err := dec.DecodeElement(&line, &start); err != nil {
					return err
				}
				row++
				if line.Index != 0 {
					row = line.Index
				}
				if row < 1 || row > maxRow {
					return fmt.Errorf("invalid row %d", row)
				}
				cells, err := r.decodeRow(row, line.Cells, shared)
				if err != nil {
					return err
				}
				if err := visit(row, cells); err != nil {
					return err
				}
				continue
			}
			if merge != nil && len(stack) == 2 && stack[1] == "mergeCells" && name == "mergeCell" {
				var item struct {
					Ref string `xml:"ref,attr"`
				}
				if err := dec.DecodeElement(&item, &start); err != nil {
					return err
				}
				if err := merge(item.Ref); err != nil {
					return err
				}
				continue
			}
			stack = append(stack, name)
		}
	}
}

func (r *ReadOnlyWorkbook) decodeRow(row int, raw []rawCell, shared map[int]sharedFormula) ([]RowCell, error) {
	cells := make([]RowCell, 0, len(raw))
	col := 0
	for _, v := range raw {
		col++
		if v.Ref != "" {
			p, err := parseRef(v.Ref)
			if err != nil {
				return nil, err
			}
			if p.row != row {
				return nil, fmt.Errorf("%s outside row %d", v.Ref, row)
			}
			col = p.col
		}
		if col > maxCol {
			return nil, fmt.Errorf("too many columns")
		}
		p := position{row, col}
		if v.Style < 0 || v.Style >= len(r.styleKinds) {
			return nil, fmt.Errorf("%s: invalid style %d", p, v.Style)
		}
		style := r.book.styles.get(v.Style)
		if r.options.DataOnly {
			v.Formula = nil
		} else if f := v.Formula; f != nil && f.Type == "shared" {
			if f.Index == nil || *f.Index < 0 {
				return nil, fmt.Errorf("%s: missing shared formula index", p)
			}
			if f.Text != "" {
				shared[*f.Index] = sharedFormula{p, f.Text}
			} else {
				master, ok := shared[*f.Index]
				if !ok {
					return nil, fmt.Errorf("%s: missing shared formula master", p)
				}
				text, err := master.translate(p)
				if err != nil {
					return nil, err
				}
				f.Text = text
			}
			f.Type = "normal"
		}
		c, err := v.decode(r.shared)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", p, err)
		}
		if a, ok := c.Value.(ArrayFormula); ok {
			if err := a.validate(p); err != nil {
				return nil, err
			}
		}
		if n, ok := c.Value.(float64); ok {
			if kind := r.styleKinds[v.Style]; kind != 0 {
				value, err := serialDate(n, r.book.date1904, kind)
				if err != nil {
					return nil, fmt.Errorf("%s: %w", p, err)
				}
				c = Cell{"d", value}
			}
		}
		var runs []TextRun
		if v.Inline != nil {
			runs = v.Inline.textRuns()
		} else if v.Type == "s" && v.Value != nil {
			idx, _ := strconv.Atoi(*v.Value)
			runs = append([]TextRun(nil), r.rich[idx]...)
		}
		cells = append(cells, RowCell{runs, col, c, style, v.Style})
	}
	return cells, nil
}
