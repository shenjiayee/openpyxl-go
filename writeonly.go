package openpyxl

import (
	"archive/zip"
	"bufio"
	"fmt"
	"io"
	"sort"
	"strconv"
)

// WriteOnlyWorkbook sends completed rows directly to a ZIP stream.
// Call StartSheet before Append. Close finalizes the ZIP but not its underlying writer.
// WriteOnlyWorkbook 将写完的行直接发送到 ZIP 流。调用 Append 前先调用 StartSheet。
// Close 完成 ZIP 归档，底层写入器由调用方管理。
type WriteOnlyWorkbook struct {
	book    *Workbook
	z       *zip.Writer
	current *Worksheet
	dst     *bufio.Writer
	err     error
	closed  bool
}

func NewWriteOnly(dst io.Writer) *WriteOnlyWorkbook {
	return &WriteOnlyWorkbook{book: NewWorkbook(), z: zip.NewWriter(dst)}
}
func (w *WriteOnlyWorkbook) finish() error {
	if w.err != nil {
		return w.err
	}
	if w.dst != nil {
		w.dst.WriteString("</sheetData></worksheet>")
		w.err = w.dst.Flush()
		w.dst = nil
	}
	return w.err
}

func (w *WriteOnlyWorkbook) StartSheet(name string) error {
	if w.closed {
		return io.ErrClosedPipe
	}
	// 先验证新页名称。结束当前 ZIP 条目后无法回退，名称错误时应允许继续追加原页。
	// Validate the name before closing the current ZIP entry so a rejected name
	// leaves the current sheet available for appends.
	if err := w.book.checkName(name, nil); err != nil {
		return err
	}
	if err := w.finish(); err != nil {
		return err
	}
	s, err := w.book.AddSheet(name)
	if err != nil {
		return err
	}
	dst, err := w.z.Create(fmt.Sprintf("xl/worksheets/sheet%d.xml", len(w.book.sheets)))
	if err != nil {
		w.err = err
		return err
	}
	w.current = s
	w.dst = bufio.NewWriter(dst)
	w.dst.WriteString(`<worksheet xmlns="` + mainNS + `"><sheetData>`)
	return nil
}

type StyledValue struct {
	Value any
	Style Style
}

func (w *WriteOnlyWorkbook) Append(values ...any) error {
	if w.closed {
		return io.ErrClosedPipe
	}
	if w.err != nil {
		return w.err
	}
	s := w.current
	if s == nil {
		return fmt.Errorf("call StartSheet first")
	}
	if len(values) > maxCol || s.rows >= maxRow {
		return fmt.Errorf("row exceeds worksheet")
	}
	n := s.rows + 1
	clear(s.cells)
	clear(s.styleIDs)
	for i, v := range values {
		p := position{n, i + 1}
		styled, ok := v.(StyledValue)
		if ok {
			v = styled.Value
		}
		if err := s.setAt(p, v); err != nil {
			s.rows = n - 1
			return err
		}
		if ok {
			if err := s.SetStyle(p.String(), styled.Style); err != nil {
				s.rows = n - 1
				return err
			}
		}
	}
	if len(values) == 0 {
		fmt.Fprintf(w.dst, `<row r="%d"/>`, n)
	} else {
		w.dst.WriteString(`<row r="`)
		w.dst.Write(strconv.AppendInt(w.dst.AvailableBuffer(), int64(n), 10))
		w.dst.WriteString(`">`)
		for i := range values {
			s.writeCell(w.dst, position{n, i + 1})
		}
		w.dst.WriteString("</row>")
	}
	s.rows = n
	clear(s.cells)
	clear(s.styleIDs)
	w.err = w.dst.Flush()
	return w.err
}

func (w *WriteOnlyWorkbook) Close() error {
	if w.closed {
		return w.err
	}
	w.closed = true
	if err := w.finish(); err != nil {
		return err
	}
	if w.current == nil {
		w.err = fmt.Errorf("no sheets")
		return w.err
	}
	pending := map[string]func(io.Writer) error{}
	p, err := w.book.build(pending)
	if err != nil {
		w.err = err
		return err
	}
	var names []string
	for name := range p {
		if pending[name] == nil {
			names = append(names, name)
		}
	}
	sort.Strings(names)
	for _, name := range names {
		dst, err := w.z.Create(name)
		if err != nil {
			w.err = err
			return err
		}
		if _, err := io.WriteString(dst, p[name]); err != nil {
			w.err = err
			return err
		}
	}
	w.err = w.z.Close()
	return w.err
}
