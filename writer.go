package openpyxl

import (
	"archive/zip"
	"bufio"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"time"
)

const (
	mainNS   = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
	relNS    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	relStart = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
)

// Save creates a new file and refuses to overwrite existing files.
// Save 创建新文件，目标文件已存在时返回错误。
func (b *Workbook) Save(filename string) error {
	if b.HasMacros() && !strings.EqualFold(filepath.Ext(filename), ".xlsm") {
		return fmt.Errorf("macro-enabled workbook requires .xlsm")
	}
	// 用排他创建把存在性检查与创建合为一步。只有创建成功才进入后续的失败清理，
	// 因此遇到重名文件时不会误删已有数据。
	// Exclusive creation checks for a name collision and creates the file in one step.
	// Only a successful create reaches error cleanup, protecting pre-existing files.
	f, err := os.OpenFile(filename, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0666)
	if err != nil {
		return err
	}
	err = b.Write(f)
	if closeErr := f.Close(); err == nil {
		err = closeErr
	}
	if err != nil {
		os.Remove(filename)
	}
	return err
}

// Write emits a new XLSX archive containing worksheet data, merges and cell styles.
// Write 输出包含工作表数据、合并区域和单元格样式的 XLSX 归档。
func (b *Workbook) Write(w io.Writer) error {
	if len(b.sheets) == 0 {
		return fmt.Errorf("workbook needs at least one worksheet")
	}
	pending := map[string]func(io.Writer) error{}
	p, err := b.build(pending)
	if err != nil {
		return err
	}
	names := make([]string, 0, len(p))
	for name := range p {
		names = append(names, name)
	}
	sort.Strings(names)
	z := zip.NewWriter(w)
	for _, name := range names {
		dst, err := z.Create(name)
		if err != nil {
			return err
		}
		if write := pending[name]; write != nil {
			if err := write(dst); err != nil {
				return err
			}
			continue
		}
		if _, err := io.WriteString(dst, p[name]); err != nil {
			return err
		}
	}
	return z.Close()
}

func (s *Worksheet) sheetTemplate() document {
	d := document{head: `<worksheet xmlns="` + mainNS + `">`, tail: "</worksheet>"}
	d.put("sheetData", "")
	if len(s.merges) > 0 {
		var out strings.Builder
		fmt.Fprintf(&out, `<mergeCells count="%d">`, len(s.merges))
		for _, ref := range s.MergedRanges() {
			fmt.Fprintf(&out, `<mergeCell ref="%s"/>`, ref)
		}
		out.WriteString("</mergeCells>")
		d.put("mergeCells", out.String())
	}
	return d
}

func (s *Worksheet) writeSheet(dst io.Writer) error { return s.writeTemplate(dst, s.sheetTemplate()) }

func (s *Worksheet) writeTemplate(dst io.Writer, d document) error {
	out := bufio.NewWriter(dst)
	out.WriteString(d.head)
	for _, block := range d.blocks {
		if block.tag == "sheetData" {
			s.writeData(out)
		} else {
			out.WriteString(block.raw)
		}
	}
	out.WriteString(d.tail)
	return out.Flush()
}
func (s *Worksheet) writeData(out *bufio.Writer) {
	out.WriteString("<sheetData>")
	s.writeRows(out)
	out.WriteString("</sheetData>")
}
func (s *Worksheet) writeRows(out *bufio.Writer) {
	keys := s.rowKeys()
	row := 0
	for _, p := range keys {
		if row != p.row {
			if row != 0 {
				out.WriteString("</row>")
			}
			row = p.row
			fmt.Fprintf(out, `<row r="%d"%s>`, row, s.rowDims[row].attrs(true))
		}
		if p.col == 0 {
			continue
		}
		s.writeCell(out, p)
	}
	if row != 0 {
		out.WriteString("</row>")
	}
}

func (s *Worksheet) writeCell(out *bufio.Writer, p position) {
	c := s.cells[p]
	out.WriteString(`<c r="`)
	out.Write(p.appendTo(out.AvailableBuffer()))
	out.WriteByte('"')
	if id := s.styleIDs[p]; id != 0 {
		fmt.Fprintf(out, ` s="%d"`, id)
	}
	switch c.DataType {
	case "d":
		serial := excelNumber(c.Value, s.book.date1904)
		// The first day of the epoch would be interpreted as a time without a date.
		// 日期基准日的序号会被解释为纯时间，因此使用 ISO 格式保留日期部分。
		if t, ok := c.Value.(time.Time); ok && t.Year() != 0 && serial >= 0 && serial < 1 {
			fmt.Fprintf(out, ` t="d"><v>%s</v></c>`, t.Format("2006-01-02T15:04:05.000"))
		} else {
			fmt.Fprintf(out, "><v>%s</v></c>", strconv.FormatFloat(serial, 'f', -1, 64))
		}
	case "s":
		if runs := s.rich[p]; len(runs) > 0 {
			out.WriteString(` t="inlineStr"><is>`)
			out.WriteString(richXML(runs))
			out.WriteString("</is></c>")
			return
		}
		out.WriteString(` t="inlineStr"><is><t xml:space="preserve">`)
		xml.EscapeText(out, []byte(c.Value.(string)))
		out.WriteString("</t></is></c>")
	case "f":
		if dt, ok := c.Value.(DataTableFormula); ok {
			raw, _ := element("f", dt)
			out.WriteByte('>')
			out.WriteString(setAttr(raw, "t", "dataTable"))
			out.WriteString("</c>")
			return
		}
		if a, ok := c.Value.(ArrayFormula); ok {
			fmt.Fprintf(out, `><f t="array" ref="%s">`, a.Range)
			xml.EscapeText(out, []byte(a.Formula[1:]))
		} else {
			out.WriteString("><f>")
			xml.EscapeText(out, []byte(c.Value.(string)[1:]))
		}
		out.WriteString("</f></c>")
	case "b":
		if c.Value == true {
			out.WriteString(` t="b"><v>1</v></c>`)
		} else {
			out.WriteString(` t="b"><v>0</v></c>`)
		}
	case "e":
		out.WriteString(` t="e"><v>`)
		xml.EscapeText(out, []byte(c.Value.(string)))
		out.WriteString("</v></c>")
	case "n":
		if c.Value == nil {
			out.WriteString("/>")
		} else {
			out.WriteString("><v>")
			out.Write(strconv.AppendFloat(out.AvailableBuffer(), c.Value.(float64), 'f', -1, 64))
			out.WriteString("</v></c>")
		}
	}
}
