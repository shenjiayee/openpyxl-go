package openpyxl

import (
	"encoding/xml"
	"fmt"
	"sort"
	"strconv"
	"strings"
)

// Dimension uses points for row heights and Excel character units for column widths.
// Dimension 的行高以磅为单位，列宽采用 Excel 的字符宽度单位。
type Dimension struct {
	Size         float64
	Hidden       bool
	OutlineLevel int
}

func (s *Worksheet) RowDimension(row int) Dimension    { return s.rowDims[row] }
func (s *Worksheet) ColumnDimension(col int) Dimension { return s.colDims[col] }
func validDimension(d Dimension, limit float64) bool {
	return finite(d.Size) && d.Size >= 0 && d.Size <= limit && d.OutlineLevel >= 0 && d.OutlineLevel <= 7
}
func (s *Worksheet) SetRowDimension(row int, d Dimension) error {
	if s.chartOnly {
		return s.gridError()
	}
	if row < 1 || row > maxRow || !validDimension(d, 409.5) {
		return fmt.Errorf("invalid row dimension")
	}
	s.rowDims[row] = d
	s.dirty = true
	return nil
}
func (s *Worksheet) SetColumnDimension(col int, d Dimension) error {
	if s.chartOnly {
		return s.gridError()
	}
	if col < 1 || col > maxCol || !validDimension(d, 255) {
		return fmt.Errorf("invalid column dimension")
	}
	s.colDims[col] = d
	s.colsChanged = true
	return nil
}
func (s *Worksheet) GroupRows(start, end, level int, hidden bool) error {
	return s.group(true, start, end, level, hidden)
}
func (s *Worksheet) GroupCols(start, end, level int, hidden bool) error {
	return s.group(false, start, end, level, hidden)
}
func (s *Worksheet) group(rows bool, start, end, level int, hidden bool) error {
	if s.chartOnly {
		return s.gridError()
	}
	dims, limit := s.colDims, maxCol
	if rows {
		dims, limit = s.rowDims, maxRow
	}
	if start < 1 || start > end || end > limit || level < 0 || level > 7 {
		return fmt.Errorf("invalid outline range")
	}
	for i := start; i <= end; i++ {
		d := dims[i]
		d.OutlineLevel = level
		d.Hidden = hidden
		dims[i] = d
	}
	if rows {
		s.dirty = true
	} else {
		s.colsChanged = true
	}
	return nil
}

func (d Dimension) attrs(row bool) string {
	attrs := ""
	if d.Hidden {
		attrs += ` hidden="1"`
	}
	if d.OutlineLevel > 0 {
		attrs += fmt.Sprintf(` outlineLevel="%d"`, d.OutlineLevel)
	}
	if d.Size > 0 {
		if row {
			attrs += fmt.Sprintf(` ht="%g" customHeight="1"`, d.Size)
		} else {
			attrs += fmt.Sprintf(` width="%g" customWidth="1"`, d.Size)
		}
	}
	return attrs
}

func (s *Worksheet) rowKeys() []position {
	keys := sortedPositions(s.cells)
	if len(s.rowDims) == 0 {
		return keys
	}
	for n := range s.rowDims {
		keys = append(keys, position{n, 0})
	}
	sort.Slice(keys, func(i, j int) bool {
		return keys[i].row < keys[j].row || keys[i].row == keys[j].row && keys[i].col < keys[j].col
	})
	return keys
}

type PageMargins struct {
	Left   float64 `xml:"left,attr"`
	Right  float64 `xml:"right,attr"`
	Top    float64 `xml:"top,attr"`
	Bottom float64 `xml:"bottom,attr"`
	Header float64 `xml:"header,attr"`
	Footer float64 `xml:"footer,attr"`
}

type PageSetup struct {
	Orientation               string       `xml:"orientation,attr,omitempty"`
	PaperSize                 int          `xml:"paperSize,attr,omitempty"`
	FitWidth                  int          `xml:"fitToWidth,attr"`
	FitHeight                 int          `xml:"fitToHeight,attr"`
	Margins                   *PageMargins `xml:"-"`
	Header, Footer, PrintArea string       `xml:"-"`
	RowBreaks, ColumnBreaks   []int        `xml:"-"`
}

func (s *Worksheet) PageSetup() PageSetup {
	p := s.page
	if p.Margins != nil {
		v := *p.Margins
		p.Margins = &v
	}
	p.RowBreaks = append([]int(nil), p.RowBreaks...)
	p.ColumnBreaks = append([]int(nil), p.ColumnBreaks...)
	return p
}
func (s *Worksheet) SetPageSetup(p PageSetup) error {
	if s.chartOnly {
		return s.gridError()
	}
	if !validOption(p.Orientation, "landscape portrait default") || p.PaperSize < 0 || p.FitWidth < 0 || p.FitHeight < 0 || !validText(p.Header+p.Footer) || p.PrintArea != "" && !validRange(p.PrintArea) {
		return fmt.Errorf("invalid page setup")
	}
	if m := p.Margins; m != nil {
		for _, v := range []float64{m.Left, m.Right, m.Top, m.Bottom, m.Header, m.Footer} {
			if !finite(v) || v < 0 {
				return fmt.Errorf("invalid margin")
			}
		}
	}
	for _, i := range p.RowBreaks {
		if i < 1 || i >= maxRow {
			return fmt.Errorf("invalid row break")
		}
	}
	for _, i := range p.ColumnBreaks {
		if i < 1 || i >= maxCol {
			return fmt.Errorf("invalid column break")
		}
	}
	s.page = p
	s.page = s.PageSetup()
	s.pageChanged = true
	return nil
}

type breakXML struct {
	ID int `xml:"id,attr"`
}
type dimXML struct {
	Index  int     `xml:"r,attr"`
	Min    int     `xml:"min,attr"`
	Max    int     `xml:"max,attr"`
	Height float64 `xml:"ht,attr"`
	Width  float64 `xml:"width,attr"`
	Hidden bool    `xml:"hidden,attr"`
	Level  int     `xml:"outlineLevel,attr"`
}
type layoutXML struct {
	Rows      []dimXML     `xml:"sheetData>row"`
	Cols      []dimXML     `xml:"cols>col"`
	Page      PageSetup    `xml:"pageSetup"`
	Margins   *PageMargins `xml:"pageMargins"`
	Header    string       `xml:"headerFooter>oddHeader"`
	Footer    string       `xml:"headerFooter>oddFooter"`
	RowBreaks []breakXML   `xml:"rowBreaks>brk"`
	ColBreaks []breakXML   `xml:"colBreaks>brk"`
}

func (s *Worksheet) readLayout(info layoutXML) error {
	for _, v := range info.Rows {
		if v.Index > 0 && (v.Height != 0 || v.Hidden || v.Level != 0) {
			s.rowDims[v.Index] = Dimension{v.Height, v.Hidden, v.Level}
		}
	}
	for _, v := range info.Cols {
		if v.Min < 1 || v.Max > maxCol || v.Min > v.Max {
			return fmt.Errorf("invalid column range")
		}
		for i := v.Min; i <= v.Max; i++ {
			s.colDims[i] = Dimension{v.Width, v.Hidden, v.Level}
		}
	}
	s.page = info.Page
	s.page.Margins = info.Margins
	s.page.Header = info.Header
	s.page.Footer = info.Footer
	for _, br := range info.RowBreaks {
		s.page.RowBreaks = append(s.page.RowBreaks, br.ID)
	}
	for _, br := range info.ColBreaks {
		s.page.ColumnBreaks = append(s.page.ColumnBreaks, br.ID)
	}
	return nil
}

func element(tag string, v any) (string, error) {
	var buf strings.Builder
	enc := xml.NewEncoder(&buf)
	if err := enc.EncodeElement(v, xml.StartElement{Name: xml.Name{Local: tag}}); err != nil {
		return "", err
	}
	if err := enc.Close(); err != nil {
		return "", err
	}
	return buf.String(), nil
}

func (s *Worksheet) writeLayout(d *document) error {
	if s.colsChanged || s.file == "" && len(s.colDims) > 0 {
		var buf strings.Builder
		for i := 1; i <= maxCol; i++ {
			v, ok := s.colDims[i]
			if !ok {
				continue
			}
			start := i
			for i < maxCol {
				next, ok := s.colDims[i+1]
				if !ok || v != next {
					break
				}
				i++
			}
			fmt.Fprintf(&buf, `<col min="%d" max="%d"%s/>`, start, i, v.attrs(false))
		}
		if buf.Len() > 0 {
			d.put("cols", "<cols>"+buf.String()+"</cols>")
		} else {
			d.put("cols", "")
		}
	}
	if !s.pageChanged {
		return nil
	}
	p := s.page
	raw, err := element("pageSetup", p)
	if err != nil {
		return err
	}
	d.put("pageSetup", raw)
	if p.Margins != nil {
		raw, err := element("pageMargins", p.Margins)
		if err != nil {
			return err
		}
		d.put("pageMargins", raw)
	}
	if p.FitWidth > 0 || p.FitHeight > 0 {
		src := d.get("sheetPr")
		if src == "" {
			src = "<sheetPr/>"
		}
		props, err := splitXML(src)
		if err != nil {
			return err
		}
		props.put("pageSetUpPr", `<pageSetUpPr fitToPage="1"/>`)
		d.put("sheetPr", props.String())
	}
	d.put("headerFooter", "<headerFooter><oddHeader>"+escape(p.Header)+"</oddHeader><oddFooter>"+escape(p.Footer)+"</oddFooter></headerFooter>")
	for _, b := range []struct {
		tag   string
		ids   []int
		limit int
	}{{"rowBreaks", p.RowBreaks, maxCol}, {"colBreaks", p.ColumnBreaks, maxRow}} {
		if len(b.ids) == 0 {
			d.put(b.tag, "")
			continue
		}
		var buf strings.Builder
		fmt.Fprintf(&buf, `<%s count="%d" manualBreakCount="%d">`, b.tag, len(b.ids), len(b.ids))
		for _, id := range b.ids {
			fmt.Fprintf(&buf, `<brk id="%d" min="0" max="%d" man="1"/>`, id, b.limit-1)
		}
		d.put(b.tag, buf.String()+"</"+b.tag+">")
	}
	return nil
}

func absolute(ref string) string {
	p, _ := parseRef(ref)
	n := strconv.Itoa(p.row)
	return "$" + strings.TrimSuffix(p.String(), n) + "$" + n
}
