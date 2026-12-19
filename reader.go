package openpyxl

import (
	"archive/zip"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"strconv"
	"strings"
	"time"
)

type relationship struct {
	ID     string `xml:"Id,attr"`
	Target string `xml:"Target,attr"`
	Kind   string `xml:"Type,attr"`
	Mode   string `xml:"TargetMode,attr"`
}

type richText struct {
	Text string   `xml:"t"`
	Runs []runXML `xml:"r"`
}

func (t richText) String() string {
	var b strings.Builder
	b.WriteString(t.Text)
	for _, r := range t.Runs {
		b.WriteString(r.Text)
	}
	return b.String()
}

type rawCell struct {
	Style   int       `xml:"s,attr"`
	Ref     string    `xml:"r,attr"`
	Type    string    `xml:"t,attr"`
	Value   *string   `xml:"v"`
	Inline  *richText `xml:"is"`
	Formula *struct {
		Type  string `xml:"t,attr"`
		Text  string `xml:",chardata"`
		Index *int   `xml:"si,attr"`
		DataTableFormula
	} `xml:"f"`
}

func (c *rawCell) UnmarshalXML(decoder *xml.Decoder, start xml.StartElement) error {
	// Worksheet cell attributes are unqualified. encoding/xml otherwise
	// matches by local name, so xmlns:r can overwrite the cell coordinate.
	// 工作表单元格属性没有命名空间。encoding/xml 默认按局部名称匹配，可能把 xmlns:r 误当成坐标属性 r。
	for _, attr := range start.Attr {
		if attr.Name.Space == "" {
			continue
		}
		attrs := make([]xml.Attr, 0, len(start.Attr))
		for _, attr := range start.Attr {
			if attr.Name.Space == "" {
				attrs = append(attrs, attr)
			}
		}
		start.Attr = attrs
		break
	}
	type cellFields rawCell
	return decoder.DecodeElement((*cellFields)(c), &start)
}

func part(z *zip.ReadCloser, name string, out any) error {
	f, err := z.Open(name)
	if err != nil {
		return err
	}
	defer f.Close()
	if err := xml.NewDecoder(f).Decode(out); err != nil {
		return fmt.Errorf("%s: %w", name, err)
	}
	return nil
}

func relationships(z *zip.ReadCloser, source string) (map[string]relationship, error) {
	dir, base := path.Split(source)
	var doc struct {
		XMLName xml.Name       `xml:"Relationships"`
		Items   []relationship `xml:"Relationship"`
	}
	if err := part(z, path.Join(dir, "_rels", base+".rels"), &doc); err != nil {
		return nil, err
	}
	results := map[string]relationship{}
	for _, r := range doc.Items {
		if r.Mode == "External" {
			continue
		}
		if strings.HasPrefix(r.Target, "/") {
			r.Target = path.Clean(r.Target)[1:]
		} else {
			r.Target = path.Join(dir, r.Target)
		}
		results[r.ID] = r
	}
	return results, nil
}

// LoadWorkbook reads worksheet values and formula text into memory.
// LoadWorkbook 将工作表的值和公式文本读入内存。
func LoadWorkbook(filename string) (*Workbook, error) {
	return LoadWithOptions(filename, ReadOptions{})
}

// ReadOptions controls whether formula expressions or cached results are returned.
// ReadOptions 控制读取公式表达式还是缓存结果。
type ReadOptions struct {
	DataOnly bool
	// MaxUncompressedBytes limits the combined uncompressed ZIP entry sizes.
	// Zero disables the limit.
	// MaxUncompressedBytes 限制所有 ZIP 条目的解压后总字节数。设为 0 可取消限制。
	MaxUncompressedBytes uint64
}

// LoadWithOptions loads an editable workbook. DataOnly discards formula text.
// LoadWithOptions 加载可编辑的工作簿。启用 DataOnly 会丢弃公式文本。
func LoadWithOptions(filename string, options ReadOptions) (*Workbook, error) {
	r, err := OpenReadOnly(filename, options)
	if err != nil {
		return nil, err
	}
	defer r.Close()
	r.book.source, err = snapshot(r.z)
	if err != nil {
		return nil, err
	}
	r.book.dataOnly = options.DataOnly
	for _, s := range r.book.sheets {
		if s.chartOnly {
			continue
		}
		err := r.scan(s, func(row int, cells []RowCell) error {
			for _, c := range cells {
				p := position{row, c.Column}
				s.put(p, c.Cell)
				s.setRuns(p, c.Runs)
				if c.DataType == "f" {
					s.hasFormula = true
				}
				if c.styleID != 0 {
					s.styleIDs[p] = c.styleID
				}
				if c.DataType == "d" && dateKind(c.Style.NumberFormat) == 0 {
					style := c.Style
					style.NumberFormat = "yyyy-mm-dd hh:mm:ss.000"
					if t, ok := c.Value.(time.Time); ok && t.Year() == 0 {
						style.NumberFormat = "hh:mm:ss.000"
					}
					s.styleIDs[p] = r.book.styles.register(style)
				}
			}
			return nil
		}, s.MergeCells)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", s.name, err)
		}
	}
	for _, s := range r.book.sheets {
		s.dirty = false
		if err := s.readFeatures(); err != nil {
			return nil, err
		}
	}
	if err := r.book.loadProperties(); err != nil {
		return nil, err
	}
	return r.book, nil
}

// OpenReadOnly opens a file for streaming. Call Close when finished.
// OpenReadOnly 打开文件供流式读取，使用完毕后应调用 Close。
func OpenReadOnly(filename string, options ReadOptions) (*ReadOnlyWorkbook, error) {
	z, err := zip.OpenReader(filename)
	if err != nil {
		return nil, err
	}
	if options.MaxUncompressedBytes > 0 {
		remaining := options.MaxUncompressedBytes
		for _, f := range z.File {
			if f.UncompressedSize64 > remaining {
				z.Close()
				return nil, fmt.Errorf("workbook exceeds uncompressed size limit (%d bytes)", options.MaxUncompressedBytes)
			}
			remaining -= f.UncompressedSize64
		}
	}
	r := &ReadOnlyWorkbook{z: z, book: NewWorkbook(), parts: map[string]string{}, options: options}
	if err := r.metadata(); err != nil {
		z.Close()
		return nil, err
	}
	return r, nil
}

func (r *ReadOnlyWorkbook) metadata() error {
	z := r.z
	b := r.book
	root, err := relationships(z, "")
	if err != nil {
		return err
	}
	var bookPath string
	for _, r := range root {
		if strings.HasSuffix(r.Kind, "/officeDocument") {
			bookPath = r.Target
		}
	}
	if bookPath == "" {
		return fmt.Errorf("missing workbook relationship")
	}
	var doc struct {
		XMLName    xml.Name `xml:"workbook"`
		Properties struct {
			Mac bool `xml:"date1904,attr"`
		} `xml:"workbookPr"`
		View struct {
			Index int `xml:"activeTab,attr"`
		} `xml:"bookViews>workbookView"`
		Sheets []struct {
			State string `xml:"state,attr"`
			Name  string `xml:"name,attr"`
			ID    string `xml:"id,attr"`
		} `xml:"sheets>sheet"`
	}
	if err := part(z, bookPath, &doc); err != nil {
		return err
	}
	if len(doc.Sheets) == 0 {
		return fmt.Errorf("workbook contains no sheets")
	}
	rels, err := relationships(z, bookPath)
	if err != nil {
		return err
	}
	b.bookPath = bookPath
	b.date1904 = doc.Properties.Mac
	var shared []string
	for _, rel := range rels {
		if strings.HasSuffix(rel.Kind, "/styles") {
			f, err := z.Open(rel.Target)
			if err != nil {
				return err
			}
			data, err := io.ReadAll(f)
			f.Close()
			if err != nil {
				return err
			}
			b.stylePath = rel.Target
			if err := b.styles.load(data); err != nil {
				return err
			}
		}
		if strings.HasSuffix(rel.Kind, "/sharedStrings") {
			var table struct {
				XMLName xml.Name   `xml:"sst"`
				Items   []richText `xml:"si"`
			}
			if err := part(z, rel.Target, &table); err != nil {
				return err
			}
			for _, t := range table.Items {
				if len(t.Runs) > 0 {
					if r.rich == nil {
						r.rich = map[int][]TextRun{}
					}
					r.rich[len(shared)] = t.textRuns()
				}
				shared = append(shared, t.String())
			}
		}
	}
	r.styleKinds = make([]int, max(1, len(b.styles.values)))
	for i, style := range b.styles.values {
		r.styleKinds[i] = dateKind(style.NumberFormat)
	}
	r.shared = shared
	for _, item := range doc.Sheets {
		rel := rels[item.ID]
		isChart := pathKind(rel.Kind) == "chartsheet"
		if !isChart && !strings.HasSuffix(rel.Kind, "/worksheet") {
			return fmt.Errorf("%q: missing or unsupported worksheet relationship %q", item.Name, item.ID)
		}
		if _, err := b.AddSheet(item.Name); err != nil {
			return err
		}
		r.parts[item.Name] = rel.Target
		s := b.sheets[len(b.sheets)-1]
		s.chartOnly = isChart
		s.state = item.State
		s.file = rel.Target
		s.relID = item.ID
		s.originalIndex = len(b.sheets) - 1
		if s.originalIndex == doc.View.Index && s.Visibility() == "visible" {
			b.active = s
		}
	}
	return nil
}

func (c rawCell) decode(shared []string) (Cell, error) {
	if f := c.Formula; f != nil {
		if f.Type == "dataTable" {
			return Cell{"f", f.DataTableFormula}, nil
		}
		if f.Type == "array" {
			return Cell{"f", ArrayFormula{f.Range, "=" + f.Text}}, nil
		}
		if f.Type != "" && f.Type != "normal" {
			return Cell{}, fmt.Errorf("unsupported formula type %q", f.Type)
		}
		return Cell{"f", "=" + f.Text}, nil
	}
	if c.Type == "inlineStr" && c.Inline != nil {
		return Cell{"s", c.Inline.String()}, nil
	}
	if c.Value == nil {
		return Cell{"n", nil}, nil
	}
	v := *c.Value
	switch c.Type {
	case "d":
		t, err := parseISO(v)
		return Cell{"d", t}, err
	case "str":
		return Cell{"s", v}, nil
	case "e":
		return Cell{"e", v}, nil
	case "s":
		i, err := strconv.Atoi(v)
		if err == nil && i >= 0 && i < len(shared) {
			return Cell{"s", shared[i]}, nil
		}
	case "b":
		switch v {
		case "1", "true":
			return Cell{"b", true}, nil
		case "0", "false":
			return Cell{"b", false}, nil
		}
	case "", "n":
		if v == "" {
			return Cell{"n", nil}, nil
		}
		n, err := strconv.ParseFloat(v, 64)
		if err == nil && finite(n) {
			return Cell{"n", n}, nil
		}
	}
	return Cell{}, fmt.Errorf("invalid or unsupported cell type %q with value %q", c.Type, v)
}
