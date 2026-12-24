package openpyxl

import (
	"archive/zip"
	"bufio"
	"encoding/xml"
	"fmt"
	"io"
	"maps"
	"path"
	"sort"
	"strconv"
	"strings"
)

// parts holds a snapshot independent of the source file. Writes use a shallow
// copy and replace changed entries without modifying the snapshot.
// parts 保存独立于源文件的快照。写入时在浅拷贝中替换变更项，保留原始快照。
type parts map[string]string

func snapshot(z *zip.ReadCloser) (parts, error) {
	p := parts{}
	for _, item := range z.File {
		if item.FileInfo().IsDir() {
			continue
		}
		if path.Clean(item.Name) != item.Name || strings.Contains(item.Name, "\\") || strings.HasPrefix(item.Name, "/") || strings.HasPrefix(item.Name, "../") || item.Name == ".." {
			return nil, fmt.Errorf("invalid ZIP entry %q", item.Name)
		}
		if _, ok := p[item.Name]; ok {
			return nil, fmt.Errorf("duplicate ZIP entry %q", item.Name)
		}
		f, err := item.Open()
		if err != nil {
			return nil, err
		}
		data, err := io.ReadAll(f)
		f.Close()
		if err != nil {
			return nil, err
		}
		p[item.Name] = string(data)
	}
	return p, nil
}

func escape(s string) string {
	var buf strings.Builder
	xml.EscapeText(&buf, []byte(s))
	return buf.String()
}

// xmlBlock keeps original markup for unknown extensions, namespaces and attributes.
// xmlBlock 保留未知扩展、命名空间和属性的原始 XML 标记。
type xmlBlock struct{ tag, raw string }
type document struct {
	head, tail string
	blocks     []xmlBlock
}

// 只拆分根元素的直接子节点。保留原始 XML 片段，避免重编码时丢失
// 扩展节点的命名空间前缀。自闭合根元素需要展开，方便后续插入子节点。
// Split only direct children. Keep their original XML so extension prefixes
// survive edits. Expand a self-closing root so callers can insert children.
func splitXML(src string) (document, error) {
	var d document
	dec := xml.NewDecoder(strings.NewReader(src))
	for {
		start := dec.InputOffset()
		token, err := dec.Token()
		if err != nil {
			return d, err
		}
		switch t := token.(type) {
		case xml.StartElement:
			if d.head == "" {
				d.head = src[:dec.InputOffset()]
				if strings.HasSuffix(d.head, "/>") {
					name := strings.Fields(strings.TrimSuffix(src[start:dec.InputOffset()], "/>"))[0][1:]
					d.head = strings.TrimSuffix(d.head, "/>") + ">"
					d.tail = "</" + name + ">"
					return d, nil
				}
				continue
			}
			if err := dec.Skip(); err != nil {
				return d, err
			}
			d.blocks = append(d.blocks, xmlBlock{t.Name.Local, src[start:dec.InputOffset()]})
		case xml.EndElement:
			d.tail = src[start:]
			return d, nil
		}
	}
}
func (d document) String() string {
	var out strings.Builder
	out.WriteString(d.head)
	for _, b := range d.blocks {
		out.WriteString(b.raw)
	}
	out.WriteString(d.tail)
	return out.String()
}
func (d document) get(tag string) string {
	for _, b := range d.blocks {
		if b.tag == tag {
			return b.raw
		}
	}
	return ""
}
func (d *document) put(tag, raw string) {
	for i, b := range d.blocks {
		if b.tag == tag {
			d.blocks[i].raw = raw
			return
		}
	}
	d.blocks = append(d.blocks, xmlBlock{tag, raw})
}
func (d *document) order(tags string) {
	ranks := map[string]int{}
	for i, name := range strings.Fields(tags) {
		ranks[name] = i + 1
	}
	sort.SliceStable(d.blocks, func(i, j int) bool {
		a, b := ranks[d.blocks[i].tag], ranks[d.blocks[j].tag]
		if a == 0 {
			return false
		}
		return b == 0 || a < b
	})
}
func attr(src, name string) string {
	dec := xml.NewDecoder(strings.NewReader(src))
	for {
		token, err := dec.Token()
		if err != nil {
			return ""
		}
		if t, ok := token.(xml.StartElement); ok {
			for _, a := range t.Attr {
				if a.Name.Local == name {
					return a.Value
				}
			}
			return ""
		}
	}
}
func appendXML(src, children string) (string, error) {
	d, err := splitXML(src)
	if err != nil {
		return "", err
	}
	d.blocks = append(d.blocks, xmlBlock{raw: children})
	return d.String(), nil
}
func relFile(part string) string {
	dir, base := path.Split(part)
	return path.Join(dir, "_rels", base+".rels")
}

func (p parts) link(source, target, kind string) (string, error) {
	file := relFile(source)
	data := p[file]
	if data == "" {
		data = relStart + "</Relationships>"
	}
	d, err := splitXML(data)
	if err != nil {
		return "", err
	}
	used := map[string]bool{}
	for _, entry := range d.blocks {
		used[attr(entry.raw, "Id")] = true
	}
	n := 1
	for used["rId"+strconv.Itoa(n)] {
		n++
	}
	id := "rId" + strconv.Itoa(n)
	mode := ""
	if kind == "hyperlink" || kind == "externalLinkPath" {
		mode = ` TargetMode="External"`
	} else {
		target = "/" + target
	}
	d.blocks = append(d.blocks, xmlBlock{"Relationship", fmt.Sprintf(`<Relationship Id="%s" Type="%s/%s" Target="%s"%s/>`, id, relNS, kind, escape(target), mode)})
	p[file] = d.String()
	return id, nil
}
func (p parts) allocate(prefix, suffix string) string {
	for i := 1; ; i++ {
		name := prefix + strconv.Itoa(i) + suffix
		if _, ok := p[name]; !ok {
			p[name] = ""
			return name
		}
	}
}

const manifest = "[Content_Types].xml"
const spreadsheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml."

func (p parts) override(name, mime string) error {
	data, err := appendXML(p[manifest], fmt.Sprintf(`<Override PartName="/%s" ContentType="%s"/>`, escape(name), mime))
	if err == nil {
		p[manifest] = data
	}
	return err
}

func (b *Workbook) HasMacros() bool {
	return strings.Contains(b.source[manifest], "macroEnabled") || strings.Contains(b.source[manifest], "vbaProject")
}

func (b *Workbook) build(pending map[string]func(io.Writer) error) (parts, error) {
	// 部件内容是不可变字符串，浅拷贝即可隔离本次导出的修改。
	// 新建关系和分配文件名都在副本上进行，重复保存时从同一份源文件开始。
	// Part values are immutable strings, so a shallow copy isolates export edits.
	// Allocate names and relationships on this copy so repeated saves start from the same source.
	p := maps.Clone(b.source)
	bookPath := b.bookPath
	if p == nil {
		p = parts{}
		bookPath = "xl/workbook.xml"
		p[manifest] = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="` + spreadsheetType + `sheet.main+xml"/></Types>`
		p["_rels/.rels"] = relStart + `<Relationship Id="rId1" Type="` + relNS + `/officeDocument" Target="xl/workbook.xml"/></Relationships>`
		p[bookPath] = fmt.Sprintf(`<workbook xmlns="%s" xmlns:r="%s"><workbookPr date1904="%t"/><sheets/></workbook>`, mainNS, relNS, b.date1904)
	}
	for name := range p {
		if strings.HasPrefix(name, "_xmlsignatures/") {
			return nil, fmt.Errorf("cannot modify a digitally signed package")
		}
	}
	book, err := splitXML(p[bookPath])
	if err != nil {
		return nil, err
	}
	sheetList, err := splitXML(book.get("sheets"))
	if err != nil {
		return nil, err
	}
	sheetIDs := map[*Worksheet]int{}
	maxID := 0
	for _, block := range sheetList.blocks {
		id, _ := strconv.Atoi(attr(block.raw, "sheetId"))
		maxID = max(maxID, id)
		rel := attr(block.raw, "id")
		for _, s := range b.sheets {
			if s.relID != "" && s.relID == rel {
				sheetIDs[s] = id
			}
		}
	}
	for _, s := range b.sheets {
		if s.file == "" {
			maxID++
			sheetIDs[s] = maxID
		}
	}
	if len(b.styles.values) > 0 {
		file := b.stylePath
		if file == "" {
			file = "xl/styles.xml"
			if _, err := p.link(bookPath, file, "styles"); err != nil {
				return nil, err
			}
			if err := p.override(file, spreadsheetType+"styles+xml"); err != nil {
				return nil, err
			}
		}
		p[file], err = b.styles.withConditionalFormats()
		if err != nil {
			return nil, err
		}
	}
	ids := map[*Worksheet]string{}
	invalidate := b.dataOnly || b.reordered || len(b.renames) > 0
	for _, sheet := range b.sheets {
		invalidate = invalidate || sheet.dirty
	}
	// 计算链按工作表和单元格记录公式依赖顺序。结构或数据改变后，
	// 旧链可能引用已删除的位置，交由客户端重新构建。
	// The calculation chain identifies formulas by sheet and cell. After edits
	// it can refer to deleted positions, so let the client rebuild it.
	if invalidate && b.source != nil {
		if err := p.dropCalcChain(bookPath); err != nil {
			return nil, err
		}
	}
	for _, originalSheet := range b.sheets {
		s, err := originalSheet.forExport()
		if err != nil {
			return nil, err
		}
		file := s.file
		if file == "" {
			kind := "worksheet"
			if s.chartOnly {
				kind = "chartsheet"
			}
			file = p.allocate("xl/"+kind+"s/sheet", ".xml")
			if err := p.override(file, spreadsheetType+kind+"+xml"); err != nil {
				return nil, err
			}
			id, err := p.link(bookPath, file, kind)
			if err != nil {
				return nil, err
			}
			ids[originalSheet] = id
			list, err := appendXML(book.get("sheets"), fmt.Sprintf(`<sheet xmlns:r="%s" name="%s" sheetId="%d" r:id="%s"/>`, relNS, escape(s.name), sheetIDs[originalSheet], id))
			if err != nil {
				return nil, err
			}
			book.put("sheets", list)
		}
		if s.chartOnly {
			if err := s.writeChartSheet(p, file); err != nil {
				return nil, err
			}
			continue
		}
		d := s.sheetTemplate()
		if original := p[file]; original != "" {
			old, err := splitXML(original)
			if err != nil {
				return nil, err
			}
			if s.dirty || b.dataOnly || invalidate && s.hasFormula {
				var buf strings.Builder
				out := bufio.NewWriter(&buf)
				s.writeData(out)
				if err := out.Flush(); err != nil {
					return nil, err
				}
				data, err := mergeRows(old.get("sheetData"), buf.String(), s, b.dataOnly)
				if err != nil {
					return nil, err
				}
				old.put("sheetData", data)
				old.put("dimension", "")
				old.put("mergeCells", d.get("mergeCells"))
			}
			d = old
		}
		if err := s.applyFeatures(p, file, &d); err != nil {
			return nil, err
		}
		if s.extras.sparkXML != "" {
			if err := s.mergeSparks(&d); err != nil {
				return nil, err
			}
		}
		if err := s.writeThreads(p, bookPath, file); err != nil {
			return nil, err
		}
		if err := s.writeSlicers(p, bookPath, &book, file, &d, sheetIDs); err != nil {
			return nil, err
		}
		d.order(sheetOrder)
		if s.file == "" {
			pending[file] = func(w io.Writer) error { return s.writeTemplate(w, d) }
		} else {
			p[file] = d.String()
		}
		if err := s.writePivots(p, bookPath, &book, file); err != nil {
			return nil, err
		}
	}
	if err := b.syncSheets(p, &book, bookPath, ids); err != nil {
		return nil, err
	}
	if err := b.writeModel(p); err != nil {
		return nil, err
	}
	if err := b.writeExternal(p, &book, bookPath); err != nil {
		return nil, err
	}
	if err := b.writeSettings(p, &book); err != nil {
		return nil, err
	}
	p[bookPath] = book.String()
	return p, nil
}

const sheetOrder = "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst"

func (p parts) dropCalcChain(bookPath string) error {
	rels := relFile(bookPath)
	d, err := splitXML(p[rels])
	if err != nil {
		return err
	}
	for i, link := range d.blocks {
		if !strings.HasSuffix(attr(link.raw, "Type"), "/calcChain") {
			continue
		}
		name, err := p.target(bookPath, attr(link.raw, "Id"))
		if err != nil {
			return err
		}
		if !strings.HasSuffix(name, ".xml") || name == bookPath {
			return fmt.Errorf("invalid calculation chain target")
		}
		types, err := splitXML(p[manifest])
		if err != nil {
			return err
		}
		for j, item := range types.blocks {
			if attr(item.raw, "PartName") == "/"+name && strings.HasSuffix(attr(item.raw, "ContentType"), "calcChain+xml") {
				types.blocks[j].raw = ""
				p[manifest] = types.String()
				delete(p, name)
			}
		}
		d.blocks[i].raw = ""
		p[rels] = d.String()
	}
	return nil
}
