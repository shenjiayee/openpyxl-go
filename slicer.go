package openpyxl

import (
	"encoding/xml"
	"fmt"
	"maps"
	"path"
	"slices"
	"strconv"
	"strings"
)

const (
	slicerNS           = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
	worksheetSlicerURI = "{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}"
	workbookSlicerURI  = "{BBE1A952-AA13-448e-AADC-164F8A28A991}"
	slicerRelType      = "http://schemas.microsoft.com/office/2007/relationships/slicer"
	slicerCacheRelType = "http://schemas.microsoft.com/office/2007/relationships/slicerCache"
	slicerContentType  = "application/vnd.ms-excel.slicer+xml"
	slicerCacheType    = "application/vnd.ms-excel.slicerCache+xml"
)

// Slicer describes a pivot table filter control on a worksheet.
// Pivot names a workbook pivot table, Field names a dimension field of its
// source, and Caption is the displayed text. Name is unique per workbook.
// Slicer 描述工作表上的透视表筛选控件。Pivot 指定工作簿中的透视表，Field 指定其源数据的维度字段，
// Caption 为显示文本，Name 在工作簿内唯一。
type Slicer struct {
	Style string
	// Selected reports active labels in cache order. Set filters through PivotOptions.
	// Selected 按缓存顺序返回选中标签。通过 PivotOptions 设置筛选条件。
	Selected                    []string
	Name, Pivot, Field, Caption string
	ColumnCount                 int
}

type pivotInfoData struct {
	sheet     *Worksheet
	name      string
	headers   []string
	isMeasure []bool
	isText    []bool
	shared    [][]string
	options   PivotOptions
}

func (b *Workbook) pivotInfo(name string) (pivotInfoData, error) {
	for _, sheet := range b.sheets {
		for _, pt := range sheet.extras.pivots {
			if !strings.EqualFold(pt.Name, name) {
				continue
			}
			data, err := sheet.pivotData(pt)
			if err != nil {
				return pivotInfoData{}, err
			}
			return pivotInfoData{sheet, pt.Name, data.headers, data.isMeasure, data.isText, data.shared, data.opt}, nil
		}
	}
	for _, sheet := range b.sheets {
		for _, file := range sheet.extras.pivotFiles {
			if !strings.EqualFold(attr(b.source[file], "name"), name) {
				continue
			}
			var def struct {
				DataFields []struct {
					Fld int `xml:"fld,attr"`
				} `xml:"dataFields>dataField"`
			}
			if err := xml.Unmarshal([]byte(b.source[file]), &def); err != nil {
				return pivotInfoData{}, err
			}
			var rels struct {
				Items []relationship `xml:"Relationship"`
			}
			if err := xml.Unmarshal([]byte(b.source[relFile(file)]), &rels); err != nil {
				return pivotInfoData{}, err
			}
			cachePath := ""
			var err error
			for _, rel := range rels.Items {
				if pathKind(rel.Kind) == "pivotCacheDefinition" {
					cachePath, err = b.source.target(file, rel.ID)
					if err != nil {
						return pivotInfoData{}, err
					}
					break
				}
			}
			if cachePath == "" {
				return pivotInfoData{}, fmt.Errorf("missing pivot cache for %q", name)
			}
			var cache struct {
				Fields []struct {
					Name   string `xml:"name,attr"`
					Shared struct {
						ContainsNumber string `xml:"containsNumber,attr"`
						Items          []struct {
							V string `xml:"v,attr"`
						} `xml:"s"`
					} `xml:"sharedItems"`
				} `xml:"cacheFields>cacheField"`
			}
			if err := xml.Unmarshal([]byte(b.source[cachePath]), &cache); err != nil {
				return pivotInfoData{}, err
			}
			headers := make([]string, len(cache.Fields))
			shared := make([][]string, len(cache.Fields))
			isText := make([]bool, len(cache.Fields))
			for i, f := range cache.Fields {
				headers[i] = f.Name
				isText[i] = f.Shared.ContainsNumber != "1"
				for _, item := range f.Shared.Items {
					shared[i] = append(shared[i], item.V)
				}
			}
			isMeasure := make([]bool, len(headers))
			for _, df := range def.DataFields {
				if df.Fld >= 0 && df.Fld < len(isMeasure) {
					isMeasure[df.Fld] = true
				}
			}
			return pivotInfoData{sheet, attr(b.source[file], "name"), headers, isMeasure, isText, shared, PivotOptions{}}, nil
		}
	}
	return pivotInfoData{}, fmt.Errorf("unknown pivot table %q", name)
}

func (b *Workbook) slicerNameExists(name string) bool {
	for _, sheet := range b.sheets {
		for _, v := range sheet.extras.slicers {
			if strings.EqualFold(v.Name, name) {
				return true
			}
		}
	}
	for file, raw := range b.source {
		if !strings.HasPrefix(file, "xl/slicers/") || !strings.HasSuffix(file, ".xml") {
			continue
		}
		var doc struct {
			Items []struct {
				Name string `xml:"name,attr"`
			} `xml:"slicer"`
		}
		if xml.Unmarshal([]byte(raw), &doc) != nil {
			continue
		}
		for _, item := range doc.Items {
			if strings.EqualFold(item.Name, name) {
				return true
			}
		}
	}
	return false
}

// AddSlicer adds a slicer control linked to a pivot table on this or another
// worksheet. Name defaults to "Slicer_<field>", Caption to the field name and
// ColumnCount to 1.
// AddSlicer 在本工作表或其他工作表的透视表上添加筛选控件。Name 默认 "Slicer_<字段>"，
// Caption 默认字段名，ColumnCount 默认 1。
func (s *Worksheet) AddSlicer(v Slicer) error {
	if s.chartOnly {
		return s.gridError()
	}
	info, err := s.book.pivotInfo(v.Pivot)
	if err != nil {
		return err
	}
	fieldIdx := -1
	for i, h := range info.headers {
		if strings.EqualFold(h, v.Field) {
			fieldIdx = i
			break
		}
	}
	if fieldIdx < 0 || v.Field == "" {
		return fmt.Errorf("unknown pivot field %q", v.Field)
	}
	if info.isMeasure[fieldIdx] {
		return fmt.Errorf("slicer field %q is a measure", v.Field)
	}
	if !info.isText[fieldIdx] {
		return fmt.Errorf("slicer field %q is not a text field", v.Field)
	}
	field := info.headers[fieldIdx]
	if v.Name == "" {
		v.Name = "Slicer_" + strings.ReplaceAll(field, " ", "_")
	}
	if !validText(v.Name) || strings.TrimSpace(v.Name) == "" || s.book.slicerNameExists(v.Name) {
		return fmt.Errorf("invalid or duplicate slicer name %q", v.Name)
	}
	if v.Caption == "" {
		v.Caption = field
	}
	if !validText(v.Caption) || strings.TrimSpace(v.Caption) == "" {
		return fmt.Errorf("invalid slicer caption")
	}
	if !validText(v.Style) || v.Style != "" && strings.TrimSpace(v.Style) == "" {
		return fmt.Errorf("invalid slicer style")
	}
	if len(v.Selected) > 0 {
		return fmt.Errorf("set slicer selection through PivotOptions.Include")
	}
	if v.ColumnCount == 0 {
		v.ColumnCount = 1
	}
	if v.ColumnCount < 1 || v.ColumnCount > 100 {
		return fmt.Errorf("invalid slicer column count")
	}
	v.Pivot, v.Field = info.name, field
	s.extras.slicers = append(s.extras.slicers, v)
	return nil
}

func (s *Worksheet) loadedSlicers() ([]Slicer, error) {
	if s.file == "" || s.book.source == nil {
		return nil, nil
	}
	p := s.book.source
	raw := p[relFile(s.file)]
	if raw == "" {
		return nil, nil
	}
	var rels struct {
		Items []relationship `xml:"Relationship"`
	}
	if err := xml.Unmarshal([]byte(raw), &rels); err != nil {
		return nil, err
	}
	var out []Slicer
	for _, rel := range rels.Items {
		if rel.Mode == "External" || pathKind(rel.Kind) != "slicer" {
			continue
		}
		target, err := p.target(s.file, rel.ID)
		if err != nil {
			return nil, err
		}
		var doc struct {
			Items []struct {
				Name        string `xml:"name,attr"`
				Cache       string `xml:"cache,attr"`
				Caption     string `xml:"caption,attr"`
				Style       string `xml:"style,attr"`
				ColumnCount int    `xml:"columnCount,attr"`
			} `xml:"slicer"`
		}
		if err := xml.Unmarshal([]byte(p[target]), &doc); err != nil {
			return nil, err
		}
		for _, item := range doc.Items {
			var cache struct {
				Name       string `xml:"name,attr"`
				SourceName string `xml:"sourceName,attr"`
				Items      []struct {
					Index    int  `xml:"x,attr"`
					Selected bool `xml:"s,attr"`
				} `xml:"data>tabular>items>i"`
				Pivots []struct {
					Name string `xml:"name,attr"`
				} `xml:"pivotTables>pivotTable"`
			}
			found := false
			for file, body := range p {
				if !strings.HasPrefix(file, "xl/slicerCaches/") || !strings.HasSuffix(file, ".xml") {
					continue
				}
				if attr(body, "name") != item.Cache {
					continue
				}
				if err := xml.Unmarshal([]byte(body), &cache); err != nil {
					return nil, err
				}
				if cache.Name == item.Cache {
					found = true
					break
				}
			}
			if !found {
				return nil, fmt.Errorf("missing slicer cache %q", item.Cache)
			}
			pivot := ""
			if len(cache.Pivots) > 0 {
				pivot = cache.Pivots[0].Name
			}
			v := Slicer{Name: item.Name, Pivot: pivot, Field: cache.SourceName, Caption: item.Caption, ColumnCount: item.ColumnCount, Style: item.Style}
			var indices []int
			for _, entry := range cache.Items {
				if entry.Selected {
					indices = append(indices, entry.Index)
				}
			}
			if len(indices) > 0 {
				info, err := s.book.pivotInfo(pivot)
				if err != nil {
					return nil, err
				}
				field := slices.Index(info.headers, v.Field)
				for _, idx := range indices {
					if field < 0 || idx < 0 || idx >= len(info.shared[field]) {
						return nil, fmt.Errorf("invalid slicer index %d for %q", idx, v.Field)
					}
					v.Selected = append(v.Selected, info.shared[field][idx])
				}
			}
			out = append(out, v)
		}
	}
	return out, nil
}

// Slicers returns loaded slicers followed by pending additions.
// Slicers 先返回已载入的切片器，再列出待写入的切片器。
func (s *Worksheet) Slicers() ([]Slicer, error) {
	out, err := s.loadedSlicers()
	if err != nil {
		return nil, err
	}
	for _, v := range s.extras.slicers {
		info, err := s.book.pivotInfo(v.Pivot)
		if err != nil {
			return nil, err
		}
		field := slices.Index(info.headers, v.Field)
		if field < 0 {
			return nil, fmt.Errorf("unknown slicer field %q", v.Field)
		}
		for _, label := range info.shared[field] {
			if active, selected := info.selection(v.Field, label); active && selected {
				v.Selected = append(v.Selected, label)
			}
		}
		out = append(out, v)
	}
	return out, nil
}

// Derive both pivot visibility and slicer state from the same filter.
// 透视表可见项与切片器选中状态共用同一份筛选条件。
func (info pivotInfoData) selection(field, label string) (active, selected bool) {
	_, single := info.options.Filters[field]
	_, multiple := info.options.Include[field]
	return single || multiple, !info.options.hidden(field, label)
}

// DeleteSlicer removes a pending or loaded slicer and prunes its exclusive
// slicer and cache parts. Other slicers sharing the cache are retained.
// DeleteSlicer 删除待写入或已载入的切片器，并清理其独占的切片器与缓存部件。
// 仍在共享该缓存的其他切片器会保留。
func (s *Worksheet) DeleteSlicer(name string) error {
	for i, v := range s.extras.slicers {
		if strings.EqualFold(v.Name, name) {
			s.extras.slicers = slices.Delete(s.extras.slicers, i, i+1)
			return nil
		}
	}
	if s.file == "" || s.chartOnly {
		return fmt.Errorf("unknown slicer %q", name)
	}
	p := maps.Clone(s.book.source)
	raw := p[relFile(s.file)]
	if raw == "" {
		return fmt.Errorf("unknown slicer %q", name)
	}
	var rels struct {
		Items []relationship `xml:"Relationship"`
	}
	if err := xml.Unmarshal([]byte(raw), &rels); err != nil {
		return err
	}
	for _, rel := range rels.Items {
		if rel.Mode == "External" || pathKind(rel.Kind) != "slicer" {
			continue
		}
		target, err := p.target(s.file, rel.ID)
		if err != nil {
			return err
		}
		doc, err := splitXML(p[target])
		if err != nil {
			return err
		}
		for i, block := range doc.blocks {
			if block.tag != "slicer" || !strings.EqualFold(attr(block.raw, "name"), name) {
				continue
			}
			cacheName := attr(block.raw, "cache")
			doc.blocks = slices.Delete(doc.blocks, i, i+1)
			remaining := false
			for _, b := range doc.blocks {
				if b.tag == "slicer" {
					remaining = true
					break
				}
			}
			if remaining {
				p[target] = doc.String()
			} else {
				delete(p, target)
				sheetRaw := p[s.file]
				sheet, err := splitXML(sheetRaw)
				if err != nil {
					return err
				}
				if err := removeExtRel(&sheet, worksheetSlicerURI, "slicerList", "slicer", rel.ID); err != nil {
					return err
				}
				p[s.file] = sheet.String()
				if err := p.unlink(s.file, rel.ID); err != nil {
					return err
				}
			}
			if !slicerCacheUsed(p, cacheName) {
				for file, body := range p {
					if !strings.HasPrefix(file, "xl/slicerCaches/") || !strings.HasSuffix(file, ".xml") || attr(body, "name") != cacheName {
						continue
					}
					relID, err := p.relFor(s.book.bookPath, file)
					if err != nil {
						return err
					}
					if relID != "" {
						book, err := splitXML(p[s.book.bookPath])
						if err != nil {
							return err
						}
						if err := removeExtRel(&book, workbookSlicerURI, "slicerCaches", "slicerCache", relID); err != nil {
							return err
						}
						p[s.book.bookPath] = book.String()
						if err := p.unlink(s.book.bookPath, relID); err != nil {
							return err
						}
					}
					delete(p, file)
					break
				}
			}
			s.book.source = p
			return nil
		}
	}
	return fmt.Errorf("unknown slicer %q", name)
}

func slicerCacheUsed(p parts, cache string) bool {
	for file, body := range p {
		if !strings.HasPrefix(file, "xl/slicers/") || !strings.HasSuffix(file, ".xml") {
			continue
		}
		var doc struct {
			Items []struct {
				Cache string `xml:"cache,attr"`
			} `xml:"slicer"`
		}
		if xml.Unmarshal([]byte(body), &doc) != nil {
			continue
		}
		for _, item := range doc.Items {
			if item.Cache == cache {
				return true
			}
		}
	}
	return false
}

func (p parts) relFor(source, target string) (string, error) {
	var rels struct {
		Items []relationship `xml:"Relationship"`
	}
	if err := xml.Unmarshal([]byte(p[relFile(source)]), &rels); err != nil {
		return "", err
	}
	for _, rel := range rels.Items {
		if rel.Mode == "External" {
			continue
		}
		found, err := p.target(source, rel.ID)
		if err != nil {
			continue
		}
		if path.Clean(found) == path.Clean(target) {
			return rel.ID, nil
		}
	}
	return "", nil
}

func (p parts) linkType(source, target, kind string) (string, error) {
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
	d.blocks = append(d.blocks, xmlBlock{"Relationship", fmt.Sprintf(`<Relationship Id="%s" Type="%s" Target="/%s"/>`, id, escape(kind), escape(target))})
	p[file] = d.String()
	return id, nil
}

func addExtRel(root *document, uri, containerTag, itemTag, relID string) error {
	extLstRaw := root.get("extLst")
	if extLstRaw == "" {
		extLstRaw = "<extLst></extLst>"
	}
	extLst, err := splitXML(extLstRaw)
	if err != nil {
		return err
	}
	for i, block := range extLst.blocks {
		if block.tag != "ext" || attr(block.raw, "uri") != uri {
			continue
		}
		ext, err := splitXML(block.raw)
		if err != nil {
			return err
		}
		containerRaw := ext.get(containerTag)
		if containerRaw == "" {
			containerRaw = "<x14:" + containerTag + " xmlns:x14=\"" + slicerNS + "\"></x14:" + containerTag + ">"
		}
		container, err := splitXML(containerRaw)
		if err != nil {
			return err
		}
		container.blocks = append(container.blocks, xmlBlock{itemTag, fmt.Sprintf(`<x14:%s xmlns:r="%s" r:id="%s"/>`, itemTag, relNS, relID)})
		ext.put(containerTag, container.String())
		extLst.blocks[i].raw = ext.String()
		root.put("extLst", extLst.String())
		return nil
	}
	raw := fmt.Sprintf(`<ext uri="%s" xmlns:x14="%s"><x14:%s><x14:%s xmlns:r="%s" r:id="%s"/></x14:%s></ext>`, uri, slicerNS, containerTag, itemTag, relNS, relID, containerTag)
	extLst.blocks = append(extLst.blocks, xmlBlock{"ext", raw})
	root.put("extLst", extLst.String())
	return nil
}

func removeExtRel(root *document, uri, containerTag, itemTag, relID string) error {
	raw := root.get("extLst")
	if raw == "" {
		return nil
	}
	extLst, err := splitXML(raw)
	if err != nil {
		return err
	}
	for i, block := range extLst.blocks {
		if block.tag != "ext" || attr(block.raw, "uri") != uri {
			continue
		}
		ext, err := splitXML(block.raw)
		if err != nil {
			return err
		}
		containerRaw := ext.get(containerTag)
		if containerRaw == "" {
			continue
		}
		container, err := splitXML(containerRaw)
		if err != nil {
			return err
		}
		before := len(container.blocks)
		container.blocks = slices.DeleteFunc(container.blocks, func(b xmlBlock) bool {
			return b.tag == itemTag && attr(b.raw, "id") == relID
		})
		if len(container.blocks) == before {
			continue
		}
		if len(container.blocks) == 0 {
			deleteBlocks(&ext, containerTag)
		} else {
			ext.put(containerTag, container.String())
		}
		if len(ext.blocks) == 0 {
			extLst.blocks = slices.Delete(extLst.blocks, i, i+1)
		} else {
			extLst.blocks[i].raw = ext.String()
		}
		break
	}
	if len(extLst.blocks) == 0 {
		deleteBlocks(root, "extLst")
	} else {
		root.put("extLst", extLst.String())
	}
	return nil
}

func (s *Worksheet) writeSlicers(p parts, bookPath string, book *document, file string, sheetDoc *document, sheetIDs map[*Worksheet]int) error {
	for _, v := range s.extras.slicers {
		info, err := s.book.pivotInfo(v.Pivot)
		if err != nil {
			return err
		}
		fieldIdx := -1
		for i, h := range info.headers {
			if strings.EqualFold(h, v.Field) {
				fieldIdx = i
				break
			}
		}
		if fieldIdx < 0 || info.isMeasure[fieldIdx] || !info.isText[fieldIdx] {
			return fmt.Errorf("slicer %q references invalid field %q", v.Name, v.Field)
		}
		cachePart := p.allocate("xl/slicerCaches/slicerCache", ".xml")
		slicerPart := p.allocate("xl/slicers/slicer", ".xml")
		if err := p.override(cachePart, slicerCacheType); err != nil {
			return err
		}
		if err := p.override(slicerPart, slicerContentType); err != nil {
			return err
		}
		slicerRID, err := p.linkType(file, slicerPart, slicerRelType)
		if err != nil {
			return err
		}
		cacheRID, err := p.linkType(bookPath, cachePart, slicerCacheRelType)
		if err != nil {
			return err
		}
		if err := addExtRel(sheetDoc, worksheetSlicerURI, "slicerList", "slicer", slicerRID); err != nil {
			return err
		}
		if err := addExtRel(book, workbookSlicerURI, "slicerCaches", "slicerCache", cacheRID); err != nil {
			return err
		}
		tabID := sheetIDs[info.sheet]
		if tabID <= 0 {
			tabID = 1
		}
		labels := info.shared[fieldIdx]
		var items strings.Builder
		for i, label := range labels {
			if active, selected := info.selection(v.Field, label); active {
				fmt.Fprintf(&items, `<i x="%d" s="%t"/>`, i, selected)
			} else {
				fmt.Fprintf(&items, `<i x="%d"/>`, i)
			}
		}
		p[cachePart] = fmt.Sprintf(`<slicerCacheDefinition xmlns="%s" name="%s" sourceName="%s"><pivotTables><pivotTable tabId="%d" name="%s"/></pivotTables><data><tabular><items count="%d">%s</items></tabular></data></slicerCacheDefinition>`,
			slicerNS, escape(v.Name), escape(info.headers[fieldIdx]), tabID, escape(info.name), len(labels), items.String())
		style := ""
		if v.Style != "" {
			style = ` style="` + escape(v.Style) + `"`
		}
		p[slicerPart] = fmt.Sprintf(`<slicers xmlns="%s" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="%s"><slicer name="%s" cache="%s" caption="%s" columnCount="%d" showCaption="1"%s/></slicers>`,
			slicerNS, slicerNS, escape(v.Name), escape(v.Name), escape(v.Caption), v.ColumnCount, style)
	}
	return nil
}
