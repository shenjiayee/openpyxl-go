package openpyxl

import (
	"encoding/xml"
	"fmt"
	"io"
	"maps"
	"slices"
	"strings"
)

// unlink drops an internal relationship and only the parts exclusively owned by it.
// unlink 移除一条内部关系，并清理该关系独占的部件。
func (p parts) unlink(file, id string) error {
	target, err := p.target(file, id)
	if err != nil {
		return err
	}
	rels, err := splitXML(p[relFile(file)])
	if err != nil {
		return err
	}
	for i, r := range rels.blocks {
		if attr(r.raw, "Id") == id {
			rels.blocks = slices.Delete(rels.blocks, i, i+1)
			break
		}
	}
	if len(rels.blocks) == 0 {
		delete(p, relFile(file))
	} else {
		p[relFile(file)] = rels.String()
	}
	candidates, err := p.reachable([]string{target}, "")
	if err != nil {
		return err
	}
	return p.prune(candidates)
}

// DeleteObject removes the zero-based entry returned by Objects.
// DeleteObject 按 Objects 返回的顺序删除对象，索引从 0 开始。
func (s *Worksheet) DeleteObject(index int) error {
	if s.chartOnly {
		return s.gridError()
	}
	if index < 0 {
		return fmt.Errorf("invalid object index")
	}
	file := s.extras.drawingFile
	if file != "" {
		p := maps.Clone(s.book.source)
		d, err := splitXML(p[file])
		if err != nil {
			return err
		}
		for i, v := range d.blocks {
			meta, err := objectInfo(v.raw)
			if err != nil {
				return err
			}
			if meta.ID == "" {
				continue
			}
			if index > 0 {
				index--
				continue
			}
			d.blocks = slices.Delete(d.blocks, i, i+1)
			p[file] = d.String()
			if len(d.blocks) == 0 {
				sheet, err := splitXML(p[s.file])
				if err != nil {
					return err
				}
				link := attr(sheet.get("drawing"), "id")
				sheet.put("drawing", "")
				p[s.file] = sheet.String()
				if err := p.unlink(s.file, link); err != nil {
					return err
				}
				s.extras.drawingFile = ""
			} else {
				// 多个锚点可以复用同一关系 ID。先检查剩余锚点，再解除关系，
				// 避免删除一个对象后使另一个对象的引用失效。
				// Anchors can share a relationship ID. Check the remaining drawing before
				// unlinking it so deleting one object cannot break another anchor.
				used, err := referencesID(p[file], meta.ID)
				if err != nil {
					return err
				}
				if !used {
					if err := p.unlink(file, meta.ID); err != nil {
						return err
					}
				}
			}
			s.book.source = p
			return nil
		}
	}
	if index >= len(s.extras.drawings) {
		return fmt.Errorf("invalid object index")
	}
	s.extras.drawings = slices.Delete(s.extras.drawings, index, index+1)
	return nil
}

func referencesID(raw, id string) (bool, error) {
	dec := xml.NewDecoder(strings.NewReader(raw))
	for {
		tok, err := dec.Token()
		if err == io.EOF {
			return false, nil
		}
		if err != nil {
			return false, err
		}
		if t, ok := tok.(xml.StartElement); ok {
			for _, a := range t.Attr {
				if a.Value == id && (a.Name.Local == "embed" || a.Name.Local == "link" || a.Name.Local == "id") {
					return true, nil
				}
			}
		}
	}
}

// ReplaceChart validates the new chart before removing the old object.
// The replacement becomes the last drawing in z-order.
// ReplaceChart 先校验新图表，再移除旧对象。新图表排在绘图堆叠顺序的末尾。
func (s *Worksheet) ReplaceChart(index int, anchor string, c Chart) error {
	tmp := Worksheet{name: s.name}
	if err := tmp.AddChart(anchor, c); err != nil {
		return err
	}
	return s.replaceObject(index, "chart", tmp.extras.drawings[0])
}

func (s *Worksheet) ReplaceImage(index int, anchor string, data []byte) error {
	tmp := Worksheet{}
	if err := tmp.AddImage(anchor, data); err != nil {
		return err
	}
	return s.replaceObject(index, "image", tmp.extras.drawings[0])
}

func (s *Worksheet) replaceObject(index int, kind string, v drawing) error {
	objects, err := s.Objects()
	if err != nil {
		return err
	}
	if index < 0 || index >= len(objects) || objects[index].Kind != kind {
		return fmt.Errorf("expected %s at index %d", kind, index)
	}
	if err := s.DeleteObject(index); err != nil {
		return err
	}
	s.extras.drawings = append(s.extras.drawings, v)
	return nil
}

// DeleteTable removes the Excel table definition, retaining the underlying cells.
// DeleteTable 删除 Excel 表格定义，保留底层单元格。
func (s *Worksheet) DeleteTable(name string) error {
	e := &s.extras
	for i, v := range e.tables {
		if !strings.EqualFold(v.Name, name) {
			continue
		}
		if i < e.oldTables {
			p := maps.Clone(s.book.source)
			sheet, err := splitXML(p[s.file])
			if err != nil {
				return err
			}
			group, err := splitXML(sheet.get("tableParts"))
			if err != nil {
				return err
			}
			id := ""
			for j, item := range group.blocks {
				candidate := attr(item.raw, "id")
				target, err := p.target(s.file, candidate)
				if err != nil {
					return err
				}
				if target == e.tableFiles[i] {
					id = candidate
					group.blocks = slices.Delete(group.blocks, j, j+1)
					break
				}
			}
			if id == "" {
				return fmt.Errorf("missing reference to table %q", name)
			}
			if err := p.unlink(s.file, id); err != nil {
				return err
			}
			if len(group.blocks) == 0 {
				sheet.put("tableParts", "")
			} else {
				group.head = setAttr(group.head, "count", fmt.Sprint(len(group.blocks)))
				sheet.put("tableParts", group.String())
			}
			p[s.file] = sheet.String()
			s.book.source = p
			e.tableFiles = slices.Delete(e.tableFiles, i, i+1)
			e.oldTables--
		}
		e.tables = slices.Delete(e.tables, i, i+1)
		return nil
	}
	return fmt.Errorf("unknown table %q", name)
}

func (s *Worksheet) DeleteComment(ref string) error {
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	if _, ok := s.extras.comments[p]; !ok {
		return fmt.Errorf("no comment at %s", p)
	}
	delete(s.extras.comments, p)
	if s.extras.notesChanged == nil {
		s.extras.notesChanged = map[position]bool{}
	}
	s.extras.notesChanged[p] = true
	return nil
}

func (s *Worksheet) DeleteHyperlink(ref string) error {
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	if _, ok := s.extras.links[p]; !ok {
		return fmt.Errorf("no hyperlink at %s", p)
	}
	delete(s.extras.links, p)
	if s.extras.linksChanged == nil {
		s.extras.linksChanged = map[position]bool{}
	}
	s.extras.linksChanged[p] = true
	return nil
}

// DeletePivotTable removes a pivot definition while retaining worksheet cells.
// DeletePivotTable 删除透视表定义，保留工作表中的单元格。
func (s *Worksheet) DeletePivotTable(name string) error {
	e := &s.extras
	for i, v := range e.pivots {
		if strings.EqualFold(v.Name, name) {
			delete(e.pivotOptions, v.Name)
			s.pivotAreas = slices.Delete(s.pivotAreas, i, i+1)
			e.pivots = slices.Delete(e.pivots, i, i+1)
			return nil
		}
	}
	for i, file := range e.pivotFiles {
		if !strings.EqualFold(attr(s.book.source[file], "name"), name) {
			continue
		}
		p := maps.Clone(s.book.source)
		candidates, err := p.reachable([]string{file}, "")
		if err != nil {
			return err
		}
		rels, err := splitXML(p[relFile(s.file)])
		if err != nil {
			return err
		}
		for _, r := range rels.blocks {
			if pathKind(attr(r.raw, "Type")) != "pivotTable" {
				continue
			}
			id := attr(r.raw, "Id")
			target, err := p.target(s.file, id)
			if err != nil {
				return err
			}
			if target != file {
				continue
			}
			if err := p.unlink(s.file, id); err != nil {
				return err
			}
			path := s.book.bookPath
			book, err := splitXML(p[path])
			if err != nil {
				return err
			}
			if err := p.pruneCaches(path, &book, candidates); err != nil {
				return err
			}
			p[path] = book.String()
			s.book.source = p
			e.pivotFiles = slices.Delete(e.pivotFiles, i, i+1)
			return nil
		}
		return fmt.Errorf("missing relationship for pivot %q", name)
	}
	return fmt.Errorf("unknown pivot %q", name)
}
