package openpyxl

import (
	"encoding/xml"
	"fmt"
	"net/url"
	"sort"
	"strconv"
	"strings"
)

// Comment is a traditional Excel note, without threaded replies.
// Comment 表示传统 Excel 批注，不含线程式回复。
type Comment struct{ Author, Text string }

func (s *Worksheet) Comment(ref string) (Comment, error) {
	p, err := parseRef(ref)
	if err != nil {
		return Comment{}, err
	}
	return s.extras.comments[p], nil
}
func (s *Worksheet) SetComment(ref string, c Comment) error {
	if s.chartOnly {
		return s.gridError()
	}
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	if s.covered(p) || c.Author == "" || c.Text == "" || !validText(c.Author+c.Text) {
		return fmt.Errorf("invalid comment at %s", p)
	}
	if s.extras.comments == nil {
		s.extras.comments = map[position]Comment{}
	}
	if s.extras.notesChanged == nil {
		s.extras.notesChanged = map[position]bool{}
	}
	s.extras.comments[p] = c
	s.extras.notesChanged[p] = true
	return nil
}

func (s *Worksheet) Hyperlink(ref string) (string, error) {
	p, err := parseRef(ref)
	if err != nil {
		return "", err
	}
	return s.extras.links[p], nil
}

// SetHyperlink adds an HTTP(S), mailto or internal (#Sheet!A1) hyperlink.
// SetHyperlink 添加 HTTP(S)、mailto 或工作簿内部链接（如 #Sheet!A1）。
func (s *Worksheet) SetHyperlink(ref, target string) error {
	if s.chartOnly {
		return s.gridError()
	}
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	if !validText(target) || s.covered(p) {
		return fmt.Errorf("invalid hyperlink")
	}
	if !strings.HasPrefix(target, "#") {
		u, err := url.Parse(target)
		if err != nil || !((u.Scheme == "https" || u.Scheme == "http") && u.Host != "" || u.Scheme == "mailto" && u.Opaque != "") {
			return fmt.Errorf("invalid hyperlink target")
		}
	} else if len(target) == 1 {
		return fmt.Errorf("empty hyperlink location")
	}
	if s.cells[p].Value == nil {
		if err := s.SetCell(ref, target); err != nil {
			return err
		}
	}
	if s.extras.links == nil {
		s.extras.links = map[position]string{}
	}
	if s.extras.linksChanged == nil {
		s.extras.linksChanged = map[position]bool{}
	}
	s.extras.links[p] = target
	s.extras.linksChanged[p] = true
	return nil
}

func sortedPositions[V any](m map[position]V) []position {
	keys := make([]position, 0, len(m))
	for p := range m {
		keys = append(keys, p)
	}
	sort.Slice(keys, func(i, j int) bool {
		if keys[i].row == keys[j].row {
			return keys[i].col < keys[j].col
		}
		return keys[i].row < keys[j].row
	})
	return keys
}

func (s *Worksheet) readRelated(links []linkXML) error {
	e := &s.extras
	p := s.book.source
	var rels struct {
		Items []relationship `xml:"Relationship"`
	}
	if raw := p[relFile(s.file)]; raw != "" {
		if err := xml.Unmarshal([]byte(raw), &rels); err != nil {
			return err
		}
	}
	targets := map[string]string{}
	for _, r := range rels.Items {
		if strings.HasSuffix(r.Kind, "/hyperlink") {
			targets[r.ID] = r.Target
			continue
		}
		if r.Mode == "External" {
			continue
		}
		target, err := p.target(s.file, r.ID)
		if err != nil {
			return err
		}
		switch pathKind(r.Kind) {
		case "comments":
			e.commentsFile = target
			var doc struct {
				Authors []string `xml:"authors>author"`
				Items   []struct {
					Ref    string   `xml:"ref,attr"`
					Author int      `xml:"authorId,attr"`
					Text   richText `xml:"text"`
				} `xml:"commentList>comment"`
			}
			if err := xml.Unmarshal([]byte(p[target]), &doc); err != nil {
				return err
			}
			e.comments = map[position]Comment{}
			for _, c := range doc.Items {
				pos, err := parseRef(c.Ref)
				if err != nil {
					return err
				}
				if c.Author < 0 || c.Author >= len(doc.Authors) {
					return fmt.Errorf("invalid comment author")
				}
				e.comments[pos] = Comment{doc.Authors[c.Author], c.Text.String()}
			}
		case "table":
			raw := p[target]
			var t struct {
				Style struct {
					Name string `xml:"name,attr"`
				} `xml:"tableStyleInfo"`
			}
			if err := xml.Unmarshal([]byte(raw), &t); err != nil {
				return err
			}
			e.tables = append(e.tables, Table{attr(raw, "displayName"), attr(raw, "ref"), t.Style.Name})
			e.tableFiles = append(e.tableFiles, target)
			e.oldTables++
		case "pivotTable":
			e.pivotFiles = append(e.pivotFiles, target)
		case "drawing":
			e.drawingFile = target
		}
	}
	e.links = map[position]string{}
	for _, link := range links {
		pos, err := parseRef(link.Ref)
		if err != nil {
			continue
		}
		target := targets[link.ID]
		if link.Location != "" {
			target += "#" + link.Location
		}
		e.links[pos] = target
	}
	return nil
}

func pathKind(kind string) string { return kind[strings.LastIndexByte(kind, '/')+1:] }

type linkXML struct {
	Ref      string `xml:"ref,attr"`
	ID       string `xml:"id,attr"`
	Location string `xml:"location,attr"`
}

func (s *Worksheet) writeLinks(p parts, file string, d *document) error {
	e := s.extras
	if len(e.linksChanged) == 0 {
		return nil
	}
	src := d.get("hyperlinks")
	if src == "" {
		src = "<hyperlinks/>"
	}
	group, err := splitXML(src)
	if err != nil {
		return err
	}
	removed, used := map[string]bool{}, map[string]bool{}
	for i, v := range group.blocks {
		pos, err := parseRef(attr(v.raw, "ref"))
		id := attr(v.raw, "id")
		if err == nil && e.linksChanged[pos] {
			if id != "" {
				removed[id] = true
			}
			group.blocks[i].raw = ""
		} else {
			used[id] = true
		}
	}
	if len(removed) > 0 {
		rels, err := splitXML(p[relFile(file)])
		if err != nil {
			return err
		}
		for i, link := range rels.blocks {
			id := attr(link.raw, "Id")
			if removed[id] && !used[id] && pathKind(attr(link.raw, "Type")) == "hyperlink" {
				rels.blocks[i].raw = ""
			}
		}
		p[relFile(file)] = rels.String()
	}
	for _, pos := range sortedPositions(e.linksChanged) {
		target, ok := e.links[pos]
		if !ok {
			continue
		}
		var raw string
		if strings.HasPrefix(target, "#") {
			raw = fmt.Sprintf(`<hyperlink ref="%s" location="%s"/>`, pos, escape(target[1:]))
		} else {
			id, err := p.link(file, target, "hyperlink")
			if err != nil {
				return err
			}
			raw = fmt.Sprintf(`<hyperlink ref="%s" xmlns:r="%s" r:id="%s"/>`, pos, relNS, id)
		}
		group.blocks = append(group.blocks, xmlBlock{"hyperlink", raw})
	}
	d.put("hyperlinks", group.String())
	return nil
}

func (s *Worksheet) writeComments(p parts, file string, d *document) error {
	e := s.extras
	if len(e.notesChanged) == 0 {
		return nil
	}
	target := e.commentsFile
	if target == "" && len(e.comments) == 0 {
		return nil
	}
	if target == "" {
		target = p.allocate("xl/comments/comment", ".xml")
		if _, err := p.link(file, target, "comments"); err != nil {
			return err
		}
		if err := p.override(target, spreadsheetType+"comments+xml"); err != nil {
			return err
		}
		p[target] = `<comments xmlns="` + mainNS + `"><authors/><commentList/></comments>`
	}
	comments, err := splitXML(p[target])
	if err != nil {
		return err
	}
	authors, err := splitXML(comments.get("authors"))
	if err != nil {
		return err
	}
	list, err := splitXML(comments.get("commentList"))
	if err != nil {
		return err
	}
	ids := map[string]int{}
	for i, a := range authors.blocks {
		var name string
		if err := xml.Unmarshal([]byte(a.raw), &name); err != nil {
			return err
		}
		ids[name] = i
	}
	vml := ""
	if existing := d.get("legacyDrawing"); existing != "" {
		vml, err = p.target(file, attr(existing, "id"))
		if err != nil {
			return err
		}
	} else {
		vml = p.allocate("xl/drawings/commentsDrawing", ".vml")
		if err := p.override(vml, "application/vnd.openxmlformats-officedocument.vmlDrawing"); err != nil {
			return err
		}
		id, err := p.link(file, vml, "vmlDrawing")
		if err != nil {
			return err
		}
		d.put("legacyDrawing", `<legacyDrawing xmlns:r="`+relNS+`" r:id="`+id+`"/>`)
		p[vml] = "<xml/>"
	}
	shapes, err := splitXML(p[vml])
	if err != nil {
		return err
	}
	const namespaces = `xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"`
	maxID := 1025
	known := map[position]bool{}
	hasType := false
	for index, shape := range shapes.blocks {
		id := attr(shape.raw, "id")
		if id == "_x0000_t202" {
			hasType = true
		}
		n, _ := strconv.Atoi(strings.TrimPrefix(id, "_x0000_s"))
		maxID = max(maxID, n)
		if attr(shape.raw, "type") == "#_x0000_t202" {
			var anchor struct {
				Row int `xml:"ClientData>Row"`
				Col int `xml:"ClientData>Column"`
			}
			if err := xml.Unmarshal([]byte(shape.raw), &anchor); err != nil {
				return err
			}
			pos := position{anchor.Row + 1, anchor.Col + 1}
			if _, ok := e.comments[pos]; !ok && e.notesChanged[pos] {
				shapes.blocks[index].raw = ""
			} else {
				known[pos] = true
			}
		}
	}
	if len(e.comments) == 0 {
		rels, err := splitXML(p[relFile(file)])
		if err != nil {
			return err
		}
		for _, r := range rels.blocks {
			if pathKind(attr(r.raw, "Type")) == "comments" {
				if err := p.unlink(file, attr(r.raw, "Id")); err != nil {
					return err
				}
				break
			}
		}
		// 传统批注与窗体控件可以共用同一个 VML 文件。删除最后一条批注后，
		// 只要还有形状或未知内容，就保留文件和工作表对它的引用。
		// Notes and form controls can share a VML part. After the last note is
		// removed, keep the part and its worksheet link if shapes or unknown content remain.
		for _, shape := range shapes.blocks {
			if shape.raw != "" && shape.tag != "shapetype" && shape.tag != "shapelayout" {
				p[vml] = shapes.String()
				return nil
			}
		}
		id := attr(d.get("legacyDrawing"), "id")
		d.put("legacyDrawing", "")
		return p.unlink(file, id)
	}
	if !hasType {
		shapes.blocks = append(shapes.blocks, xmlBlock{"shapetype", `<v:shapetype ` + namespaces + ` id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`})
	}
	for i, c := range list.blocks {
		pos, err := parseRef(attr(c.raw, "ref"))
		if err == nil && e.notesChanged[pos] {
			list.blocks[i].raw = ""
		}
	}
	for _, pos := range sortedPositions(e.notesChanged) {
		c, ok := e.comments[pos]
		if !ok {
			continue
		}
		if _, ok := ids[c.Author]; !ok {
			ids[c.Author] = len(authors.blocks)
			authors.blocks = append(authors.blocks, xmlBlock{"author", "<author>" + escape(c.Author) + "</author>"})
		}
		raw := fmt.Sprintf(`<comment ref="%s" authorId="%d"><text><t xml:space="preserve">%s</t></text></comment>`, pos, ids[c.Author], escape(c.Text))
		list.blocks = append(list.blocks, xmlBlock{"comment", raw})
		if !known[pos] {
			maxID++
			raw = fmt.Sprintf(`<v:shape %s id="_x0000_s%d" type="#_x0000_t202" style="position:absolute;width:144pt;height:80pt;visibility:hidden" fillcolor="#ffffe1"><v:textbox><div/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>%d</x:Row><x:Column>%d</x:Column></x:ClientData></v:shape>`, namespaces, maxID, pos.row-1, pos.col-1)
			shapes.blocks = append(shapes.blocks, xmlBlock{"shape", raw})
		}
	}
	comments.put("authors", authors.String())
	comments.put("commentList", list.String())
	p[target] = comments.String()
	p[vml] = shapes.String()
	return nil
}
