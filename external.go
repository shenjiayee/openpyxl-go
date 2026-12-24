package openpyxl

import (
	"encoding/xml"
	"fmt"
	"net/url"
	"strings"
)

type externalBook struct {
	target string
	sheets []string
}

// ExternalLinks returns targets in formula index order. It never opens them.
// ExternalLinks 按公式索引顺序返回外部链接目标，调用时不会打开这些目标。
func (b *Workbook) ExternalLinks() ([]string, error) {
	var links []string
	if b.source != nil {
		var refs struct {
			Items []struct {
				ID string `xml:"id,attr"`
			} `xml:"externalReferences>externalReference"`
		}
		if err := xml.Unmarshal([]byte(b.source[b.bookPath]), &refs); err != nil {
			return nil, err
		}
		for _, ref := range refs.Items {
			file, err := b.source.target(b.bookPath, ref.ID)
			if err != nil {
				return nil, err
			}
			var doc struct {
				Items []relationship `xml:"Relationship"`
			}
			if err := xml.Unmarshal([]byte(b.source[relFile(file)]), &doc); err != nil {
				return nil, err
			}
			found := ""
			for _, rel := range doc.Items {
				if rel.Mode == "External" && pathKind(rel.Kind) == "externalLinkPath" {
					found = rel.Target
					break
				}
			}
			if found == "" {
				return nil, fmt.Errorf("unsupported external reference %s", ref.ID)
			}
			links = append(links, found)
		}
	}
	for _, item := range b.settings.external {
		links = append(links, item.target)
	}
	return links, nil
}

// AddExternalLink registers a workbook URL or relative file path. Its return
// value is the one-based index used by Excel formulas such as ='[1]Sales'!A1.
// AddExternalLink 注册工作簿网址或相对文件路径，返回从 1 开始的索引，供 ='[1]Sales'!A1 等公式使用。
func (b *Workbook) AddExternalLink(target string, sheets ...string) (int, error) {
	u, err := url.Parse(target)
	if err != nil || !validText(target) || len(sheets) == 0 || !validOption(u.Scheme, "file https http") || u.Path == "" || u.User != nil {
		return 0, fmt.Errorf("invalid external workbook reference")
	}
	check := NewWorkbook()
	for _, name := range sheets {
		if _, err := check.AddSheet(name); err != nil {
			return 0, err
		}
	}
	links, err := b.ExternalLinks()
	if err != nil {
		return 0, err
	}
	b.settings.external = append(b.settings.external, externalBook{target, append([]string(nil), sheets...)})
	return len(links) + 1, nil
}

func (b *Workbook) writeExternal(p parts, book *document, file string) error {
	if len(b.settings.external) == 0 {
		return nil
	}
	src := book.get("externalReferences")
	if src == "" {
		src = "<externalReferences/>"
	}
	refs, err := splitXML(src)
	if err != nil {
		return err
	}
	for _, link := range b.settings.external {
		part := p.allocate("xl/externalLinks/externalLink", ".xml")
		if err := p.override(part, spreadsheetType+"externalLink+xml"); err != nil {
			return err
		}
		id, err := p.link(file, part, "externalLink")
		if err != nil {
			return err
		}
		pathID, err := p.link(part, link.target, "externalLinkPath")
		if err != nil {
			return err
		}
		var names strings.Builder
		for _, name := range link.sheets {
			fmt.Fprintf(&names, `<sheetName val="%s"/>`, escape(name))
		}
		p[part] = fmt.Sprintf(`<externalLink xmlns="%s" xmlns:r="%s"><externalBook r:id="%s"><sheetNames>%s</sheetNames></externalBook></externalLink>`, mainNS, relNS, pathID, names.String())
		refs.blocks = append(refs.blocks, xmlBlock{"externalReference", fmt.Sprintf(`<externalReference xmlns:r="%s" r:id="%s"/>`, relNS, id)})
	}
	book.put("externalReferences", refs.String())
	return nil
}

// SetExternalLink changes the target without renumbering formula references.
// SetExternalLink 修改外部目标，保留公式中从 1 开始的引用编号。
func (b *Workbook) SetExternalLink(index int, target string) error {
	links, err := b.ExternalLinks()
	if err != nil {
		return err
	}
	if index < 1 || index > len(links) {
		return fmt.Errorf("invalid external link index")
	}
	if _, err := NewWorkbook().AddExternalLink(target, "Sheet"); err != nil {
		return err
	}
	loaded := len(links) - len(b.settings.external)
	if index > loaded {
		b.settings.external[index-loaded-1].target = target
		return nil
	}
	root, err := splitXML(b.source[b.bookPath])
	if err != nil {
		return err
	}
	refs, err := splitXML(root.get("externalReferences"))
	if err != nil {
		return err
	}
	for _, entry := range refs.blocks {
		if entry.tag != "externalReference" {
			continue
		}
		index--
		if index != 0 {
			continue
		}
		path, err := b.source.target(b.bookPath, attr(entry.raw, "id"))
		if err != nil {
			return err
		}
		file := relFile(path)
		rels, err := splitXML(b.source[file])
		if err != nil {
			return err
		}
		for i, r := range rels.blocks {
			if pathKind(attr(r.raw, "Type")) == "externalLinkPath" && attr(r.raw, "TargetMode") == "External" {
				rels.blocks[i].raw = setAttr(r.raw, "Target", target)
				b.source[file] = rels.String()
				return nil
			}
		}
	}
	return fmt.Errorf("missing external relationship")
}

// ShiftExternalReferences adjusts this workbook after a row or column edit in
// a linked workbook. Positive counts insert, negative counts delete at start.
// ShiftExternalReferences 在外部工作簿插删行列后更新本地引用。正数插入，负数删除。
func (b *Workbook) ShiftExternalReferences(index int, sheet, axis string, start, count int) error {
	links, err := b.ExternalLinks()
	if err != nil {
		return err
	}
	if index < 1 || index > len(links) || sheet == "" || len(b.sheets) == 0 {
		return fmt.Errorf("invalid external sheet")
	}
	if axis != "row" && axis != "column" {
		return fmt.Errorf("invalid axis")
	}
	limit := maxRow
	if axis == "column" {
		limit = maxCol
	}
	if start < 1 || start > limit || count == 0 || count > limit-start+1 || count < -(limit-start+1) {
		return fmt.Errorf("invalid external shift")
	}
	name := fmt.Sprintf("[%d]%s", index, sheet)
	n := max(count, -count)
	m := rowShiftMapping(name, count > 0, start, n)
	if axis == "column" {
		m = colShiftMapping(name, count > 0, start, n)
	}
	m.external = true
	return b.sheets[0].applyRefMap(m, nil, true)
}
