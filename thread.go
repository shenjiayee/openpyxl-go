package openpyxl

import (
	"crypto/rand"
	"encoding/xml"
	"fmt"
	"slices"
	"strings"
	"time"
)

const threadNS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
const threadRel = "http://schemas.microsoft.com/office/2017/10/relationships/"

// ThreadComment identifies a comment or reply. ParentID is empty for the root.
// ThreadComment 表示评论或回复。根评论的 ParentID 为空。
type ThreadComment struct {
	ID       string `xml:"id,attr"`
	ParentID string `xml:"parentId,attr,omitempty"`
	Cell     string `xml:"ref,attr"`
	Author   string `xml:"-"`
	PersonID string `xml:"personId,attr"`
	Created  string `xml:"dT,attr"`
	Text     string `xml:"text"`
	raw      string
}

func threadID() string {
	var b [16]byte
	rand.Read(b[:])
	b[6] = b[6]&15 | 64
	b[8] = b[8]&63 | 128
	return fmt.Sprintf("{%X-%X-%X-%X-%X}", b[:4], b[4:6], b[6:8], b[8:10], b[10:])
}
func (p parts) threadPart(src, kind string, create bool) (string, document, error) {
	rel := threadRel + kind
	if raw := p[relFile(src)]; raw != "" {
		d, err := splitXML(raw)
		if err != nil {
			return "", document{}, err
		}
		for _, r := range d.blocks {
			if attr(r.raw, "Type") != rel {
				continue
			}
			file, err := p.target(src, attr(r.raw, "Id"))
			if err != nil {
				return "", document{}, err
			}
			doc, err := splitXML(p[file])
			return file, doc, err
		}
	}
	if !create {
		return "", document{}, nil
	}
	prefix, root, mime := "xl/threadedComments/threadedComment", "ThreadedComments", "threadedcomments"
	if kind == "person" {
		prefix, root, mime = "xl/persons/person", "personList", "person"
	}
	file := p.allocate(prefix, ".xml")
	if _, err := p.linkType(src, file, rel); err != nil {
		return "", document{}, err
	}
	if err := p.override(file, "application/vnd.ms-excel."+mime+"+xml"); err != nil {
		return "", document{}, err
	}
	doc, err := splitXML("<" + root + ` xmlns="` + threadNS + `"/>`)
	return file, doc, err
}

// ThreadComments returns a copy of the worksheet discussion entries.
// ThreadComments 返回工作表中线程式批注的副本。
func (s *Worksheet) ThreadComments() ([]ThreadComment, error) {
	if s.chartOnly {
		return nil, s.gridError()
	}
	if s.extras.threadsChanged || s.file == "" {
		return slices.Clone(s.extras.threads), nil
	}
	p := s.book.source
	_, doc, err := p.threadPart(s.file, "threadedComment", false)
	if err != nil {
		return nil, err
	}
	_, people, err := p.threadPart(s.book.bookPath, "person", false)
	if err != nil {
		return nil, err
	}
	names := map[string]string{}
	for _, v := range people.blocks {
		names[attr(v.raw, "id")] = attr(v.raw, "displayName")
	}
	var out []ThreadComment
	for _, entry := range doc.blocks {
		if entry.tag != "ThreadedComment" {
			continue
		}
		var c ThreadComment
		if err := xml.Unmarshal([]byte(entry.raw), &c); err != nil {
			return nil, err
		}
		c.raw = entry.raw
		c.Author = names[c.PersonID]
		out = append(out, c)
	}
	return out, nil
}

// AddThreadComment starts a conversation or replies to a root on the same cell.
// AddThreadComment 在单元格上发起讨论或回复同一单元格的根评论。
func (s *Worksheet) AddThreadComment(cell, author, text, parent string) (string, error) {
	pos, err := parseRef(cell)
	if err != nil {
		return "", err
	}
	if strings.TrimSpace(author) == "" || strings.TrimSpace(text) == "" || !validText(author+text) {
		return "", fmt.Errorf("invalid comment")
	}
	entries, err := s.ThreadComments()
	if err != nil {
		return "", err
	}
	person := ""
	found := false
	for _, v := range entries {
		if v.Author == author {
			person = v.PersonID
		}
		if v.Cell == pos.String() && v.ParentID == "" {
			if parent == "" {
				return "", fmt.Errorf("thread already exists")
			}
			found = v.ID == parent
		}
	}
	if parent != "" && !found {
		return "", fmt.Errorf("unknown thread root")
	}
	if person == "" {
		person = threadID()
	}
	c := ThreadComment{ID: threadID(), Cell: pos.String(), Author: author, PersonID: person, ParentID: parent, Created: time.Now().UTC().Format(time.RFC3339), Text: text}
	s.extras.threads = append(entries, c)
	s.extras.threadsChanged = true
	return c.ID, nil
}

// EditThreadComment changes plain text. Mentions require a separate position map.
// EditThreadComment 修改纯文本。带提及的评论需要单独维护文本位置。
func (s *Worksheet) EditThreadComment(id, text string) error {
	if strings.TrimSpace(text) == "" || !validText(text) {
		return fmt.Errorf("invalid comment text")
	}
	entries, err := s.ThreadComments()
	if err != nil {
		return err
	}
	for i, c := range entries {
		if c.ID != id {
			continue
		}
		if c.raw != "" {
			d, err := splitXML(c.raw)
			if err != nil {
				return err
			}
			if d.get("mentions") != "" {
				return fmt.Errorf("comment contains mentions")
			}
			d.put("text", `<text xmlns="`+threadNS+`" xml:space="preserve">`+escape(text)+"</text>")
			entries[i].raw = d.String()
		}
		entries[i].Text = text
		s.extras.threads = entries
		s.extras.threadsChanged = true
		return nil
	}
	return fmt.Errorf("unknown comment")
}

// DeleteThreadComment removes a reply or a root and its replies.
// DeleteThreadComment 删除一条回复，或删除根评论和对应的全部回复。
func (s *Worksheet) DeleteThreadComment(id string) error {
	entries, err := s.ThreadComments()
	if err != nil {
		return err
	}
	if id == "" || !slices.ContainsFunc(entries, func(c ThreadComment) bool { return c.ID == id }) {
		return fmt.Errorf("unknown comment")
	}
	s.extras.threads = slices.DeleteFunc(entries, func(c ThreadComment) bool { return c.ID == id || c.ParentID == id })
	s.extras.threadsChanged = true
	return nil
}
func (s *Worksheet) writeThreads(p parts, book, file string) error {
	if !s.extras.threadsChanged {
		return nil
	}
	entries := s.extras.threads
	target, doc, err := p.threadPart(file, "threadedComment", len(entries) > 0)
	if err != nil {
		return err
	}
	if len(entries) == 0 {
		if target == "" {
			return nil
		}
		id, err := p.relFor(file, target)
		if err != nil {
			return err
		}
		return p.unlink(file, id)
	}
	personFile, people, err := p.threadPart(book, "person", true)
	if err != nil {
		return err
	}
	known := map[string]bool{}
	for _, v := range people.blocks {
		known[attr(v.raw, "id")] = true
	}
	deleteBlocks(&doc, "ThreadedComment")
	for _, c := range entries {
		if !known[c.PersonID] {
			people.blocks = append(people.blocks, xmlBlock{"person", fmt.Sprintf(`<person xmlns="%s" displayName="%s" id="%s" userId="%s" providerId="None"/>`, threadNS, escape(c.Author), escape(c.PersonID), escape(c.Author))})
			known[c.PersonID] = true
		}
		raw := c.raw
		if raw == "" {
			raw, err = element("ThreadedComment", c)
			if err != nil {
				return err
			}
			raw = setAttr(raw, "xmlns", threadNS)
		}
		doc.blocks = append(doc.blocks, xmlBlock{"ThreadedComment", raw})
	}
	doc.order("ThreadedComment extLst")
	people.order("person extLst")
	p[target] = doc.String()
	p[personFile] = people.String()
	return nil
}
