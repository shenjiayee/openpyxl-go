package openpyxl

import (
	"encoding/xml"
	"fmt"
	"maps"
	"sort"
	"strconv"
	"strings"
	"time"
)

type Properties struct{ Title, Subject, Creator, Description, Keywords, LastModifiedBy string }

type bookSettings struct {
	epochChanged  bool
	external      []externalBook
	names         map[string]string
	changedNames  map[string]bool
	core          Properties
	coreChanged   bool
	custom        map[string]any
	changedCustom map[string]bool
	protection    *string
	namedStyles   map[string]int
}

func (b *Workbook) Properties() Properties { return b.settings.core }
func (b *Workbook) SetProperties(v Properties) error {
	for _, field := range []string{v.Title, v.Subject, v.Creator, v.Description, v.Keywords, v.LastModifiedBy} {
		if !validText(field) {
			return fmt.Errorf("invalid property")
		}
	}
	b.settings.core = v
	b.settings.coreChanged = true
	return nil
}
func (b *Workbook) CustomProperties() map[string]any { return maps.Clone(b.settings.custom) }
func (b *Workbook) SetCustomProperty(name string, v any) error {
	if name == "" || !validText(name) {
		return fmt.Errorf("invalid property name")
	}
	if _, _, err := propertyText(v); err != nil {
		return err
	}
	if b.settings.custom == nil {
		b.settings.custom = map[string]any{}
	}
	if b.settings.changedCustom == nil {
		b.settings.changedCustom = map[string]bool{}
	}
	b.settings.custom[name] = v
	b.settings.changedCustom[name] = true
	return nil
}
func propertyText(v any) (string, string, error) {
	switch x := v.(type) {
	case string:
		if validText(x) {
			return "lpwstr", escape(x), nil
		}
	case int:
		if int64(x) >= -2147483648 && int64(x) <= 2147483647 {
			return "i4", strconv.Itoa(x), nil
		}
	case bool:
		return "bool", strconv.FormatBool(x), nil
	case float64:
		if finite(x) {
			return "r8", strconv.FormatFloat(x, 'g', -1, 64), nil
		}
	case time.Time:
		return "filetime", x.UTC().Format(time.RFC3339), nil
	}
	return "", "", fmt.Errorf("unsupported custom property %T", v)
}
func (b *Workbook) DefinedNames() map[string]string { return maps.Clone(b.settings.names) }
func (b *Workbook) DefineName(name, expression string) error {
	expression = strings.TrimPrefix(expression, "=")
	if _, err := parseRef(name); err == nil || !tableName.MatchString(name) || expression == "" || !validText(expression) {
		return fmt.Errorf("invalid defined name")
	}
	if b.settings.names == nil {
		b.settings.names = map[string]string{}
	}
	if b.settings.changedNames == nil {
		b.settings.changedNames = map[string]bool{}
	}
	b.settings.names[name] = expression
	b.settings.changedNames[name] = true
	return nil
}

func (b *Workbook) loadProperties() error {
	var doc struct {
		Names []struct {
			Name  string `xml:"name,attr"`
			Scope *int   `xml:"localSheetId,attr"`
			Value string `xml:",chardata"`
		} `xml:"definedNames>definedName"`
	}
	if err := xml.Unmarshal([]byte(b.source[b.bookPath]), &doc); err != nil {
		return err
	}
	b.settings.names = map[string]string{}
	for _, n := range doc.Names {
		if n.Scope == nil {
			b.settings.names[n.Name] = n.Value
			continue
		}
		if n.Name == "_xlnm.Print_Area" && *n.Scope >= 0 && *n.Scope < len(b.sheets) {
			ref := strings.ReplaceAll(n.Value[strings.LastIndexByte(n.Value, '!')+1:], "$", "")
			if validRange(ref) {
				b.sheets[*n.Scope].page.PrintArea = ref
			}
		}
	}
	if raw := b.source["docProps/core.xml"]; raw != "" {
		d, err := splitXML(raw)
		if err != nil {
			return err
		}
		v := &b.settings.core
		for key, ptr := range map[string]*string{"title": &v.Title, "creator": &v.Creator, "subject": &v.Subject, "description": &v.Description, "keywords": &v.Keywords, "lastModifiedBy": &v.LastModifiedBy} {
			if field := d.get(key); field != "" {
				if err := xml.Unmarshal([]byte(field), ptr); err != nil {
					return err
				}
			}
		}
	}
	if raw := b.source["docProps/custom.xml"]; raw != "" {
		d, err := splitXML(raw)
		if err != nil {
			return err
		}
		b.settings.custom = map[string]any{}
		for _, prop := range d.blocks {
			child, err := splitXML(prop.raw)
			if err != nil {
				return err
			}
			if len(child.blocks) == 0 {
				continue
			}
			item := child.blocks[0]
			var text string
			if err := xml.Unmarshal([]byte(item.raw), &text); err != nil {
				return err
			}
			var value any = text
			switch item.tag {
			case "i4":
				value, err = strconv.Atoi(text)
			case "bool":
				value, err = strconv.ParseBool(text)
			case "r8":
				value, err = strconv.ParseFloat(text, 64)
			case "filetime":
				value, err = time.Parse(time.RFC3339, text)
			}
			if err != nil {
				return err
			}
			b.settings.custom[attr(prop.raw, "name")] = value
		}
	}
	return nil
}

const cpNS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
const dcNS = "http://purl.org/dc/elements/1.1/"

func (p parts) propertyPart(name, kind, mime, empty string) (document, error) {
	raw := p[name]
	if raw == "" {
		if err := p.override(name, mime); err != nil {
			return document{}, err
		}
		id, err := p.link("", name, kind)
		if err != nil {
			return document{}, err
		}
		if kind == "metadata/core-properties" {
			rels, err := splitXML(p["_rels/.rels"])
			if err != nil {
				return document{}, err
			}
			for i, r := range rels.blocks {
				if attr(r.raw, "Id") == id {
					rels.blocks[i].raw = setAttr(r.raw, "Type", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties")
				}
			}
			p["_rels/.rels"] = rels.String()
		}
		raw = empty
	}
	return splitXML(raw)
}
func sortedKeys[V any](m map[string]V) []string {
	out := make([]string, 0, len(m))
	for k := range m {
		out = append(out, k)
	}
	sort.Strings(out)
	return out
}

func (b *Workbook) writeSettings(p parts, book *document) error {
	cfg := b.settings
	if cfg.epochChanged {
		pr := book.get("workbookPr")
		if pr == "" {
			pr = "<workbookPr/>"
		}
		book.put("workbookPr", setAttr(pr, "date1904", strconv.FormatBool(b.date1904)))
	}
	if cfg.coreChanged {
		const name = "docProps/core.xml"
		d, err := p.propertyPart(name, "metadata/core-properties", "application/vnd.openxmlformats-package.core-properties+xml", `<cp:coreProperties xmlns:cp="`+cpNS+`"/>`)
		if err != nil {
			return err
		}
		v := cfg.core
		for _, item := range []struct{ key, ns, value string }{{"title", dcNS, v.Title}, {"subject", dcNS, v.Subject}, {"creator", dcNS, v.Creator}, {"description", dcNS, v.Description}, {"keywords", cpNS, v.Keywords}, {"lastModifiedBy", cpNS, v.LastModifiedBy}} {
			d.put(item.key, fmt.Sprintf(`<%s xmlns="%s">%s</%s>`, item.key, item.ns, escape(item.value), item.key))
		}
		p[name] = d.String()
	}
	if len(cfg.changedCustom) > 0 {
		const name = "docProps/custom.xml"
		d, err := p.propertyPart(name, "custom-properties", "application/vnd.openxmlformats-officedocument.custom-properties+xml", `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"/>`)
		if err != nil {
			return err
		}
		pid := 1
		for i, v := range d.blocks {
			n, _ := strconv.Atoi(attr(v.raw, "pid"))
			pid = max(pid, n)
			if cfg.changedCustom[attr(v.raw, "name")] {
				d.blocks[i].raw = ""
			}
		}
		for _, key := range sortedKeys(cfg.changedCustom) {
			pid++
			kind, text, err := propertyText(cfg.custom[key])
			if err != nil {
				return err
			}
			raw := fmt.Sprintf(`<property xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="%d" name="%s"><vt:%s>%s</vt:%s></property>`, pid, escape(key), kind, text, kind)
			d.blocks = append(d.blocks, xmlBlock{"property", raw})
		}
		p[name] = d.String()
	}
	if cfg.protection != nil {
		book.put("workbookProtection", *cfg.protection)
	}
	raw := book.get("definedNames")
	if raw == "" {
		raw = "<definedNames/>"
	}
	defs, err := splitXML(raw)
	if err != nil {
		return err
	}
	for i, v := range defs.blocks {
		scope := attr(v.raw, "localSheetId")
		key := attr(v.raw, "name")
		if scope == "" && cfg.changedNames[key] {
			defs.blocks[i].raw = ""
		}
		if scope != "" && key == "_xlnm.Print_Titles" {
			n, _ := strconv.Atoi(scope)
			if n >= 0 && n < len(b.sheets) && b.sheets[n].titlesChanged {
				defs.blocks[i].raw = ""
			}
		}
		if scope != "" && key == "_xlnm.Print_Area" {
			n, _ := strconv.Atoi(scope)
			if n >= 0 && n < len(b.sheets) && b.sheets[n].pageChanged {
				defs.blocks[i].raw = ""
			}
		}
	}
	for _, name := range sortedKeys(cfg.changedNames) {
		defs.blocks = append(defs.blocks, xmlBlock{"definedName", fmt.Sprintf(`<definedName name="%s">%s</definedName>`, escape(name), escape(cfg.names[name]))})
	}
	for i, s := range b.sheets {
		if s.titlesChanged && len(s.titles) > 0 {
			refs := []string{}
			for _, title := range s.titles {
				refs = append(refs, quoteSheet(s.name)+"!"+title)
			}
			defs.blocks = append(defs.blocks, xmlBlock{"definedName", fmt.Sprintf(`<definedName name="_xlnm.Print_Titles" localSheetId="%d">%s</definedName>`, i, escape(strings.Join(refs, ",")))})
		}
		if s.pageChanged && s.page.PrintArea != "" {
			area, _ := cellRegion(s.page.PrintArea)
			value := quoteSheet(s.name) + "!" + absolute(area.first.String()) + ":" + absolute(area.last.String())
			defs.blocks = append(defs.blocks, xmlBlock{"definedName", fmt.Sprintf(`<definedName name="_xlnm.Print_Area" localSheetId="%d">%s</definedName>`, i, escape(value))})
		}
	}
	if len(defs.blocks) > 0 {
		book.put("definedNames", defs.String())
	}
	book.order("fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst")
	return nil
}
