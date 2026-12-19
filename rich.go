package openpyxl

import (
	"fmt"
	"strings"
)

type TextRun struct {
	Text, Font, Color               string
	Size                            float64
	Bold, Italic, Underline, Strike bool
}

type runXML struct {
	Text string `xml:"t"`
	Font struct {
		Name      *valXML   `xml:"rFont"`
		Size      *sizeXML  `xml:"sz"`
		Color     *colorXML `xml:"color"`
		Bold      *valXML   `xml:"b"`
		Italic    *valXML   `xml:"i"`
		Underline *valXML   `xml:"u"`
		Strike    *valXML   `xml:"strike"`
	} `xml:"rPr"`
}

func (t richText) textRuns() []TextRun {
	var runs []TextRun
	for _, r := range t.Runs {
		f := r.Font
		v := TextRun{Text: r.Text, Color: rgb(f.Color), Bold: enabled(f.Bold), Italic: enabled(f.Italic), Underline: enabled(f.Underline), Strike: enabled(f.Strike)}
		if f.Name != nil {
			v.Font = f.Name.Value
		}
		if f.Size != nil {
			v.Size = f.Size.Value
		}
		runs = append(runs, v)
	}
	return runs
}
func (s *Worksheet) SetRichText(ref string, runs ...TextRun) error {
	var text strings.Builder
	for _, r := range runs {
		if !validText(r.Font) || !checkColor(r.Color) || !finite(r.Size) || r.Size < 0 || r.Size > 409 {
			return fmt.Errorf("invalid rich text format")
		}
		text.WriteString(r.Text)
	}
	if err := s.SetCell(ref, text.String()); err != nil {
		return err
	}
	p, _ := parseRef(ref)
	s.setRuns(p, runs)
	return nil
}
func (s *Worksheet) setRuns(p position, runs []TextRun) {
	if len(runs) == 0 {
		return
	}
	if s.rich == nil {
		s.rich = map[position][]TextRun{}
	}
	s.rich[p] = append([]TextRun(nil), runs...)
}
func (s *Worksheet) RichText(ref string) ([]TextRun, error) {
	p, err := parseRef(ref)
	if err != nil {
		return nil, err
	}
	return append([]TextRun(nil), s.rich[p]...), nil
}
func richXML(runs []TextRun) string {
	var buf strings.Builder
	for _, r := range runs {
		buf.WriteString("<r><rPr>")
		if r.Font != "" {
			fmt.Fprintf(&buf, `<rFont val="%s"/>`, escape(r.Font))
		}
		if r.Bold {
			buf.WriteString("<b/>")
		}
		if r.Italic {
			buf.WriteString("<i/>")
		}
		if r.Strike {
			buf.WriteString("<strike/>")
		}
		if r.Color != "" {
			raw, _ := element("color", color(r.Color))
			buf.WriteString(raw)
		}
		if r.Size > 0 {
			fmt.Fprintf(&buf, `<sz val="%g"/>`, r.Size)
		}
		if r.Underline {
			buf.WriteString(`<u val="single"/>`)
		}
		buf.WriteString(`</rPr><t xml:space="preserve">`)
		buf.WriteString(escape(r.Text))
		buf.WriteString("</t></r>")
	}
	return buf.String()
}
