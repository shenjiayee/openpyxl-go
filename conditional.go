package openpyxl

import (
	"fmt"
	"strings"
)

// FormulaRule applies a fill or font color when its Excel expression evaluates to true.
// 当 Excel 表达式为真时，FormulaRule 应用指定的填充色或字体颜色。
type FormulaRule struct {
	Range, Formula, FillColor, FontColor string
	StopIfTrue                           bool
}
type conditionalRule struct {
	FormulaRule
	styleID     int
	kind, attrs string
}

func (s *Worksheet) AddFormulaRule(rule FormulaRule) error {
	if s.chartOnly {
		return s.gridError()
	}
	rule.Formula = strings.TrimPrefix(rule.Formula, "=")
	if !validRange(rule.Range) || strings.TrimSpace(rule.Formula) == "" || !validText(rule.Formula) || !checkColor(rule.FillColor) || !checkColor(rule.FontColor) || (rule.FontColor == "" && rule.FillColor == "") {
		return fmt.Errorf("invalid conditional formatting rule")
	}
	var buf strings.Builder
	buf.WriteString("<dxf>")
	if rule.FontColor != "" {
		fmt.Fprintf(&buf, `<font><color %s/></font>`, colorAttribute(rule.FontColor))
	}
	if rule.FillColor != "" {
		fmt.Fprintf(&buf, `<fill><patternFill patternType="solid"><fgColor %s/><bgColor %s/></patternFill></fill>`, colorAttribute(rule.FillColor), colorAttribute(rule.FillColor))
	}
	buf.WriteString("</dxf>")
	styles := &s.book.styles
	if len(styles.values) == 0 {
		styles.register(Style{})
	}
	id := styles.baseDXF + len(styles.dxfs)
	styles.dxfs = append(styles.dxfs, buf.String())
	s.extras.rules = append(s.extras.rules, conditionalRule{rule, id, "expression", ""})
	return nil
}

func (t *styleTable) withConditionalFormats() (string, error) {
	data, err := t.withNames()
	if err != nil || len(t.dxfs) == 0 {
		return data, err
	}
	d, err := splitXML(data)
	if err != nil {
		return "", err
	}
	var old string
	if raw := d.get("dxfs"); raw != "" {
		group, err := splitXML(raw)
		if err != nil {
			return "", err
		}
		var buf strings.Builder
		for _, entry := range group.blocks {
			buf.WriteString(entry.raw)
		}
		old = buf.String()
	}
	d.put("dxfs", fmt.Sprintf(`<dxfs count="%d">%s%s</dxfs>`, t.baseDXF+len(t.dxfs), old, strings.Join(t.dxfs, "")))
	if err := t.writeSlicerStyles(&d); err != nil {
		return "", err
	}
	d.order("numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors extLst")
	return d.String(), nil
}

func (s *Worksheet) AddDataBar(ref, fill string) error {
	if s.chartOnly {
		return s.gridError()
	}
	if !validRange(ref) || !checkColor(fill) || fill == "" {
		return fmt.Errorf("invalid data bar")
	}
	s.extras.visuals = append(s.extras.visuals, visualRule{ref, "dataBar", `<dataBar><cfvo type="min"/><cfvo type="max"/><color ` + colorAttribute(fill) + `/></dataBar>`})
	return nil
}

type visualRule struct{ ref, kind, body string }

func (s *Worksheet) AddIconSet(ref, icons string) error {
	if s.chartOnly {
		return s.gridError()
	}
	if !validRange(ref) || icons == "" || !validOption(icons, "3Arrows 3ArrowsGray 3Flags 3TrafficLights1 3TrafficLights2 3Signs 3Symbols 3Symbols2 4Arrows 4ArrowsGray 4RedToBlack 4Rating 4TrafficLights 5Arrows 5ArrowsGray 5Rating 5Quarters") {
		return fmt.Errorf("invalid icon set")
	}
	body := `<iconSet iconSet="` + icons + `">`
	n := int(icons[0] - '0')
	for i := 0; i < n; i++ {
		body += fmt.Sprintf(`<cfvo type="percent" val="%d"/>`, 100*i/n)
	}
	s.extras.visuals = append(s.extras.visuals, visualRule{ref, "iconSet", body + "</iconSet>"})
	return nil
}

func (s *Worksheet) AddDuplicateRule(ref, fill string) error {
	return s.highlight(ref, fill, "duplicateValues", "")
}
func (s *Worksheet) AddRankRule(ref, fill string, rank int, bottom bool) error {
	if rank < 1 || rank > 1000 {
		return fmt.Errorf("invalid rank")
	}
	return s.highlight(ref, fill, "top10", fmt.Sprintf(` rank="%d" bottom="%t"`, rank, bottom))
}
func (s *Worksheet) highlight(ref, fill, kind, attrs string) error {
	if err := s.AddFormulaRule(FormulaRule{Range: ref, Formula: "TRUE", FillColor: fill}); err != nil {
		return err
	}
	v := &s.extras.rules[len(s.extras.rules)-1]
	v.kind = kind
	v.attrs = attrs
	v.Formula = ""
	return nil
}

func colorAttribute(v string) string {
	c := color(v)
	tint := ""
	if c.Tint != 0 {
		tint = fmt.Sprintf(` tint="%g"`, c.Tint)
	}
	if c.Theme != nil {
		return fmt.Sprintf(`theme="%d"`, *c.Theme) + tint
	}
	if c.Indexed != nil {
		return fmt.Sprintf(`indexed="%d"`, *c.Indexed) + tint
	}
	return `rgb="` + c.RGB + `"` + tint
}
