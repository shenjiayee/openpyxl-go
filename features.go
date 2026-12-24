package openpyxl

import (
	"encoding/xml"
	"fmt"
	"slices"
	"strconv"
)

// DataValidation uses Excel formula syntax without an initial equals sign.
// DataValidation 使用 Excel 公式语法，省略开头的等号。
type DataValidation struct {
	Range        string `xml:"sqref,attr"`
	Type         string `xml:"type,attr"`
	Operator     string `xml:"operator,attr,omitempty"`
	AllowBlank   bool   `xml:"allowBlank,attr,omitempty"`
	ShowError    bool   `xml:"showErrorMessage,attr,omitempty"`
	ShowInput    bool   `xml:"showInputMessage,attr,omitempty"`
	Prompt       string `xml:"prompt,attr,omitempty"`
	PromptTitle  string `xml:"promptTitle,attr,omitempty"`
	ErrorTitle   string `xml:"errorTitle,attr,omitempty"`
	ErrorStyle   string `xml:"errorStyle,attr,omitempty"`
	HideDropdown bool   `xml:"showDropDown,attr,omitempty"`
	Error        string `xml:"error,attr,omitempty"`
	Formula1     string `xml:"formula1,omitempty"`
	Formula2     string `xml:"formula2,omitempty"`
}

// ColorScale colors the minimum and maximum values in Range.
// ColorScale 为指定区域的最小值和最大值设置颜色。
type ColorScale struct{ Range, MinColor, MaxColor string }

type sheetFeatures struct {
	sparkXML                   string
	threads                    []ThreadComment
	threadsChanged             bool
	tableFiles                 []string
	pivotOptions               map[string]PivotOptions
	visuals                    []visualRule
	tables                     []Table
	oldTables                  int
	commentsFile, drawingFile  string
	pivotFiles                 []string
	comments                   map[position]Comment
	links                      map[position]string
	linksChanged, notesChanged map[position]bool
	validations                []DataValidation
	validationSource           []int
	validationChanged          bool
	scales                     []ColorScale
	priority                   int
	rules                      []conditionalRule
	filter, freeze             string
	drawings                   []drawing
	pivots                     []PivotTable
	slicers                    []Slicer
}

func (s *Worksheet) readFeatures() error {
	var info struct {
		layoutXML
		Views []struct {
			Grid       *bool `xml:"showGridLines,attr"`
			Zoom       int   `xml:"zoomScale,attr"`
			Selections []struct {
				Ref string `xml:"sqref,attr"`
			} `xml:"selection"`
		} `xml:"sheetViews>sheetView"`
		Links   []linkXML        `xml:"hyperlinks>hyperlink"`
		Rules   []DataValidation `xml:"dataValidations>dataValidation"`
		Formats []struct {
			Rules []struct {
				Priority int `xml:"priority,attr"`
			} `xml:"cfRule"`
		} `xml:"conditionalFormatting"`
	}
	if err := xml.Unmarshal([]byte(s.book.source[s.file]), &info); err != nil {
		return err
	}
	if len(info.Views) > 0 {
		v := info.Views[0]
		if v.Grid != nil {
			s.view.ShowGridLines = *v.Grid
		}
		if v.Zoom > 0 {
			s.view.Zoom = v.Zoom
		}
		if n := len(v.Selections); n > 0 {
			s.view.Selection = v.Selections[n-1].Ref
		}
	}
	s.extras.validations = info.Rules
	for i := range info.Rules {
		s.extras.validationSource = append(s.extras.validationSource, i)
	}
	for _, group := range info.Formats {
		for _, rule := range group.Rules {
			s.extras.priority = max(s.extras.priority, rule.Priority)
		}
	}
	if err := s.readLayout(info.layoutXML); err != nil {
		return err
	}
	return s.readRelated(info.Links)
}

func validRange(ref string) bool {
	_, err := parseRef(ref)
	if err == nil {
		return true
	}
	_, err = parseRegion(ref)
	return err == nil
}

func (s *Worksheet) DataValidations() []DataValidation {
	return append([]DataValidation(nil), s.extras.validations...)
}

func (s *Worksheet) AddDataValidation(v DataValidation) error {
	if s.chartOnly {
		return s.gridError()
	}
	if !validRange(v.Range) || v.Type == "" || !validOption(v.Type, "whole decimal list date time textLength custom") || !validOption(v.Operator, "between notBetween equal notEqual lessThan lessThanOrEqual greaterThan greaterThanOrEqual") || v.Formula1 == "" || !validText(v.Formula1+v.Formula2+v.Error+v.ErrorTitle+v.Prompt+v.PromptTitle) || !validOption(v.ErrorStyle, "stop warning information") {
		return fmt.Errorf("invalid data validation")
	}
	if v.Type == "custom" || v.Type == "list" {
		if v.Operator != "" || v.Formula2 != "" {
			return fmt.Errorf("unexpected validation operator or second formula")
		}
	} else if (v.Operator == "" || v.Operator == "between" || v.Operator == "notBetween") && v.Formula2 == "" {
		return fmt.Errorf("second bound required")
	}
	s.extras.validations = append(s.extras.validations, v)
	s.extras.validationSource = append(s.extras.validationSource, -1)
	s.extras.validationChanged = true
	return nil
}

// SetDataValidation replaces one zero-based rule from DataValidations.
// SetDataValidation 按从 0 开始的索引替换 DataValidations 中的一条规则。
func (s *Worksheet) SetDataValidation(index int, v DataValidation) error {
	e := &s.extras
	if index < 0 || index >= len(e.validations) {
		return fmt.Errorf("invalid validation index")
	}
	if err := new(Worksheet).AddDataValidation(v); err != nil {
		return err
	}
	e.validations[index] = v
	e.validationSource[index] = -1
	e.validationChanged = true
	return nil
}

func (s *Worksheet) DeleteDataValidation(index int) error {
	e := &s.extras
	if index < 0 || index >= len(e.validations) {
		return fmt.Errorf("invalid validation index")
	}
	e.validations = slices.Delete(e.validations, index, index+1)
	e.validationSource = slices.Delete(e.validationSource, index, index+1)
	e.validationChanged = true
	return nil
}

func (s *Worksheet) AddColorScale(v ColorScale) error {
	if s.chartOnly {
		return s.gridError()
	}
	if !validRange(v.Range) || v.MinColor == "" || v.MaxColor == "" || !checkColor(v.MinColor) || !checkColor(v.MaxColor) {
		return fmt.Errorf("invalid color scale")
	}
	s.extras.scales = append(s.extras.scales, v)
	return nil
}

// FreezePanes specifies the first scrollable cell. A1 removes the freeze.
// FreezePanes 指定首个可滚动的单元格。传入 A1 可取消冻结。
func (s *Worksheet) FreezePanes(ref string) error {
	if s.chartOnly {
		return s.gridError()
	}
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	s.extras.freeze = p.String()
	return nil
}

func (s *Worksheet) SetAutoFilter(ref string) error {
	if s.chartOnly {
		return s.gridError()
	}
	if !validRange(ref) {
		return fmt.Errorf("invalid filter range")
	}
	s.extras.filter = ref
	return nil
}

func (s *Worksheet) applyFeatures(p parts, file string, d *document) error {
	if s.protection != nil {
		d.put("sheetProtection", *s.protection)
	}
	if err := s.writeLayout(d); err != nil {
		return err
	}
	e := s.extras
	if e.filter != "" {
		d.put("autoFilter", `<autoFilter ref="`+e.filter+`"/>`)
	}
	if e.freeze != "" {
		pos, _ := parseRef(e.freeze)
		pane := ""
		if pos.row > 1 || pos.col > 1 {
			active := "bottomRight"
			if pos.row == 1 {
				active = "topRight"
			} else if pos.col == 1 {
				active = "bottomLeft"
			}
			pane = fmt.Sprintf(`<pane xSplit="%d" ySplit="%d" topLeftCell="%s" activePane="%s" state="frozen"/>`, pos.col-1, pos.row-1, pos, active)
		}
		views := d.get("sheetViews")
		if views == "" {
			views = `<sheetViews><sheetView workbookViewId="0"/></sheetViews>`
		}
		group, err := splitXML(views)
		if err != nil {
			return err
		}
		view, err := splitXML(group.get("sheetView"))
		if err != nil {
			return err
		}
		view.put("pane", pane)
		view.order("pane selection pivotSelection extLst")
		group.put("sheetView", view.String())
		d.put("sheetViews", group.String())
	}
	if err := s.writeView(d); err != nil {
		return err
	}
	if e.validationChanged && len(e.validations) == 0 {
		d.put("dataValidations", "")
	} else if e.validationChanged {
		src := d.get("dataValidations")
		if src == "" {
			src = "<dataValidations/>"
		}
		group, err := splitXML(src)
		if err != nil {
			return err
		}
		group.head = setAttr(group.head, "count", strconv.Itoa(len(e.validations)))
		var original, other []xmlBlock
		for _, b := range group.blocks {
			if b.tag == "dataValidation" {
				original = append(original, b)
			} else {
				other = append(other, b)
			}
		}
		group.blocks = nil
		for i, v := range e.validations {
			// 删除规则后，当前下标与原始 XML 中的顺序可能不同。非负值指向原规则，
			// 保留其扩展属性。-1 表示新增或替换，需要重新编码。
			// Deletions can shift the current index. A nonnegative source index reuses
			// the original rule with its extension attributes. Encode new or replaced rules marked -1.
			idx := e.validationSource[i]
			if idx >= len(original) {
				return fmt.Errorf("missing validation rule %d", idx)
			}
			if idx >= 0 {
				group.blocks = append(group.blocks, original[idx])
				continue
			}
			raw, err := element("dataValidation", v)
			if err != nil {
				return err
			}
			group.blocks = append(group.blocks, xmlBlock{"dataValidation", raw})
		}
		group.blocks = append(group.blocks, other...)
		d.put("dataValidations", group.String())
	}
	s.appendFormats(d)
	if err := s.writeTables(p, file, d); err != nil {
		return err
	}
	if err := s.writeLinks(p, file, d); err != nil {
		return err
	}
	if err := s.writeComments(p, file, d); err != nil {
		return err
	}
	return s.writeDrawings(p, file, d)
}

func (s *Worksheet) appendFormats(d *document) {
	e := &s.extras
	for i, v := range e.scales {
		raw := fmt.Sprintf(`<conditionalFormatting sqref="%s"><cfRule type="colorScale" priority="%d"><colorScale><cfvo type="min"/><cfvo type="max"/><color %s/><color %s/></colorScale></cfRule></conditionalFormatting>`, v.Range, e.priority+i+1, colorAttribute(v.MinColor), colorAttribute(v.MaxColor))
		d.blocks = append(d.blocks, xmlBlock{"conditionalFormatting", raw})
	}
	for i, rule := range e.rules {
		body := ""
		if rule.Formula != "" {
			body = "<formula>" + escape(rule.Formula) + "</formula>"
		}
		raw := fmt.Sprintf(`<conditionalFormatting sqref="%s"><cfRule type="%s" priority="%d" dxfId="%d" stopIfTrue="%t"%s>%s</cfRule></conditionalFormatting>`, rule.Range, rule.kind, e.priority+len(e.scales)+i+1, rule.styleID, rule.StopIfTrue, rule.attrs, body)
		d.blocks = append(d.blocks, xmlBlock{"conditionalFormatting", raw})
	}
	for i, v := range e.visuals {
		raw := fmt.Sprintf(`<conditionalFormatting sqref="%s"><cfRule type="%s" priority="%d">%s</cfRule></conditionalFormatting>`, v.ref, v.kind, e.priority+len(e.scales)+len(e.rules)+i+1, v.body)
		d.blocks = append(d.blocks, xmlBlock{"conditionalFormatting", raw})
	}
}
