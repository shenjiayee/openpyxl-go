package openpyxl

import (
	"encoding/xml"
	"fmt"
	"strings"
)

// EmbeddedObject describes an embedded chart or image. Data contains chart
// XML or the original image bytes. Absolute anchors have no cell reference.
// EmbeddedObject 表示嵌入的图表或图片。Data 保存图表 XML 或图片原始字节。绝对锚点没有单元格引用。
type EmbeddedObject struct {
	Kind, Anchor string
	Data         []byte
}

// Objects returns the existing embedded objects followed by pending additions.
// Objects 先返回已有嵌入对象，再列出待写入的新对象。
func (s *Worksheet) Objects() ([]EmbeddedObject, error) {
	var out []EmbeddedObject
	p := s.book.source
	if file := s.extras.drawingFile; file != "" {
		drawing, err := splitXML(p[file])
		if err != nil {
			return nil, err
		}
		for _, block := range drawing.blocks {
			id, kind, anchor, err := objectInfo(block.raw)
			if err != nil {
				return nil, err
			}
			if id == "" {
				continue
			}
			target, err := p.target(file, id)
			if err != nil {
				return nil, err
			}
			data, ok := p[target]
			if !ok {
				return nil, fmt.Errorf("missing drawing part %s", target)
			}
			out = append(out, EmbeddedObject{kind, anchor, []byte(data)})
		}
	}
	for _, d := range s.extras.drawings {
		kind := "image"
		if d.format == "chart" {
			kind = "chart"
		}
		anchor := d.anchor.String()
		if s.chartOnly {
			anchor = ""
		}
		out = append(out, EmbeddedObject{kind, anchor, []byte(d.data)})
	}
	return out, nil
}

type PivotInfo struct {
	Name, SourceSheet, Source, Destination string
	RefreshOnLoad                          bool
}

func (s *Worksheet) PivotTables() ([]PivotInfo, error) {
	var out []PivotInfo
	p := s.book.source
	for _, file := range s.extras.pivotFiles {
		var def struct {
			Name     string `xml:"name,attr"`
			Location struct {
				Ref string `xml:"ref,attr"`
			} `xml:"location"`
		}
		if err := xml.Unmarshal([]byte(p[file]), &def); err != nil {
			return nil, err
		}
		var rels struct {
			Items []relationship `xml:"Relationship"`
		}
		if err := xml.Unmarshal([]byte(p[relFile(file)]), &rels); err != nil {
			return nil, err
		}
		location, _, _ := strings.Cut(def.Location.Ref, ":")
		info := PivotInfo{Name: def.Name, Destination: location}
		for _, rel := range rels.Items {
			if pathKind(rel.Kind) != "pivotCacheDefinition" {
				continue
			}
			name, err := p.target(file, rel.ID)
			if err != nil {
				return nil, err
			}
			var cache struct {
				Refresh bool `xml:"refreshOnLoad,attr"`
				Source  struct {
					Ref   string `xml:"ref,attr"`
					Sheet string `xml:"sheet,attr"`
				} `xml:"cacheSource>worksheetSource"`
			}
			if err := xml.Unmarshal([]byte(p[name]), &cache); err != nil {
				return nil, err
			}
			info.SourceSheet = cache.Source.Sheet
			info.Source = cache.Source.Ref
			info.RefreshOnLoad = cache.Refresh
		}
		out = append(out, info)
	}
	for _, v := range s.extras.pivots {
		out = append(out, PivotInfo{v.Name, s.name, v.Source, v.Destination, true})
	}
	return out, nil
}
func objectInfo(raw string) (string, string, string, error) {
	var item struct {
		From *struct {
			Row int `xml:"row"`
			Col int `xml:"col"`
		} `xml:"from"`
		Blip struct {
			ID string `xml:"embed,attr"`
		} `xml:"pic>blipFill>blip"`
		Chart struct {
			ID string `xml:"id,attr"`
		} `xml:"graphicFrame>graphic>graphicData>chart"`
	}
	if err := xml.Unmarshal([]byte(raw), &item); err != nil {
		return "", "", "", err
	}
	id, kind := item.Blip.ID, "image"
	if item.Chart.ID != "" {
		id, kind = item.Chart.ID, "chart"
	}
	anchor := ""
	if a := item.From; a != nil {
		if a.Row < 0 || a.Col < 0 || a.Row >= maxRow || a.Col >= maxCol {
			return "", "", "", fmt.Errorf("invalid drawing position")
		}
		anchor = position{a.Row + 1, a.Col + 1}.String()
	}

	return id, kind, anchor, nil
}
