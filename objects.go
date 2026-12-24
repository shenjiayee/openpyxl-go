package openpyxl

import (
	"encoding/xml"
	"fmt"
	"math"
	"strings"
)

// EmbeddedObject describes an embedded chart or image. Data contains chart
// XML or the original image bytes. Absolute anchors have no cell reference.
// Name, Width and Height expose the drawing object's name and pixel size.
// EmbeddedObject 表示嵌入的图表或图片。Data 保存图表 XML 或图片原始字节。绝对锚点没有单元格引用。
// Name、Width 和 Height 分别表示绘图对象的名称和像素尺寸。
type EmbeddedObject struct {
	Kind, Anchor  string
	Data          []byte
	Name          string
	Width, Height int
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
			meta, err := objectInfo(block.raw)
			if err != nil {
				return nil, err
			}
			if meta.ID == "" {
				continue
			}
			target, err := p.target(file, meta.ID)
			if err != nil {
				return nil, err
			}
			data, ok := p[target]
			if !ok {
				return nil, fmt.Errorf("missing drawing part %s", target)
			}
			out = append(out, EmbeddedObject{Kind: meta.Kind, Anchor: meta.Anchor, Data: []byte(data), Name: meta.Name, Width: meta.Width, Height: meta.Height})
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
		out = append(out, EmbeddedObject{Kind: kind, Anchor: anchor, Data: []byte(d.data), Name: d.name, Width: d.width, Height: d.height})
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
					Link  string `xml:"id,attr"`
					Name  string `xml:"name,attr"`
				} `xml:"cacheSource>worksheetSource"`
			}
			if err := xml.Unmarshal([]byte(p[name]), &cache); err != nil {
				return nil, err
			}
			if cache.Source.Link != "" {
				info.RefreshOnLoad = cache.Refresh
				continue
			}
			info.SourceSheet = cache.Source.Sheet
			for _, pair := range s.book.renames {
				if strings.EqualFold(pair[0], info.SourceSheet) {
					info.SourceSheet = pair[1]
				}
			}
			info.Source = strings.ReplaceAll(cache.Source.Ref, "$", "")
			if info.Source == "" && cache.Source.Name != "" {
				for _, sheet := range s.book.sheets {
					for _, table := range sheet.extras.tables {
						if strings.EqualFold(table.Name, cache.Source.Name) {
							info.SourceSheet, info.Source = sheet.name, table.Range
						}
					}
				}
			}
			info.RefreshOnLoad = cache.Refresh
		}
		out = append(out, info)
	}
	for _, v := range s.extras.pivots {
		source := s.extras.pivotOptions[v.Name].SourceSheet
		if source == "" {
			source = s.name
		}
		out = append(out, PivotInfo{v.Name, source, v.Source, v.Destination, true})
	}
	return out, nil
}

type objectMeta struct {
	ID, Kind, Anchor, Name string
	Width, Height          int
}

func objectInfo(raw string) (objectMeta, error) {
	var item struct {
		From *struct {
			Row int `xml:"row"`
			Col int `xml:"col"`
		} `xml:"from"`
		Ext *struct {
			CX int64 `xml:"cx,attr"`
			CY int64 `xml:"cy,attr"`
		} `xml:"ext"`
		NvPr struct {
			Name string `xml:"name,attr"`
		} `xml:"pic>nvPicPr>cNvPr"`
		FrameNvPr struct {
			Name string `xml:"name,attr"`
		} `xml:"graphicFrame>nvGraphicFramePr>cNvPr"`
		Blip struct {
			ID string `xml:"embed,attr"`
		} `xml:"pic>blipFill>blip"`
		Chart struct {
			ID string `xml:"id,attr"`
		} `xml:"graphicFrame>graphic>graphicData>chart"`
	}
	if err := xml.Unmarshal([]byte(raw), &item); err != nil {
		return objectMeta{}, err
	}
	meta := objectMeta{ID: item.Blip.ID, Kind: "image"}
	if item.Chart.ID != "" {
		meta.ID, meta.Kind = item.Chart.ID, "chart"
	}
	if a := item.From; a != nil {
		if a.Row < 0 || a.Col < 0 || a.Row >= maxRow || a.Col >= maxCol {
			return objectMeta{}, fmt.Errorf("invalid drawing position")
		}
		meta.Anchor = position{a.Row + 1, a.Col + 1}.String()
	}
	if item.Ext != nil {
		meta.Width = int(math.Round(float64(item.Ext.CX) / 9525))
		meta.Height = int(math.Round(float64(item.Ext.CY) / 9525))
	}
	meta.Name = item.NvPr.Name
	if meta.Name == "" {
		meta.Name = item.FrameNvPr.Name
	}
	return meta, nil
}
