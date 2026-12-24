package openpyxl

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"image"
	_ "image/jpeg"
	_ "image/png"
	"path"
	"strings"
)

const (
	xdrNS   = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
	artNS   = "http://schemas.openxmlformats.org/drawingml/2006/main"
	chartNS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
)

type drawing struct {
	anchor        position
	width, height int
	format, data  string
	name          string
}

// ChartSeries references one column of numeric values on the current sheet.
// ChartSeries 引用当前工作表中的一列数值。
type ChartSeries struct{ Name, Values, Type string }
type Chart struct {
	// SecondarySeries lists zero-based series indices assigned to the right value axis.
	// SecondarySeries 指定使用右侧数值轴的系列索引，从零开始。
	SecondarySeries                        []int
	SecondaryAxisTitle                     string
	BubbleSizes                            []string
	XAxisTitle, YAxisTitle, LegendPosition string
	ShowValues                             bool
	Style                                  int
	Series                                 []ChartSeries
	Type, Title, Categories, Values        string
	Width, Height                          int
}

func chartRange(sheet, ref string) (string, int, error) {
	r, err := parseRegion(ref)
	if err != nil || r.first.col != r.last.col {
		return "", 0, fmt.Errorf("expected a single-column range, got %q", ref)
	}
	col := strings.TrimSuffix(position{1, r.first.col}.String(), "1")
	return escape(fmt.Sprintf("'%s'!$%s$%d:$%s$%d", strings.ReplaceAll(sheet, "'", "''"), col, r.first.row, col, r.last.row)), r.last.row - r.first.row + 1, nil
}

func chartTitle(title string) string {
	if title == "" {
		return ""
	}
	return `<title><tx><rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>` + escape(title) + `</a:t></a:r></a:p></rich></tx></title>`
}

// AddChart anchors a chart at a worksheet cell. Dimensions are in pixels.
// AddChart 将图表锚定到指定单元格，宽高以像素为单位。
func (s *Worksheet) AddChart(ref string, c Chart) error {
	if s.chartOnly {
		return s.gridError()
	}
	anchor, err := parseRef(ref)
	if err != nil {
		return err
	}
	categories, n, err := chartRange(s.name, c.Categories)
	if err != nil {
		return err
	}
	if !validText(c.Title+c.XAxisTitle+c.YAxisTitle) || c.Style < 0 || c.Style > 48 || !validOption(c.LegendPosition, "none l r t b tr") || c.Width < 0 || c.Height < 0 || c.Width > 100000 || c.Height > 100000 {
		return fmt.Errorf("invalid chart settings")
	}
	if c.Width == 0 {
		c.Width = 600
	}
	if c.Height == 0 {
		c.Height = 360
	}
	type plotGroup struct {
		kind      string
		secondary bool
	}
	groups := map[plotGroup][]string{}
	var kinds []plotGroup
	series := append([]ChartSeries(nil), c.Series...)
	if c.Values != "" {
		series = append([]ChartSeries{{Values: c.Values}}, series...)
	}
	if len(series) == 0 || len(series) > 255 {
		return fmt.Errorf("chart needs 1-255 series")
	}
	secondary := map[int]bool{}
	for _, idx := range c.SecondarySeries {
		if idx < 0 || idx >= len(series) || secondary[idx] || !validOption(c.Type, "column line area") {
			return fmt.Errorf("invalid secondary series %d", idx)
		}
		secondary[idx] = true
	}
	if len(secondary) == len(series) || !validText(c.SecondaryAxisTitle) || len(secondary) == 0 && c.SecondaryAxisTitle != "" {
		return fmt.Errorf("invalid secondary axis configuration")
	}
	base := strings.TrimSuffix(c.Type, "3D")
	depth := base != c.Type || base == "surface"
	noAxes := base == "pie" || base == "doughnut" || base == "ofPie"
	if noAxes && (c.XAxisTitle != "" || c.YAxisTitle != "") {
		return fmt.Errorf("chart has no axes")
	}
	if c.Type == "stock" && len(series) != 3 && len(series) != 4 {
		return fmt.Errorf("stock charts need high, low, close and optionally an initial open series")
	}
	if base == "surface" && (len(series) < 2 || n < 2 || c.ShowValues) {
		return fmt.Errorf("surface charts require a grid and do not support data labels")
	}
	if c.Type == "bubble" && len(c.BubbleSizes) != len(series) || c.Type != "bubble" && len(c.BubbleSizes) > 0 {
		return fmt.Errorf("expected one size range per bubble series")
	}
	for i, v := range series {
		kind := v.Type
		if kind == "" {
			kind = c.Type
		}
		if c.Type == "" || kind == "" || !validOption(kind, "column bar line pie area radar scatter doughnut column3D bar3D area3D line3D pie3D surface surface3D stock bubble ofPie") || !validText(v.Name) {
			return fmt.Errorf("invalid chart series")
		}
		if kind != c.Type && (!validOption(kind, "column line area") || !validOption(c.Type, "column line area")) {
			return fmt.Errorf("incompatible chart axes")
		}
		if (base == "pie" || base == "ofPie") && len(series) > 1 {
			return fmt.Errorf("pie charts accept one series")
		}
		values, m, err := chartRange(s.name, v.Values)
		if err != nil {
			return err
		}
		if n != m {
			return fmt.Errorf("series length mismatch")
		}
		key := plotGroup{kind, secondary[i]}
		if len(groups[key]) == 0 {
			kinds = append(kinds, key)
		}
		item := fmt.Sprintf(`<ser><idx val="%d"/><order val="%d"/>`, i, i)
		if v.Name != "" {
			item += "<tx><v>" + escape(v.Name) + "</v></tx>"
		}
		if kind == "scatter" || kind == "bubble" {
			item += "<xVal><numRef><f>" + categories + "</f></numRef></xVal><yVal><numRef><f>" + values + "</f></numRef></yVal>"
			if kind == "bubble" {
				size, count, err := chartRange(s.name, c.BubbleSizes[i])
				if err != nil || count != n {
					return fmt.Errorf("invalid bubble size range")
				}
				item += "<bubbleSize><numRef><f>" + size + "</f></numRef></bubbleSize>"
			}
		} else {
			item += "<cat><strRef><f>" + categories + "</f></strRef></cat><val><numRef><f>" + values + "</f></numRef></val>"
		}
		groups[key] = append(groups[key], item+"</ser>")
	}
	title := chartTitle(c.Title)
	view := ""
	if depth {
		rotation := 15
		if c.Type == "surface" {
			rotation = 90
		}
		view = fmt.Sprintf(`<view3D><rotX val="%d"/><rotY val="0"/><rAngAx val="1"/></view3D>`, rotation)
	}
	// 组合图的各组系列共用同一组轴 ID。axId 指向轴定义，crossAx 指向交叉轴。
	// 散点图与气泡图的两个方向都使用数值轴，带深度的坐标系还需系列轴。
	// Plot groups in a combination chart share axis IDs. axId selects an axis and
	// crossAx names its crossing partner. Scatter and bubble charts use two value
	// axes. Plots with depth also need a series axis.
	ids, axes := "", ""
	if !noAxes {
		ids = `<axId val="10"/><axId val="100"/>`
		cat, val := "b", "l"
		if base == "bar" {
			cat, val = "l", "b"
		}
		axes = `<catAx><axId val="10"/><scaling><orientation val="minMax"/></scaling><axPos val="` + cat + `"/>` + chartTitle(c.XAxisTitle) + `<crossAx val="100"/></catAx><valAx><axId val="100"/><scaling><orientation val="minMax"/></scaling><axPos val="` + val + `"/>` + chartTitle(c.YAxisTitle) + `<crossAx val="10"/></valAx>`
	}
	if depth && !noAxes {
		ids += `<axId val="1000"/>`
		axes += `<serAx><axId val="1000"/><scaling><orientation val="minMax"/></scaling><axPos val="b"/><crossAx val="100"/></serAx>`
	}
	if c.Type == "scatter" || c.Type == "bubble" {
		axes = strings.ReplaceAll(axes, "catAx", "valAx")
	}
	var plot strings.Builder
	if len(secondary) > 0 {
		axes += `<valAx><axId val="200"/><scaling><orientation val="minMax"/></scaling><axPos val="r"/>` + chartTitle(c.SecondaryAxisTitle) + `<crossAx val="10"/><crosses val="max"/></valAx>`
	}
	for _, key := range kinds {
		kind := key.kind
		groupIDs := ids
		if key.secondary {
			groupIDs = `<axId val="10"/><axId val="200"/>`
		}
		tag, settings := kind+"Chart", ""
		switch strings.TrimSuffix(kind, "3D") {
		case "ofPie":
			settings = `<ofPieType val="pie"/><varyColors val="1"/>`
		case "surface":
			settings = `<wireframe val="0"/>`
		case "column", "bar":
			dir := "col"
			if strings.HasPrefix(kind, "bar") {
				dir = "bar"
			}
			tag = "barChart"
			if depth {
				tag = "bar3DChart"
			}
			settings = `<barDir val="` + dir + `"/><grouping val="clustered"/>`
		case "area", "line":
			settings = `<grouping val="standard"/>`
		case "scatter":
			settings = `<scatterStyle val="lineMarker"/>`
		case "radar":
			settings = `<radarStyle val="marker"/>`
		case "pie", "doughnut":
			settings = `<varyColors val="1"/>`
		}
		suffix := ""
		if c.ShowValues {
			suffix = `<dLbls><showVal val="1"/></dLbls>`
		}
		if kind == "stock" {
			suffix += "<hiLowLines/>"
			if len(series) == 4 {
				suffix += `<upDownBars><gapWidth val="150"/><upBars/><downBars/></upDownBars>`
			}
		}
		fmt.Fprintf(&plot, "<%s>%s%s%s</%s>", tag, settings, strings.Join(groups[key], ""), suffix+groupIDs, tag)
	}
	legend := ""
	pos := c.LegendPosition
	if pos == "" && len(series) > 1 {
		pos = "r"
	}
	if pos != "" && pos != "none" {
		legend = `<legend><legendPos val="` + pos + `"/></legend>`
	}
	style := ""
	if c.Style > 0 {
		style = fmt.Sprintf(`<style val="%d"/>`, c.Style)
	}
	data := `<chartSpace xmlns="` + chartNS + `" xmlns:a="` + artNS + `">` + style + `<chart>` + title + view + "<plotArea>" + plot.String() + axes + "</plotArea>" + legend + `<plotVisOnly val="1"/></chart></chartSpace>`
	s.extras.drawings = append(s.extras.drawings, drawing{anchor: anchor, width: c.Width, height: c.Height, format: "chart", data: data})
	return nil
}

// AddImage embeds PNG or JPEG bytes at their native pixel size.
// AddImage 按原始像素尺寸嵌入 PNG 或 JPEG 图片。
func (s *Worksheet) AddImage(ref string, data []byte) error {
	if s.chartOnly {
		return s.gridError()
	}
	anchor, err := parseRef(ref)
	if err != nil {
		return err
	}
	cfg, kind, err := image.DecodeConfig(bytes.NewReader(data))
	if err != nil {
		return err
	}
	if kind != "png" && kind != "jpeg" || cfg.Width > 100000 || cfg.Height > 100000 {
		return fmt.Errorf("invalid image")
	}
	s.extras.drawings = append(s.extras.drawings, drawing{anchor: anchor, width: cfg.Width, height: cfg.Height, format: kind, data: string(data)})
	return nil
}

func (p parts) target(file, id string) (string, error) {
	var doc struct {
		Items []relationship `xml:"Relationship"`
	}
	if err := xml.Unmarshal([]byte(p[relFile(file)]), &doc); err != nil {
		return "", err
	}
	for _, r := range doc.Items {
		if r.ID == id && r.Mode != "External" {
			if strings.HasPrefix(r.Target, "/") {
				return strings.TrimPrefix(r.Target, "/"), nil
			}
			return path.Join(path.Dir(file), r.Target), nil
		}
	}
	return "", fmt.Errorf("unresolved relationship %s in %s", id, file)
}

func (s *Worksheet) writeDrawings(p parts, file string, d *document) error {
	if len(s.extras.drawings) == 0 {
		return nil
	}
	var drawingFile string
	if existing := d.get("drawing"); existing != "" {
		target, err := p.target(file, attr(existing, "id"))
		if err != nil {
			return err
		}
		drawingFile = target
	} else {
		drawingFile = p.allocate("xl/drawings/drawing", ".xml")
		if err := p.override(drawingFile, "application/vnd.openxmlformats-officedocument.drawing+xml"); err != nil {
			return err
		}
		id, err := p.link(file, drawingFile, "drawing")
		if err != nil {
			return err
		}
		d.put("drawing", `<drawing xmlns:r="`+relNS+`" r:id="`+id+`"/>`)
		p[drawingFile] = `<wsDr xmlns="` + xdrNS + `"/>`
	}
	doc, err := splitXML(p[drawingFile])
	if err != nil {
		return err
	}
	var maxID int
	dec := xml.NewDecoder(strings.NewReader(p[drawingFile]))
	for {
		tok, err := dec.Token()
		if err != nil {
			break
		}
		if t, ok := tok.(xml.StartElement); ok && t.Name.Local == "cNvPr" {
			for _, a := range t.Attr {
				if a.Name.Local == "id" {
					var i int
					fmt.Sscan(a.Value, &i)
					maxID = max(maxID, i)
				}
			}
		}
	}
	for _, ob := range s.extras.drawings {
		maxID++
		kind, target, mime := "image", "", "image/"+ob.format
		if ob.format == "chart" {
			kind = "chart"
			target = p.allocate("xl/charts/chart", ".xml")
			mime = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
		} else {
			target = p.allocate("xl/media/image", "."+ob.format)
		}
		p[target] = ob.data
		if err := p.override(target, mime); err != nil {
			return err
		}
		id, err := p.link(drawingFile, target, kind)
		if err != nil {
			return err
		}
		name := ob.name
		if name == "" {
			name = fmt.Sprintf("%s %d", kind, maxID)
		}
		meta := fmt.Sprintf(`<cNvPr id="%d" name="%s"/>`, maxID, escape(name))
		body := `<pic><nvPicPr>` + meta + `<cNvPicPr/></nvPicPr><blipFill><a:blip r:embed="` + id + `"/><a:stretch><a:fillRect/></a:stretch></blipFill><spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></spPr></pic>`
		if kind == "chart" {
			body = `<graphicFrame macro=""><nvGraphicFramePr>` + meta + `<cNvGraphicFramePr/></nvGraphicFramePr><xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xfrm><a:graphic><a:graphicData uri="` + chartNS + `"><c:chart xmlns:c="` + chartNS + `" r:id="` + id + `"/></a:graphicData></a:graphic></graphicFrame>`
		}
		raw := fmt.Sprintf(`<oneCellAnchor xmlns="%s" xmlns:a="%s" xmlns:r="%s"><from><col>%d</col><colOff>0</colOff><row>%d</row><rowOff>0</rowOff></from><ext cx="%d" cy="%d"/>%s<clientData/></oneCellAnchor>`, xdrNS, artNS, relNS, ob.anchor.col-1, ob.anchor.row-1, int64(ob.width)*9525, int64(ob.height)*9525, body)
		if s.chartOnly {
			raw = fmt.Sprintf(`<absoluteAnchor xmlns="%s" xmlns:a="%s" xmlns:r="%s"><pos x="0" y="0"/><ext cx="%d" cy="%d"/>%s<clientData/></absoluteAnchor>`, xdrNS, artNS, relNS, int64(ob.width)*9525, int64(ob.height)*9525, body)
			doc.blocks = append(doc.blocks, xmlBlock{"absoluteAnchor", raw})
		} else {
			doc.blocks = append(doc.blocks, xmlBlock{"oneCellAnchor", raw})
		}
	}
	p[drawingFile] = doc.String()
	return nil
}
