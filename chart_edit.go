package openpyxl

import (
	"encoding/xml"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

// ChartAxis describes one chart axis for SetChartAxis. Empty fields clear
// the corresponding setting. Nil Min or Max restores automatic bounds.
// ChartAxis 描述 SetChartAxis 使用的一个图表轴。空字段清除对应设置，Min 或 Max 为 nil 时恢复自动边界。
type ChartAxis struct {
	Title        string
	NumberFormat string
	Min, Max     *float64
	MajorUnit    float64
	MinorUnit    float64
	LogBase      float64
	Gridlines    bool
	Hidden       bool
}

// editChart resolves an object index into a loaded chart part or a pending chart.
// editChart 将对象索引解析为已加载的图表部件或待写入的图表。
func (s *Worksheet) editChart(index int, edit func(raw string) (string, error)) error {
	if index < 0 {
		return fmt.Errorf("invalid object index")
	}
	if file := s.extras.drawingFile; file != "" {
		p := s.book.source
		drawing, err := splitXML(p[file])
		if err != nil {
			return err
		}
		n := 0
		for _, b := range drawing.blocks {
			meta, err := objectInfo(b.raw)
			if err != nil {
				return err
			}
			if meta.ID == "" {
				continue
			}
			if n == index {
				if meta.Kind != "chart" {
					return fmt.Errorf("object at index %d is not a chart", index)
				}
				target, err := p.target(file, meta.ID)
				if err != nil {
					return err
				}
				raw, ok := p[target]
				if !ok {
					return fmt.Errorf("missing chart part %s", target)
				}
				next, err := edit(raw)
				if err != nil {
					return err
				}
				p[target] = next
				return nil
			}
			n++
		}
		index -= n
	}
	if index < 0 || index >= len(s.extras.drawings) {
		return fmt.Errorf("invalid object index")
	}
	d := &s.extras.drawings[index]
	if d.format != "chart" {
		return fmt.Errorf("object at index is not a chart")
	}
	next, err := edit(d.data)
	if err != nil {
		return err
	}
	d.data = next
	return nil
}

func xmlNamespaces(head string) map[string]string {
	ns := map[string]string{}
	dec := xml.NewDecoder(strings.NewReader(head))
	tok, err := dec.Token()
	if err != nil {
		return ns
	}
	start, ok := tok.(xml.StartElement)
	if !ok {
		return ns
	}
	for _, a := range start.Attr {
		if a.Name.Space == "xmlns" {
			ns[a.Value] = a.Name.Local + ":"
		} else if a.Name.Space == "" && a.Name.Local == "xmlns" {
			ns[a.Value] = ""
		}
	}
	return ns
}

// chartNamespaces finds the chart and drawing prefixes used by a chart part.
// chartNamespaces 查找图表部件使用的图表和绘图命名空间前缀。
func chartNamespaces(root *document) (string, string) {
	ns := xmlNamespaces(root.head)
	chart, ok := ns[chartNS]
	if !ok {
		chart = ""
	}
	art, ok := ns[artNS]
	if !ok {
		art = "a:"
		root.head = setAttr(root.head, "xmlns:a", artNS)
	}
	return chart, art
}

func chartTitleXML(prefix, art, title string) string {
	if title == "" {
		return ""
	}
	p := func(tag string) string { return prefix + tag }
	a := func(tag string) string { return art + tag }
	return "<" + p("title") + "><" + p("tx") + "><" + p("rich") + "><" + a("bodyPr") + "/><" + a("lstStyle") + "/><" + a("p") + "><" + a("r") + "><" + a("t") + ">" + escape(title) + "</" + a("t") + "></" + a("r") + "></" + a("p") + "></" + p("rich") + "></" + p("tx") + "></" + p("title") + ">"
}

func deleteBlocks(d *document, tags ...string) {
	d.blocks = slices.DeleteFunc(d.blocks, func(b xmlBlock) bool {
		return slices.Contains(tags, b.tag)
	})
}

// SetChartTitle changes only the title of a chart, including on a chart sheet.
// An empty title suppresses Excel's automatically generated title.
// SetChartTitle 仅修改图表标题，也适用于独立图表页。传入空字符串可禁止 Excel 自动生成标题。
func (s *Worksheet) SetChartTitle(index int, title string) error {
	if !validText(title) {
		return fmt.Errorf("invalid chart title")
	}
	return s.editChart(index, func(raw string) (string, error) {
		return withChartTitle(raw, title)
	})
}

func withChartTitle(raw, title string) (string, error) {
	root, err := splitXML(raw)
	if err != nil {
		return "", err
	}
	chartPrefix, artPrefix := chartNamespaces(&root)
	chart, err := splitXML(root.get("chart"))
	if err != nil {
		return "", err
	}
	if root.get("chart") == "" {
		return "", fmt.Errorf("chart has no chart element")
	}
	deleteBlocks(&chart, "title", "autoTitleDeleted")
	if title == "" {
		chart.blocks = slices.Insert(chart.blocks, 0, xmlBlock{"autoTitleDeleted", `<` + chartPrefix + `autoTitleDeleted val="1"/>`})
	} else {
		chart.blocks = slices.Insert(chart.blocks, 0, xmlBlock{"title", chartTitleXML(chartPrefix, artPrefix, title)})
	}
	root.put("chart", chart.String())
	return root.String(), nil
}

func validateChartAxis(opts ChartAxis) error {
	if !validText(opts.Title) || !validText(opts.NumberFormat) {
		return fmt.Errorf("invalid chart axis text")
	}
	if opts.Min != nil && !finite(*opts.Min) || opts.Max != nil && !finite(*opts.Max) {
		return fmt.Errorf("invalid chart axis bounds")
	}
	if opts.Min != nil && opts.Max != nil && *opts.Min >= *opts.Max {
		return fmt.Errorf("chart axis minimum must be below maximum")
	}
	if !finite(opts.MajorUnit) || opts.MajorUnit < 0 || !finite(opts.MinorUnit) || opts.MinorUnit < 0 {
		return fmt.Errorf("invalid chart axis unit")
	}
	if !finite(opts.LogBase) || opts.LogBase != 0 && (opts.LogBase <= 1 || opts.LogBase > 1000) {
		return fmt.Errorf("invalid chart axis log base")
	}
	return nil
}

func axisOrder(tag string) string {
	switch tag {
	case "catAx":
		return "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl extLst"
	case "valAx":
		return "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt crossBetween majorUnit minorUnit dispUnits extLst"
	case "dateAx":
		return "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt auto lblOffset baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit extLst"
	case "serAx":
		return "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt tickLblSkip tickMarkSkip extLst"
	}
	return ""
}

func axisIndex(plotArea *document, axis string) (int, error) {
	var cats, vals, sers []int
	for i, b := range plotArea.blocks {
		switch b.tag {
		case "catAx", "dateAx":
			cats = append(cats, i)
		case "valAx":
			vals = append(vals, i)
		case "serAx":
			sers = append(sers, i)
		}
	}
	x, y, z := -1, -1, -1
	if len(cats) > 0 {
		x = cats[0]
		if len(vals) > 0 {
			y = vals[0]
		}
	} else if len(vals) > 0 {
		x = vals[0]
		if len(vals) > 1 {
			y = vals[1]
		}
	}
	if len(sers) > 0 {
		z = sers[0]
	}
	switch axis {
	case "x":
		if x >= 0 {
			return x, nil
		}
	case "y":
		if y >= 0 {
			return y, nil
		}
	case "y2":
		if len(cats) > 0 && len(vals) > 1 {
			return vals[1], nil
		}
	case "z":
		if z >= 0 {
			return z, nil
		}
	}
	return -1, fmt.Errorf("chart has no %s axis", axis)
}

// SetChartAxis replaces settings on the x (category/first value), y (value)
// y2 (secondary value) or z (series) axis of a chart. Chart objects are indexed like Objects.
// If both Min and Max are nil the automatic bounds are kept.
// SetChartAxis 替换图表 x（类别/首个数值）、y（数值）、y2（次数值）或 z（系列）轴的设置。图表索引与 Objects 一致。
// Min 和 Max 均为 nil 时使用自动边界。
func (s *Worksheet) SetChartAxis(index int, axis string, opts ChartAxis) error {
	axis = strings.ToLower(axis)
	if axis != "x" && axis != "y" && axis != "y2" && axis != "z" {
		return fmt.Errorf("invalid chart axis %q", axis)
	}
	if err := validateChartAxis(opts); err != nil {
		return err
	}
	return s.editChart(index, func(raw string) (string, error) {
		root, err := splitXML(raw)
		if err != nil {
			return "", err
		}
		chartPrefix, artPrefix := chartNamespaces(&root)
		chartRaw := root.get("chart")
		if chartRaw == "" {
			return "", fmt.Errorf("chart has no chart element")
		}
		chart, err := splitXML(chartRaw)
		if err != nil {
			return "", err
		}
		plotRaw := chart.get("plotArea")
		if plotRaw == "" {
			return "", fmt.Errorf("chart has no plot area")
		}
		plotArea, err := splitXML(plotRaw)
		if err != nil {
			return "", err
		}
		idx, err := axisIndex(&plotArea, axis)
		if err != nil {
			return "", err
		}
		blockTag := plotArea.blocks[idx].tag
		if (opts.MajorUnit > 0 || opts.MinorUnit > 0) && blockTag != "valAx" && blockTag != "dateAx" {
			return "", fmt.Errorf("axis %q does not support major or minor units", axis)
		}
		ax, err := splitXML(plotArea.blocks[idx].raw)
		if err != nil {
			return "", err
		}
		scalingRaw := ax.get("scaling")
		if scalingRaw == "" {
			scalingRaw = "<" + chartPrefix + "scaling></" + chartPrefix + "scaling>"
		}
		scaling, err := splitXML(scalingRaw)
		if err != nil {
			return "", err
		}
		if scaling.get("orientation") == "" {
			scaling.put("orientation", "<"+chartPrefix+`orientation val="minMax"/>`)
		}
		putVal := func(tag string, ok bool, value float64) {
			if !ok {
				deleteBlocks(&scaling, tag)
				return
			}
			scaling.put(tag, "<"+chartPrefix+tag+` val="`+strconv.FormatFloat(value, 'g', -1, 64)+`"/>`)
		}
		putVal("logBase", opts.LogBase > 0, opts.LogBase)
		putVal("max", opts.Max != nil, valueOrZero(opts.Max))
		putVal("min", opts.Min != nil, valueOrZero(opts.Min))
		scaling.order("logBase orientation max min extLst")
		ax.put("scaling", scaling.String())
		if opts.Hidden {
			ax.put("delete", "<"+chartPrefix+`delete val="1"/>`)
		} else {
			deleteBlocks(&ax, "delete")
		}
		if opts.Gridlines {
			if ax.get("majorGridlines") == "" {
				ax.put("majorGridlines", "<"+chartPrefix+"majorGridlines/>")
			}
		} else {
			deleteBlocks(&ax, "majorGridlines")
		}
		if opts.Title != "" {
			ax.put("title", chartTitleXML(chartPrefix, artPrefix, opts.Title))
		} else {
			deleteBlocks(&ax, "title")
		}
		if opts.NumberFormat != "" {
			ax.put("numFmt", "<"+chartPrefix+`numFmt formatCode="`+escape(opts.NumberFormat)+`" sourceLinked="0"/>`)
		} else {
			deleteBlocks(&ax, "numFmt")
		}
		for _, unit := range []struct {
			tag   string
			value float64
		}{{"majorUnit", opts.MajorUnit}, {"minorUnit", opts.MinorUnit}} {
			if unit.value > 0 {
				ax.put(unit.tag, "<"+chartPrefix+unit.tag+` val="`+strconv.FormatFloat(unit.value, 'g', -1, 64)+`"/>`)
			} else {
				deleteBlocks(&ax, unit.tag)
			}
		}
		ax.order(axisOrder(blockTag))
		plotArea.blocks[idx].raw = ax.String()
		chart.put("plotArea", plotArea.String())
		root.put("chart", chart.String())
		return root.String(), nil
	})
}

func valueOrZero(v *float64) float64 {
	if v == nil {
		return 0
	}
	return *v
}

func seriesOrder(plotTag string) string {
	switch plotTag {
	case "barChart", "bar3DChart":
		return "idx order tx spPr invertIfNegative pictureOptions dPt dLbls trendline errBars cat val shape extLst"
	case "lineChart", "line3DChart":
		return "idx order tx spPr marker dPt dLbls trendline errBars cat val smooth extLst"
	case "areaChart", "area3DChart":
		return "idx order tx spPr pictureOptions dPt dLbls trendline errBars cat val extLst"
	case "scatterChart":
		return "idx order tx spPr marker dPt dLbls trendline errBars xVal yVal smooth extLst"
	case "bubbleChart":
		return "idx order tx spPr invertIfNegative dPt dLbls trendline errBars xVal yVal bubbleSize bubble3D extLst"
	case "pieChart", "pie3DChart", "doughnutChart", "ofPieChart":
		return "idx order tx spPr explosion dPt dLbls cat val extLst"
	case "radarChart":
		return "idx order tx spPr marker dPt dLbls cat val extLst"
	}
	return "idx order tx spPr marker dPt dLbls trendline errBars cat val xVal yVal bubbleSize bubble3D smooth extLst"
}

func seriesBase(plotTag string) string {
	return strings.TrimSuffix(strings.TrimSuffix(plotTag, "Chart"), "3D")
}

// editChartSeries locates a series by its global idx (or order when idx is
// absent) across plot groups and writes back the modified series.
// editChartSeries 在各绘图组中按全局 idx（缺少时按顺序）定位系列并写回修改结果。
func (s *Worksheet) editChartSeries(index, series int, edit func(plotTag string, ser *document, chartPrefix, artPrefix string) error) error {
	if series < 0 {
		return fmt.Errorf("invalid series index")
	}
	return s.editChart(index, func(raw string) (string, error) {
		root, err := splitXML(raw)
		if err != nil {
			return "", err
		}
		chartPrefix, artPrefix := chartNamespaces(&root)
		chartRaw := root.get("chart")
		if chartRaw == "" {
			return "", fmt.Errorf("chart has no chart element")
		}
		chart, err := splitXML(chartRaw)
		if err != nil {
			return "", err
		}
		plotRaw := chart.get("plotArea")
		if plotRaw == "" {
			return "", fmt.Errorf("chart has no plot area")
		}
		plotArea, err := splitXML(plotRaw)
		if err != nil {
			return "", err
		}
		type position_ struct {
			plotIdx, serIdx int
			idx             int
			hasIdx          bool
			plotTag         string
		}
		var found []position_
		hasAnyIdx := false
		for i, b := range plotArea.blocks {
			if !strings.HasSuffix(b.tag, "Chart") {
				continue
			}
			group, err := splitXML(b.raw)
			if err != nil {
				return "", err
			}
			for j, sb := range group.blocks {
				if sb.tag != "ser" {
					continue
				}
				ser, err := splitXML(sb.raw)
				if err != nil {
					return "", err
				}
				item := position_{plotIdx: i, serIdx: j, plotTag: b.tag}
				if idxRaw := ser.get("idx"); idxRaw != "" {
					if n, err := strconv.Atoi(attr(idxRaw, "val")); err == nil {
						item.idx, item.hasIdx, hasAnyIdx = n, true, true
					}
				}
				found = append(found, item)
			}
		}
		if len(found) == 0 {
			return "", fmt.Errorf("chart has no series")
		}
		match := -1
		if hasAnyIdx {
			for i, v := range found {
				if v.hasIdx && v.idx == series {
					match = i
					break
				}
			}
		} else if series < len(found) {
			match = series
		}
		if match < 0 {
			return "", fmt.Errorf("invalid series index %d", series)
		}
		target := found[match]
		group, err := splitXML(plotArea.blocks[target.plotIdx].raw)
		if err != nil {
			return "", err
		}
		ser, err := splitXML(group.blocks[target.serIdx].raw)
		if err != nil {
			return "", err
		}
		if err := edit(target.plotTag, &ser, chartPrefix, artPrefix); err != nil {
			return "", err
		}
		ser.order(seriesOrder(target.plotTag))
		group.blocks[target.serIdx].raw = ser.String()
		plotArea.blocks[target.plotIdx].raw = group.String()
		chart.put("plotArea", plotArea.String())
		root.put("chart", chart.String())
		return root.String(), nil
	})
}

// SetChartSeriesName replaces the literal title of a series; an empty name removes it.
// SetChartSeriesName 替换系列的文字标题，空字符串表示删除标题。
func (s *Worksheet) SetChartSeriesName(index, series int, name string) error {
	if !validText(name) {
		return fmt.Errorf("invalid series name")
	}
	return s.editChartSeries(index, series, func(plotTag string, ser *document, chartPrefix, artPrefix string) error {
		if name == "" {
			deleteBlocks(ser, "tx")
			return nil
		}
		ser.put("tx", "<"+chartPrefix+"tx><"+chartPrefix+"v>"+escape(name)+"</"+chartPrefix+"v></"+chartPrefix+"tx>")
		return nil
	})
}

func chartColor(c string) (string, error) {
	if c == "" {
		return "", nil
	}
	if strings.HasPrefix(c, "theme:") {
		return "", fmt.Errorf("chart colors must use RRGGBB or AARRGGBB")
	}
	if strings.ContainsAny(c, "@:") || !checkColor(c) {
		return "", fmt.Errorf("invalid chart color")
	}
	c = strings.ToUpper(c)
	if len(c) == 8 {
		c = c[2:]
	}
	return c, nil
}

// SetChartSeriesColor sets the series fill and line color. An empty color
// removes the solid fill from the series and clears its line fill.
// SetChartSeriesColor 设置系列填充和线条颜色。空字符串移除系列的纯色填充并清除线条填充。
func (s *Worksheet) SetChartSeriesColor(index, series int, color string) error {
	c, err := chartColor(color)
	if err != nil {
		return err
	}
	return s.editChartSeries(index, series, func(plotTag string, ser *document, chartPrefix, artPrefix string) error {
		var err error
		raw := ser.get("spPr")
		if raw == "" && c == "" {
			return nil
		}
		sp := document{head: "<" + artPrefix + "spPr>", tail: "</" + artPrefix + "spPr>"}
		if raw != "" {
			sp, err = splitXML(raw)
			if err != nil {
				return err
			}
		}
		deleteBlocks(&sp, "solidFill", "gradFill", "noFill", "pattFill")
		if c != "" {
			sp.put("solidFill", "<"+artPrefix+"solidFill><"+artPrefix+`srgbClr val="`+c+`"/></`+artPrefix+"solidFill>")
		}
		lnRaw := sp.get("ln")
		if c != "" || lnRaw != "" {
			ln := document{head: "<" + artPrefix + "ln>", tail: "</" + artPrefix + "ln>"}
			if lnRaw != "" {
				ln, err = splitXML(lnRaw)
				if err != nil {
					return err
				}
			}
			deleteBlocks(&ln, "solidFill", "gradFill", "noFill", "pattFill")
			if c != "" {
				ln.put("solidFill", "<"+artPrefix+"solidFill><"+artPrefix+`srgbClr val="`+c+`"/></`+artPrefix+"solidFill>")
			}
			ln.order("noFill solidFill gradFill pattFill prstDash custDash round bevel miter headEnd tailEnd extLst")
			sp.put("ln", ln.String())
		}
		sp.order("xfrm custGeom prstGeom noFill gradFill solidFill pattFill ln scene3d sp3d extLst")
		ser.put("spPr", sp.String())
		return nil
	})
}

// SetChartSeriesLabels shows or hides value labels on one series.
// SetChartSeriesLabels 显示或隐藏单个系列的数值标签。
func (s *Worksheet) SetChartSeriesLabels(index, series int, show bool) error {
	return s.editChartSeries(index, series, func(plotTag string, ser *document, chartPrefix, artPrefix string) error {
		raw := ser.get("dLbls")
		dl := document{head: "<" + chartPrefix + "dLbls>", tail: "</" + chartPrefix + "dLbls>"}
		if raw != "" {
			var err error
			dl, err = splitXML(raw)
			if err != nil {
				return err
			}
		}
		deleteBlocks(&dl, "showVal", "delete")
		if show {
			dl.put("showVal", "<"+chartPrefix+`showVal val="1"/>`)
		} else {
			dl.put("delete", "<"+chartPrefix+`delete val="1"/>`)
		}
		dl.order("dLbl dLbl delete numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize showLeaderLines separator extLst")
		ser.put("dLbls", dl.String())
		return nil
	})
}

func markerCapable(plotTag string) bool {
	switch seriesBase(plotTag) {
	case "line", "scatter", "radar", "stock":
		return true
	}
	return false
}

// SetChartSeriesMarker sets the marker symbol and optional size (0 leaves the
// size automatic) for line, scatter or radar series. An empty symbol removes
// the marker element and "none" disables the marker.
// SetChartSeriesMarker 设置折线、散点或雷达系列的标记符号及可选大小（0 表示自动）。空符号移除标记元素，
// "none" 表示禁用标记。
func (s *Worksheet) SetChartSeriesMarker(index, series int, symbol string, size int) error {
	valid := map[string]bool{"": true, "none": true, "circle": true, "dash": true, "diamond": true, "dot": true, "picture": true, "plus": true, "square": true, "star": true, "triangle": true, "x": true, "auto": true}
	if !valid[symbol] || size < 0 || size == 1 || size > 72 {
		return fmt.Errorf("invalid chart marker")
	}
	return s.editChartSeries(index, series, func(plotTag string, ser *document, chartPrefix, artPrefix string) error {
		if !markerCapable(plotTag) {
			return fmt.Errorf("chart series does not support markers")
		}
		if symbol == "" {
			deleteBlocks(ser, "marker")
			return nil
		}
		raw := ser.get("marker")
		m := document{head: "<" + chartPrefix + "marker>", tail: "</" + chartPrefix + "marker>"}
		if raw != "" {
			var err error
			m, err = splitXML(raw)
			if err != nil {
				return err
			}
		}
		m.put("symbol", "<"+chartPrefix+`symbol val="`+symbol+`"/>`)
		if size > 0 {
			m.put("size", "<"+chartPrefix+`size val="`+strconv.Itoa(size)+`"/>`)
		} else {
			deleteBlocks(&m, "size")
		}
		m.order("symbol size spPr extLst")
		ser.put("marker", m.String())
		return nil
	})
}

// SetChartSeriesSmooth enables or disables smoothed lines on line or scatter series.
// SetChartSeriesSmooth 启用或关闭折线或散点系列的平滑线条。
func (s *Worksheet) SetChartSeriesSmooth(index, series int, smooth bool) error {
	return s.editChartSeries(index, series, func(plotTag string, ser *document, chartPrefix, artPrefix string) error {
		switch seriesBase(plotTag) {
		case "line", "scatter", "stock":
		default:
			return fmt.Errorf("chart series does not support smoothing")
		}
		if smooth {
			ser.put("smooth", "<"+chartPrefix+`smooth val="1"/>`)
		} else {
			deleteBlocks(ser, "smooth")
		}
		return nil
	})
}

// SetObjectAnchor moves a one-cell anchored chart or image to another cell.
// Chart sheets use absolute anchors and reject this operation.
// SetObjectAnchor 将采用单单元格锚点的图表或图片移动到另一个单元格。独立图表页使用绝对锚点，拒绝此操作。
func (s *Worksheet) SetObjectAnchor(index int, ref string) error {
	p, err := parseRef(ref)
	if err != nil {
		return err
	}
	file, doc, bi, rem, found, err := s.findObjectAnchor(index)
	if err != nil {
		return err
	}
	if found {
		if s.chartOnly {
			return fmt.Errorf("chart sheet objects use absolute anchors")
		}
		b := doc.blocks[bi]
		if b.tag != "oneCellAnchor" {
			return fmt.Errorf("object does not use a one-cell anchor")
		}
		anchor, err := splitXML(b.raw)
		if err != nil {
			return err
		}
		fromRaw := anchor.get("from")
		if fromRaw == "" {
			return fmt.Errorf("missing drawing anchor")
		}
		from, err := splitXML(fromRaw)
		if err != nil {
			return err
		}
		setMarker(&from, elementPrefix(b.raw), p)
		anchor.put("from", from.String())
		doc.blocks[bi].raw = anchor.String()
		s.book.source[file] = doc.String()
		return nil
	}
	if rem < 0 || rem >= len(s.extras.drawings) {
		return fmt.Errorf("invalid object index")
	}
	if s.chartOnly {
		return fmt.Errorf("chart sheet objects use absolute anchors")
	}
	s.extras.drawings[rem].anchor = p
	return nil
}

func setElementText(raw, text string) string {
	i := strings.IndexByte(raw, '>')
	if i < 0 {
		return raw
	}
	if i > 0 && raw[i-1] == '/' {
		name := raw[:i-1]
		return name + ">" + text + "</" + elementName(name) + ">"
	}
	j := strings.LastIndexByte(raw, '<')
	if j < i {
		return raw
	}
	return raw[:i+1] + text + raw[j:]
}

func elementName(raw string) string {
	raw = strings.TrimPrefix(raw, "<")
	if i := strings.IndexByte(raw, ':'); i >= 0 {
		return raw[:i+1] + elementName(raw[i+1:])
	}
	return raw
}

func setMarker(m *document, prefix string, p position) {
	setLeaf := func(tag, value string) {
		raw := m.get(tag)
		if raw == "" {
			m.put(tag, "<"+prefix+tag+">"+value+"</"+prefix+tag+">")
			return
		}
		m.put(tag, setElementText(raw, value))
	}
	setLeaf("col", strconv.Itoa(p.col-1))
	setLeaf("colOff", "0")
	setLeaf("row", strconv.Itoa(p.row-1))
	setLeaf("rowOff", "0")
	m.order("col colOff row rowOff")
}

func elementPrefix(raw string) string {
	raw = strings.TrimPrefix(raw, "<")
	end := strings.IndexAny(raw, " \t\r\n/>")
	if end >= 0 {
		raw = raw[:end]
	}
	if i := strings.IndexByte(raw, ':'); i >= 0 {
		return raw[:i+1]
	}
	return ""
}

func (s *Worksheet) findObjectAnchor(index int) (file string, doc document, blockIdx, remaining int, found bool, err error) {
	if index < 0 {
		return "", document{}, -1, 0, false, fmt.Errorf("invalid object index")
	}
	file = s.extras.drawingFile
	if file == "" {
		return "", document{}, -1, index, false, nil
	}
	doc, err = splitXML(s.book.source[file])
	if err != nil {
		return "", document{}, -1, 0, false, err
	}
	n := 0
	for i, b := range doc.blocks {
		meta, err := objectInfo(b.raw)
		if err != nil {
			return "", document{}, -1, 0, false, err
		}
		if meta.ID == "" {
			continue
		}
		if n == index {
			return file, doc, i, 0, true, nil
		}
		n++
	}
	return "", document{}, -1, index - n, false, nil
}

func putAfter(d *document, after, tag, raw string) {
	for i, b := range d.blocks {
		if b.tag == tag {
			d.blocks[i].raw = raw
			return
		}
	}
	for i, b := range d.blocks {
		if b.tag == after {
			d.blocks = slices.Insert(d.blocks, i+1, xmlBlock{tag, raw})
			return
		}
	}
	d.put(tag, raw)
}

// SetObjectSize resizes a chart or image in pixels. Two-cell anchored objects
// are rejected because their size is defined by both anchor corners.
// SetObjectSize 以像素为单位调整图表或图片大小。采用双单元格锚点的对象由两个角点定义大小，拒绝此操作。
func (s *Worksheet) SetObjectSize(index int, width, height int) error {
	if width < 1 || height < 1 || width > 100000 || height > 100000 {
		return fmt.Errorf("invalid object size")
	}
	file, doc, bi, rem, found, err := s.findObjectAnchor(index)
	if err != nil {
		return err
	}
	if !found {
		if rem < 0 || rem >= len(s.extras.drawings) {
			return fmt.Errorf("invalid object index")
		}
		s.extras.drawings[rem].width, s.extras.drawings[rem].height = width, height
		return nil
	}
	b := doc.blocks[bi]
	if b.tag != "oneCellAnchor" && b.tag != "absoluteAnchor" {
		return fmt.Errorf("object anchor cannot be resized")
	}
	anchor, err := splitXML(b.raw)
	if err != nil {
		return err
	}
	prefix := elementPrefix(b.raw)
	cx, cy := int(math.Round(float64(width)*9525)), int(math.Round(float64(height)*9525))
	raw := anchor.get("ext")
	if raw == "" {
		raw = fmt.Sprintf(`<%sext cx="%d" cy="%d"/>`, prefix, cx, cy)
	} else {
		raw = setAttr(setAttr(raw, "cx", strconv.Itoa(cx)), "cy", strconv.Itoa(cy))
	}
	after := "from"
	if b.tag == "absoluteAnchor" {
		after = "pos"
	}
	putAfter(&anchor, after, "ext", raw)
	doc.blocks[bi].raw = anchor.String()
	s.book.source[file] = doc.String()
	return nil
}

var cnvPrTag = regexp.MustCompile(`<(?:[\w.-]+:)?cNvPr\b[^>]*>`)

// SetObjectName changes the drawing name of a chart or image.
// SetObjectName 修改图表或图片的绘图名称。
func (s *Worksheet) SetObjectName(index int, name string) error {
	if strings.TrimSpace(name) == "" || !validText(name) {
		return fmt.Errorf("invalid object name")
	}
	file, doc, bi, rem, found, err := s.findObjectAnchor(index)
	if err != nil {
		return err
	}
	if !found {
		if rem < 0 || rem >= len(s.extras.drawings) {
			return fmt.Errorf("invalid object index")
		}
		s.extras.drawings[rem].name = name
		return nil
	}
	raw := doc.blocks[bi].raw
	loc := cnvPrTag.FindStringIndex(raw)
	if loc == nil {
		return fmt.Errorf("missing drawing object name")
	}
	doc.blocks[bi].raw = raw[:loc[0]] + setAttr(raw[loc[0]:loc[1]], "name", name) + raw[loc[1]:]
	s.book.source[file] = doc.String()
	return nil
}

// SetChartSeriesData replaces a series source and discards stale cached points.
// SetChartSeriesData 替换系列数据源并移除旧数据点缓存。
func (s *Worksheet) SetChartSeriesData(index, series int, sheet, categories, values, sizes string) error {
	src, err := s.book.Sheet(sheet)
	if err != nil {
		return err
	}
	if src.chartOnly {
		return src.gridError()
	}
	cat, n, err := chartRange(src.name, categories)
	if err != nil {
		return err
	}
	val, m, err := chartRange(src.name, values)
	if err != nil || m != n {
		return fmt.Errorf("invalid series values or length")
	}
	return s.editChartSeries(index, series, func(tag string, ser *document, p, _ string) error {
		put := func(key, ref, data string) {
			wrap := func(name, body string) string { return "<" + p + name + ">" + body + "</" + p + name + ">" }
			ser.put(key, wrap(key, wrap(ref, wrap("f", data))))
		}
		if tag == "bubbleChart" {
			size, count, err := chartRange(src.name, sizes)
			if err != nil || count != n {
				return fmt.Errorf("invalid bubble size range")
			}
			put("bubbleSize", "numRef", size)
		} else if sizes != "" {
			return fmt.Errorf("sizes require a bubble chart")
		}
		if tag == "scatterChart" || tag == "bubbleChart" {
			put("xVal", "numRef", cat)
			put("yVal", "numRef", val)
		} else {
			put("cat", "strRef", cat)
			put("val", "numRef", val)
		}
		return nil
	})
}

// SetChartLayout sets the plot rectangle in fractions of the chart area.
// SetChartLayout 按图表区域的比例设置绘图区矩形。
func (s *Worksheet) SetChartLayout(index int, x, y, width, height float64) error {
	if !finite(x+y+width+height) || x < 0 || y < 0 || width <= 0 || height <= 0 || x+width > 1 || y+height > 1 {
		return fmt.Errorf("invalid plot rectangle")
	}
	return s.editChart(index, func(raw string) (string, error) {
		root, err := splitXML(raw)
		if err != nil {
			return "", err
		}

		chart, err := splitXML(root.get("chart"))
		if err != nil {
			return "", err
		}
		plot, err := splitXML(chart.get("plotArea"))
		if err != nil {
			return "", err
		}
		layout := fmt.Sprintf(`<layout xmlns="%s"><manualLayout><layoutTarget val="inner"/><xMode val="edge"/><yMode val="edge"/><x val="%g"/><y val="%g"/><w val="%g"/><h val="%g"/></manualLayout></layout>`, chartNS, x, y, width, height)

		deleteBlocks(&plot, "layout")
		plot.blocks = slices.Insert(plot.blocks, 0, xmlBlock{"layout", layout})
		chart.put("plotArea", plot.String())
		root.put("chart", chart.String())
		return root.String(), nil
	})
}
