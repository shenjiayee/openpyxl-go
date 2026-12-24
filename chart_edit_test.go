package openpyxl

import (
	"bytes"
	"image"
	"image/png"
	"path/filepath"
	"testing"
)

func chartBook(t *testing.T) (*Workbook, *Worksheet, []byte) {
	t.Helper()
	b := NewWorkbook()
	s, err := b.AddSheet("Data")
	must(t, err)
	for _, row := range [][]any{
		{"Month", "Sales", "Cost"},
		{"Jan", 10, 5},
		{"Feb", 20, 8},
		{"Mar", 30, 12},
	} {
		must(t, s.Append(row...))
	}
	var img bytes.Buffer
	must(t, png.Encode(&img, image.NewRGBA(image.Rect(0, 0, 4, 3))))
	return b, s, img.Bytes()
}

func TestChartFineGrainedEdit(t *testing.T) {
	b, s, img := chartBook(t)
	must(t, s.AddChart("F2", Chart{
		Type:       "column",
		Title:      "Original",
		Categories: "A2:A4",
		Series: []ChartSeries{
			{Name: "Sales", Values: "B2:B4"},
			{Name: "Cost", Values: "C2:C4", Type: "line"},
		},
	}))
	must(t, s.AddChart("A22", Chart{Type: "bar3D", Categories: "A2:A4", Values: "B2:B4"}))
	must(t, s.AddImage("F20", img))
	objects, err := s.Objects()
	must(t, err)
	if len(objects) != 3 || objects[0].Width != 600 || objects[0].Height != 360 || objects[0].Name != "" || objects[2].Width != 4 || objects[2].Height != 3 {
		t.Fatalf("unexpected pending objects: %+v", objects)
	}
	for _, err := range []error{
		s.SetChartAxis(0, "q", ChartAxis{}),
		s.SetChartAxis(2, "x", ChartAxis{}),
		s.SetChartAxis(0, "z", ChartAxis{}),
		s.SetChartSeriesColor(0, 9, "FF0000"),
		s.SetChartSeriesColor(0, 0, "theme:4"),
		s.SetChartSeriesMarker(0, 0, "circle", 5),
		s.SetChartSeriesSmooth(0, 0, true),
		s.SetChartSeriesMarker(0, 1, "bad", 5),
		s.SetChartSeriesMarker(0, 1, "circle", 1),
		s.SetObjectAnchor(9, "A1"),
		s.SetObjectAnchor(0, "bad"),
		s.SetObjectSize(0, 0, 10),
		s.SetObjectName(1, " "),
	} {
		if err == nil {
			t.Fatal("invalid chart or object edit accepted")
		}
	}
	min, max := 0.0, 50.0
	for _, err := range []error{
		s.SetChartAxis(0, "x", ChartAxis{Min: &min, Max: &min}),
		s.SetChartAxis(0, "y", ChartAxis{Min: &max, Max: &min}),
		s.SetChartAxis(0, "y", ChartAxis{LogBase: 0.5}),
		s.SetChartAxis(0, "x", ChartAxis{MajorUnit: 2}),
	} {
		if err == nil {
			t.Fatal("invalid axis settings accepted")
		}
	}
	must(t, s.SetChartTitle(0, "Revenue"))
	must(t, s.SetChartAxis(0, "x", ChartAxis{Title: "Month", NumberFormat: "mmm", Gridlines: true, Hidden: true}))
	must(t, s.SetChartAxis(0, "y", ChartAxis{Title: "Amount", Min: &min, Max: &max, MajorUnit: 10, MinorUnit: 2.5, NumberFormat: "#,##0", Gridlines: true}))
	must(t, s.SetChartAxis(1, "z", ChartAxis{Title: "Depth", Gridlines: true}))
	must(t, s.SetChartAxis(1, "y", ChartAxis{LogBase: 10}))
	must(t, s.SetChartSeriesName(0, 0, "Income"))
	must(t, s.SetChartSeriesColor(0, 0, "ff0000"))
	must(t, s.SetChartSeriesLabels(0, 0, true))
	must(t, s.SetChartSeriesName(0, 1, "Spend"))
	must(t, s.SetChartSeriesColor(0, 1, "00aa00"))
	must(t, s.SetChartSeriesLabels(0, 1, false))
	must(t, s.SetChartSeriesMarker(0, 1, "circle", 7))
	must(t, s.SetChartSeriesSmooth(0, 1, true))
	must(t, s.SetObjectAnchor(0, "F4"))
	must(t, s.SetObjectSize(0, 640, 320))
	must(t, s.SetObjectName(0, "Revenue Chart"))
	must(t, s.SetObjectAnchor(2, "H2"))
	must(t, s.SetObjectSize(2, 40, 30))
	must(t, s.SetObjectName(2, "Logo"))
	file := filepath.Join(t.TempDir(), "charts.xlsx")
	must(t, b.Save(file))

	loaded, err := LoadWorkbook(file)
	must(t, err)
	sh := loaded.Sheets()[0]
	objects, err = sh.Objects()
	must(t, err)
	if len(objects) != 3 || objects[0].Kind != "chart" || objects[0].Anchor != "F4" || objects[0].Name != "Revenue Chart" || objects[0].Width != 640 || objects[0].Height != 320 {
		t.Fatalf("chart object metadata lost: %+v", objects)
	}
	if objects[2].Kind != "image" || objects[2].Anchor != "H2" || objects[2].Name != "Logo" || objects[2].Width != 40 || objects[2].Height != 30 {
		t.Fatalf("image object metadata lost: %+v", objects)
	}
	// Edit loaded chart parts and a stored drawing object.
	must(t, sh.SetChartTitle(1, "Depth"))
	must(t, sh.SetChartSeriesName(0, 0, "Loaded"))
	must(t, sh.SetChartAxis(0, "y", ChartAxis{Min: &min, Max: &max, MajorUnit: 5, NumberFormat: "0.0", Gridlines: true}))
	must(t, sh.SetObjectName(2, "Logo2"))
	second := filepath.Join(t.TempDir(), "edited.xlsx")
	must(t, loaded.Save(second))

	// Chart sheets use absolute anchors, so cell-anchor moves are rejected.
	chartSheet, err := loaded.AddChartSheet("Graph", "Data", Chart{Type: "column", Categories: "A2:A4", Values: "B2:B4"})
	must(t, err)
	if err := chartSheet.SetObjectAnchor(0, "A1"); err == nil {
		t.Fatal("absolute anchor accepted")
	}
	must(t, chartSheet.SetObjectSize(0, 500, 300))

	checkPython(t, second, `c=s._charts[0]
assert c.title.tx.rich.p[0].r[0].t=="Revenue"
assert c.x_axis.title.tx.rich.p[0].r[0].t=="Month"
assert c.x_axis.delete and c.x_axis.majorGridlines is not None
assert c.x_axis.numFmt.formatCode=="mmm"
assert c.y_axis.scaling.min==0 and c.y_axis.scaling.max==50
assert c.y_axis.majorUnit==5 and c.y_axis.minorUnit is None and c.y_axis.majorGridlines is not None
assert c.y_axis.numFmt.formatCode=="0.0" and c.y_axis.title is None
bar=c.series[0]
assert bar.tx.v=="Loaded" and bar.graphicalProperties.solidFill.srgbClr=="FF0000"
assert bar.dLbls.showVal is True
line=c._charts[1].series[0]
assert line.tx.v=="Spend" and line.graphicalProperties.line.solidFill.srgbClr=="00AA00"
assert line.dLbls.delete is True
assert line.marker.symbol=="circle" and line.marker.size==7
assert line.smooth is True
c3=s._charts[1]
assert c3.title.tx.rich.p[0].r[0].t=="Depth"
assert c3.z_axis.title.tx.rich.p[0].r[0].t=="Depth" and c3.z_axis.majorGridlines is not None
assert c3.y_axis.scaling.logBase==10
`)
}

func TestPrefixedChartEditing(t *testing.T) {
	const prefixed = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:numRef><c:f>'Data'!$A$2:$A$3</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>'Data'!$B$2:$B$3</c:f></c:numRef></c:val></c:ser><c:axId val="10"/><c:axId val="100"/></c:barChart><c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:crossAx val="100"/></c:catAx><c:valAx><c:axId val="100"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="l"/><c:crossAx val="10"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
	b, s, _ := chartBook(t)
	s.extras.drawings = append(s.extras.drawings, drawing{anchor: position{5, 6}, width: 600, height: 360, format: "chart", data: prefixed})
	must(t, s.SetChartTitle(0, "Prefixed"))
	must(t, s.SetChartAxis(0, "x", ChartAxis{Title: "Label", Gridlines: true}))
	must(t, s.SetChartSeriesName(0, 0, "Sales"))
	must(t, s.SetChartSeriesColor(0, 0, "112233"))
	file := filepath.Join(t.TempDir(), "prefixed.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	must(t, loaded.Sheets()[0].SetChartSeriesName(0, 0, "Renamed"))
	second := filepath.Join(t.TempDir(), "prefixed2.xlsx")
	must(t, loaded.Save(second))
	checkPython(t, second, `c=s._charts[0]
assert c.title.tx.rich.p[0].r[0].t=="Prefixed"
assert c.x_axis.title.tx.rich.p[0].r[0].t=="Label" and c.x_axis.majorGridlines is not None
assert c.series[0].tx.v=="Renamed" and c.series[0].graphicalProperties.solidFill.srgbClr=="112233"`)
}
