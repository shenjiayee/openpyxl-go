package openpyxl

import (
	"path/filepath"
	"strings"
	"testing"
)

func TestChartFamilies(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Data")
	must(t, err)
	for i := 1; i <= 3; i++ {
		must(t, s.Append(i, 10+i, 4+i, 6+i))
	}
	for i, kind := range strings.Fields("column3D bar3D line3D area3D pie3D surface surface3D stock bubble ofPie") {
		c := Chart{Type: kind, Categories: "A1:A3", Values: "B1:B3", Title: "A & B", LegendPosition: "b", Style: 15, ShowValues: true}
		if kind != "pie3D" && kind != "ofPie" {
			c.XAxisTitle = "Time"
			c.YAxisTitle = "Price"
		}
		switch kind {
		case "surface", "surface3D", "stock":
			c.Series = []ChartSeries{{Values: "C1:C3"}, {Values: "D1:D3"}}
			c.ShowValues = false
		case "bubble":
			c.BubbleSizes = []string{"C1:C3"}
		}
		must(t, s.AddChart(position{1 + i*20, 6}.String(), c))
	}
	for _, kind := range strings.Fields("stock surface bubble scatter3D") {
		if s.AddChart("A5", Chart{Type: kind, Categories: "A1:A3", Values: "B1:B3"}) == nil {
			t.Fatal(kind)
		}
	}
	file := filepath.Join(t.TempDir(), "families.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `charts=s._charts
assert [type(c).__name__ for c in charts]=="BarChart3D BarChart3D LineChart3D AreaChart3D PieChart3D SurfaceChart SurfaceChart3D StockChart BubbleChart ProjectedPieChart".split()
assert charts[1].barDir=="bar" and charts[0].legend.position=="b"
assert charts[0].x_axis.title.tx.rich.p[0].r[0].t=="Time"
assert charts[8].series[0].bubbleSize.numRef.f.endswith("$C$1:$C$3")
assert len(charts[7].series)==3 and charts[7].hiLowLines is not None
assert charts[0].dLbls.showVal and charts[6].z_axis is not None
`)
}
func TestReferencesAndAggregates(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Data")
	must(t, err)
	must(t, s.Append("Group", "Price"))
	for _, n := range []int{2, 4, 6} {
		must(t, s.Append("East", n))
		must(t, s.Append("West", n))
		must(t, s.Append("Other", n))
	}
	for i, op := range []string{"var", "varp", "stdDev", "stdDevp", "product", "countNums"} {
		must(t, s.AddPivotWithOptions(PivotTable{"P" + op, "A1:B10", position{1, 4 + i*3}.String()}, PivotOptions{Aggregate: op, Include: map[string][]string{"Group": {"East", "West"}}}))
	}
	must(t, s.DeletePivotTable("Pproduct"))
	must(t, s.AddDataValidation(DataValidation{Range: "A2:A3", Type: "custom", Formula1: "Data!B2>0"}))
	must(t, s.AddFormulaRule(FormulaRule{Range: "A2:A3", Formula: "Data!B2<0", FillColor: "FF0000"}))
	must(t, s.AddChart("D20", Chart{Type: "column3D", Categories: "A2:A10", Values: "B2:B10"}))
	must(t, s.SetChartTitle(0, "Initial"))
	must(t, b.RenameSheet("Data", "Input"))
	file := filepath.Join(t.TempDir(), "in.xlsx")
	must(t, b.Save(file))
	b, err = LoadWorkbook(file)
	must(t, err)
	s = b.Sheets()[0]
	must(t, b.RenameSheet("Input", "A's data"))
	must(t, s.SetChartTitle(0, "Latest & final"))
	out := filepath.Join(t.TempDir(), "out.xlsx")
	must(t, b.Save(out))
	checkPython(t, out, `assert s['E2'].value==4 and s['K2'].value==2 and s['Q2'].value==48 and s['T2'].value==3
assert len(s._pivots)==5 and all(p.cache.cacheSource.worksheetSource.sheet=="A's data" for p in s._pivots)
assert s.data_validations.dataValidation[0].formula1=="'A''s data'!B2>0"
assert s.conditional_formatting["A2:A3"][0].formula==["'A''s data'!B2<0"]
c,=s._charts
assert c.title.tx.rich.p[0].r[0].t=="Latest & final" and c.series[0].val.numRef.f.startswith("'A''s data'!")
`)
}

func TestSecondaryAxisAndData(t *testing.T) {
	b, s := pivotBook(t)
	c := Chart{Type: "column", Categories: "A2:A5", Values: "C2:C5", Series: []ChartSeries{{Type: "line", Values: "D2:D5"}}, SecondarySeries: []int{1}}
	must(t, s.AddChart("F1", c))
	must(t, s.SetChartAxis(0, "y2", ChartAxis{Title: "Costs"}))
	must(t, s.SetChartLayout(0, .1, .1, .75, .7))
	file := filepath.Join(t.TempDir(), "chart.xlsx")
	must(t, b.Save(file))
	b, err := LoadWorkbook(file)
	must(t, err)
	s = b.Sheets()[0]
	must(t, s.SetChartSeriesData(0, 1, "Sales", "B2:B4", "D2:D4", ""))
	if s.SetChartSeriesData(0, 1, "Sales", "A2:A4", "C2:C5", "") == nil {
		t.Fatal("length mismatch accepted")
	}
	out := filepath.Join(t.TempDir(), "out.xlsx")
	must(t, b.Save(out))
	checkPython(t, out, `c=s._charts[0]
assert c.layout.manualLayout.w==0.75
a,b=c._charts
assert a.y_axis.axId!=b.y_axis.axId and b.y_axis.crosses=="max"
assert b.y_axis.title.tx.rich.p[0].r[0].t=="Costs"
assert b.series[0].val.numRef.f.endswith("$D$2:$D$4")`)
}
