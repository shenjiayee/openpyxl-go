package openpyxl

import (
	"path/filepath"
	"strings"
	"testing"
)

func TestStylesRichAndFormula(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Styles")
	must(t, b.AddNamedStyle("Accent", Style{FontColor: "theme:4", Bold: true, FillColor: "FFCC00", GradientEnd: "33AAFF", GradientAngle: 60, DiagonalUp: true, Diagonal: Border{"thin", "AAAAAA"}}))
	must(t, s.SetCell("A1", "Heading"))
	must(t, s.SetNamedStyle("A1", "Accent"))
	must(t, s.SetRichText("A2", TextRun{Text: "Data ", Bold: true, Font: "Arial", Color: "123456"}, TextRun{Text: "文字", Italic: true}))
	must(t, s.SetCell("B2", DataTableFormula{Range: "B2:B4", Input1: "D1"}))
	file := filepath.Join(t.TempDir(), "styles.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	sh := out.Sheets()[0]
	style, err := sh.Style("A1")
	must(t, err)
	if style.Name != "Accent" || style.FontColor != "theme:4" || style.GradientAngle != 60 || style.Diagonal.Style != "thin" {
		t.Fatal(style)
	}
	text, err := sh.RichText("A2")
	must(t, err)
	if len(text) != 2 || !text[0].Bold || !text[1].Italic {
		t.Fatal(text)
	}
	c, err := sh.Cell("B2")
	must(t, err)
	if c.Value.(DataTableFormula).Input1 != "D1" {
		t.Fatal(c)
	}
	must(t, out.AddNamedStyle("Other", Style{Italic: true}))
	must(t, sh.SetNamedStyle("C1", "Other"))
	dst := filepath.Join(t.TempDir(), "modified.xlsx")
	must(t, out.Save(dst))
	checkPython(t, dst, `assert s['A1'].style=='Accent' and s['C1'].style=='Other'
assert s['A1'].font.color.theme==4 and s['A1'].border.diagonalUp
assert s['A1'].fill.degree==60 and len(s['A1'].fill.stop)==2
assert s['B2'].value.r1=='D1'
b=openpyxl.load_workbook(sys.argv[1],rich_text=True)
v=b.active['A2'].value
assert str(v)=='Data 文字' and v[0].font.b and v[1].font.i`)
}

func TestSeriesAndFilters(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Data")
	for _, row := range [][]any{{"Region", "Month", "Value", "Budget"}, {"East", "Jan", 10, 13}, {"East", "Jan", 20, 22}, {"West", "Jan", 90, 92}, {"East", "Feb", 60, 50}} {
		must(t, s.Append(row...))
	}
	must(t, s.AddPivotWithOptions(PivotTable{"Results", "A1:C5", "F1"}, PivotOptions{Aggregate: "average", Filters: map[string]string{"Region": "East"}}))
	must(t, s.AddChart("A9", Chart{Type: "column", Categories: "A2:A5", Series: []ChartSeries{{Name: "Value", Values: "C2:C5"}, {Name: "Budget", Values: "D2:D5", Type: "line"}}}))
	for i, kind := range []string{"scatter", "area", "radar", "doughnut"} {
		must(t, s.AddChart(position{30 + i*20, 1}.String(), Chart{Type: kind, Categories: "C2:C5", Values: "D2:D5"}))
	}
	must(t, s.AddDataBar("C2:C5", "114499"))
	must(t, s.AddIconSet("D2:D5", "3Arrows"))
	must(t, s.AddRankRule("C2:C5", "22FF33", 2, false))
	must(t, s.AddDuplicateRule("A2:A5", "999999"))
	file := filepath.Join(t.TempDir(), "report.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `assert len(s._charts)==5 and len(s._charts[0]._charts)==2
assert s._charts[0]._charts[1].series[0].tx.v=="Budget"
p=s._pivots[0]
assert len(p.rowFields)==2 and p.dataFields[0].subtotal=="average"
assert p.pivotFields[0].items[1].h
assert s['H2'].value==15 and s['H3'].value==60 and s['H4'].value==30
assert sorted(rule.type for cf in s.conditional_formatting for rule in cf.rules)==['dataBar','duplicateValues','iconSet','top10']`)
}

func TestTokens(t *testing.T) {
	expr := `=IF('Q 1'!A1>=1E-2,"a""b",FALSE)`
	tokens, err := TokenizeFormula(expr)
	must(t, err)
	var text strings.Builder
	for _, v := range tokens {
		text.WriteString(v.Text)
	}
	if text.String() != expr || tokens[1].Kind != "function" {
		t.Fatal(tokens)
	}
	moved, err := TranslateFormula(expr, "B1", "C3")
	must(t, err)
	if moved != `=IF('Q 1'!B3>=1E-2,"a""b",FALSE)` {
		t.Fatal(moved)
	}
	if _, err := TokenizeFormula(`="abc`); err == nil {
		t.Fatal("unterminated string")
	}
}

func TestChartSheet(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Sales")
	must(t, s.Append("West", 1))
	must(t, s.Append("East", 2))
	cs, err := b.AddChartSheet("Report", "Sales", Chart{Type: "column", Categories: "A1:A2", Values: "B1:B2"})
	must(t, err)
	if !cs.IsChartSheet() || cs.SetCell("A1", 42) == nil {
		t.Fatal("unexpected chart tab")
	}
	must(t, b.SetActiveSheet("Report"))
	file := filepath.Join(t.TempDir(), "chart.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	if !out.ActiveSheet().IsChartSheet() {
		t.Fatal(out.SheetNames())
	}
	objects, err := out.ActiveSheet().Objects()
	must(t, err)
	if len(objects) != 1 || objects[0].Anchor != "" || objects[0].Kind != "chart" {
		t.Fatal(objects)
	}
	must(t, out.RenameSheet("Sales", "Data"))
	dst := filepath.Join(t.TempDir(), "rename.xlsx")
	must(t, out.Save(dst))
	checkPython(t, dst, `assert b.active.title=="Report" and len(b.chartsheets)==1
assert b.active._charts[0].series[0].val.numRef.f=="'Data'!$B$1:$B$2"`)
	must(t, out.DeleteSheet("Report"))
	final := filepath.Join(t.TempDir(), "deleted.xlsx")
	must(t, out.Save(final))
	checkPython(t, final, `assert b.sheetnames==["Data"] and not b.chartsheets`)
}

func TestChangeEpochAndThemeRules(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Data")
	must(t, s.SetCell("A1", epoch(false).AddDate(126, 0, 0)))
	must(t, s.AddColorScale(ColorScale{"A1:A4", "theme:4", "theme:5"}))
	must(t, s.AddDataBar("B1:B4", "theme:7"))
	must(t, s.AddDuplicateRule("C1:C4", "theme:9"))
	file := filepath.Join(t.TempDir(), "epoch.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	out.SetDate1904(true)
	if !out.Date1904() {
		t.Fatal("epoch not changed")
	}
	dst := filepath.Join(t.TempDir(), "mac.xlsx")
	must(t, out.Save(dst))
	checkPython(t, dst, `assert b.epoch.year==1904 and s["A1"].value.year==2025
assert s.conditional_formatting["A1:A4"][0].colorScale.color[0].theme==4
assert s.conditional_formatting["B1:B4"][0].dataBar.color.theme==7
assert s.conditional_formatting["C1:C4"][0].dxf.fill.fgColor.theme==9`)
}
