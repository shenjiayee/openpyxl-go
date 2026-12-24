package openpyxl

import (
	"context"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestOfficeExtensionRoundTrip(t *testing.T) {
	b, s := pivotBook(t)
	_, err := b.AddExternalLink("old.xlsx", "Prices")
	must(t, err)
	must(t, b.SetExternalLink(1, "temp.xlsx"))
	must(t, s.SetCell("H1", Formula("='[1]Prices'!A1")))
	must(t, s.SetSparkline(Sparkline{"F1", "'Sales'!C2:C5", "column", "FFAABB"}))
	must(t, s.SetSparkline(Sparkline{"F2", "'Sales'!D2:D5", "line", ""}))
	root, err := s.AddThreadComment("A1", "Ann", "Hello & welcome", "")
	must(t, err)
	reply, err := s.AddThreadComment("A1", "Bob", "Reply", root)
	must(t, err)
	if _, err = s.AddThreadComment("B1", "Ann", "wrong cell", root); err == nil {
		t.Fatal("invalid parent")
	}
	var file string
	reload := func() {
		t.Helper()
		file = filepath.Join(t.TempDir(), "book.xlsx")
		must(t, b.Save(file))
		b, err = LoadWorkbook(file)
		must(t, err)
		s = b.Sheets()[0]
	}
	reload()
	must(t, b.SetExternalLink(1, "new.xlsx"))
	must(t, s.EditThreadComment(reply, " Revised <reply> "))
	must(t, s.DeleteSparkline("F2"))
	must(t, s.SetSparkline(Sparkline{"F1", "'Sales'!D2:D5", "stacked", "112233"}))
	reload()
	comments, err := s.ThreadComments()
	must(t, err)
	if len(comments) != 2 || comments[1].Author != "Bob" || comments[1].Text != " Revised <reply> " || comments[1].ParentID != root {
		t.Fatal(comments)
	}
	sparks, err := s.Sparklines()
	must(t, err)
	if len(sparks) != 1 || sparks[0].Type != "stacked" || sparks[0].Color != "FF112233" {
		t.Fatal(sparks)
	}
	links, err := b.ExternalLinks()
	must(t, err)
	if len(links) != 1 || links[0] != "new.xlsx" {
		t.Fatal(links)
	}
	t.Run("xml", func(t *testing.T) {
		checkPython(t, file, `import zipfile,xml.etree.ElementTree as ET
assert s["H1"].value=="='[1]Prices'!A1"
with zipfile.ZipFile(sys.argv[1]) as z:
 for f in z.namelist():
  if f.endswith((".xml",".rels")): ET.fromstring(z.read(f))
 assert len(ET.fromstring(z.read("xl/persons/person1.xml")))==2`)
	})
	must(t, s.DeleteThreadComment(root))
	must(t, s.DeleteSparkline("F1"))
	reload()
	for k := range b.source {
		if strings.HasPrefix(k, "xl/threadedComments/") {
			t.Fatal(k)
		}
	}
	if v, err := s.Sparklines(); err != nil || len(v) > 0 {
		t.Fatal(v, err)
	}
}

func TestLinkedEdits(t *testing.T) {
	b, s := pivotBook(t)
	_, err := b.AddExternalLink("book.xlsx", "Sales")
	must(t, err)
	must(t, s.SetCell("H1", Formula("='[1]Sales'!A2+[1]Sales!A2+Sales!A2")))
	must(t, b.ShiftExternalReferences(1, "Sales", "row", 2, 3))
	must(t, s.SetSparkline(Sparkline{Cell: "F2", Formula: "'Sales'!C2:C5"}))
	_, err = s.AddThreadComment("A2", "A", "note", "")
	must(t, err)
	must(t, s.InsertRows(2, 1))
	c, err := s.Cell("H1")
	must(t, err)
	must(t, b.ShiftExternalReferences(1, "Sales", "row", 5, -1))
	after, err := s.Cell("H1")
	must(t, err)
	if after.Value != "=#REF!+#REF!+Sales!A3" {
		t.Fatal(after)
	}
	if c.Value != "='[1]Sales'!A5+[1]Sales!A5+Sales!A3" {
		t.Fatal(c)
	}
	lines, err := s.Sparklines()
	must(t, err)
	notes, err := s.ThreadComments()
	must(t, err)
	if len(lines) != 1 || lines[0].Cell != "F3" || lines[0].Formula != "'Sales'!C3:C6" || len(notes) != 1 || notes[0].Cell != "A3" {
		t.Fatal(lines, notes)
	}
}

func TestModelPayloadAndSlicerStyle(t *testing.T) {
	b, s := pivotBook(t)
	must(t, b.AddSlicerStyle("RegionStyle", "FF0000", "00FF00", "112233"))
	must(t, s.AddPivotWithOptions(PivotTable{"Regions", "A1:D5", "F1"}, PivotOptions{Rows: []string{"Region"}, Measures: []PivotMeasure{{Field: "Sales"}}}))
	must(t, s.AddSlicer(Slicer{Field: "Region", Pivot: "Regions", Style: "RegionStyle"}))
	must(t, b.SetDataModel([]byte("opaque fixture")))
	for _, data := range []string{"opaque fixture", "replacement"} {
		file := filepath.Join(t.TempDir(), "model.xlsx")
		must(t, b.Save(file))
		var err error
		b, err = LoadWorkbook(file)
		must(t, err)
		got, err := b.DataModel()
		must(t, err)
		if !b.HasDataModel() || string(got) != data || !strings.Contains(b.source[b.stylePath], "slicerStyle") || b.AddSlicerStyle("RegionStyle", "FFFF00", "001122", "") == nil {
			t.Fatal(data)
		}
		must(t, b.SetDataModel([]byte("replacement")))
	}
}

func TestModelPlanValidation(t *testing.T) {
	for _, plan := range []ModelPlan{{}, {Tables: []string{""}}, {Measures: []ModelMeasure{{Table: "T", Name: "Total", Formula: "="}}}, {Relationships: []ModelRelationship{{}}}} {
		if plan.validate() == nil {
			t.Fatal(plan)
		}
	}
	b, _ := pivotBook(t)
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	path := filepath.Join(t.TempDir(), "model.xlsx")
	plan := ModelPlan{Tables: []string{"SalesTable"}, Measures: []ModelMeasure{{"SalesTable", "Total", "=SUM(SalesTable[Sales])"}}}
	if err := b.SaveWithExcelModel(ctx, path, plan); !errors.Is(err, context.Canceled) {
		t.Fatal(err)
	}
	if os.Getenv("OPENPYXL_EXCEL_MODEL") == "1" {
		must(t, b.Sheets()[0].AddTable(Table{Name: "SalesTable", Range: "A1:D5"}))
		must(t, b.SaveWithExcelModel(context.Background(), path, plan))
		saved, err := LoadWorkbook(path)
		must(t, err)
		if !saved.HasDataModel() {
			t.Fatal("missing model")
		}
	}
}

func TestStructuredColumnRename(t *testing.T) {
	b, s := pivotBook(t)
	must(t, s.AddTable(Table{Name: "Data", Range: "A1:D5"}))
	must(t, s.SetCell("F1", Formula(`=SUM(Data[[#Data],[Sales]])&"Data[Sales]"`)))
	file := filepath.Join(t.TempDir(), "table.xlsx")
	must(t, b.Save(file))
	b, err := LoadWorkbook(file)
	must(t, err)
	s = b.Sheets()[0]
	must(t, s.RenameTableColumn("Data", "Sales", "Net]A1"))
	v, err := s.Cell("F1")
	must(t, err)
	if v.Value != `=SUM(Data[[#Data],[Net']A1]])&"Data[Sales]"` {
		t.Fatal(v)
	}
	translated, err := TranslateFormula(`=Data[Net']A1]+A1`, "A1", "B2")
	must(t, err)
	if translated != `=Data[Net']A1]+B2` {
		t.Fatal(translated)
	}
	out := filepath.Join(t.TempDir(), "renamed.xlsx")
	must(t, b.Save(out))
	checkPython(t, out, `assert s.tables["Data"].column_names[2]=="Net]A1" and s["C1"].value=="Net]A1"`)
}

func TestSheetSpans(t *testing.T) {
	if got := rewriteRefs("=SUM(Tab!A1:Tab!B2)", "Tab", "New"); got != "=SUM('New'!A1:'New'!B2)" {
		t.Fatal(got)
	}
	if got, err := TranslateFormula("=Tab!A1:Tab!B2", "A1", "B2"); err != nil || got != "=Tab!B2:Tab!C3" {
		t.Fatal(got, err)
	}
	expr := `=SUM(Q1:Q4!A2:B3,'Jan sales:Mar sales'!$B2,'Jan sales':'Mar sales'!C$4)+A2+"Q1:Q4!A2"`
	got, err := TranslateFormula(expr, "B2", "C3")
	must(t, err)
	if got != `=SUM(Q1:Q4!B3:C4,'Jan sales:Mar sales'!$B3,'Jan sales':'Mar sales'!D$4)+B3+"Q1:Q4!A2"` {
		t.Fatal(got)
	}
	got, err = rewriteFormulaRefs(expr, "Q1", rowShiftMapping("Q1", true, 2, 1))
	must(t, err)
	if got != strings.Replace(expr, "+A2+", "+A3+", 1) {
		t.Fatal(got)
	}
	if got := rewriteRefs(expr, "Q1", "Jan's"); got != strings.Replace(expr, "Q1:Q4!", "'Jan''s:Q4'!", 1) {
		t.Fatal(got)
	}
}
func TestExternalPivotSnapshot(t *testing.T) {
	_, src := pivotBook(t)
	b := NewWorkbook()
	s, err := b.AddSheet("Report")
	must(t, err)
	opts := PivotOptions{Rows: []string{"Region"}, Measures: []PivotMeasure{{Field: "Sales"}}}
	v := PivotTable{"Totals", "A1:D5", "A1"}
	bad := opts
	bad.Rows = []string{"Missing"}
	if s.AddPivotFromWorkbook(v, bad, src, "Raw") == nil || len(b.Sheets()) != 1 {
		t.Fatal("failed import changed workbook")
	}
	must(t, s.AddPivotFromWorkbook(v, opts, src, "Raw"))
	must(t, src.SetCell("C2", 999))
	must(t, b.RenameSheet("Raw", "Local data"))
	raw := b.Sheets()[1]
	must(t, raw.InsertRows(3, 1))
	for ref, x := range map[string]any{"A3": "East", "B3": "Q3", "C3": 5, "D3": 1} {
		must(t, raw.SetCell(ref, x))
	}
	file := filepath.Join(t.TempDir(), "snapshot.xlsx")
	must(t, b.Save(file))
	b, err = LoadWorkbook(file)
	must(t, err)
	s = b.Sheets()[0]
	if b.Sheets()[1].Visibility() != "hidden" {
		t.Fatal("snapshot visible")
	}
	layout, err := s.PivotLayout("Totals")
	must(t, err)
	if layout.SourceSheet != "Local data" {
		t.Fatal(layout)
	}
	must(t, s.SetPivotLayout("Totals", layout))
	out := filepath.Join(t.TempDir(), "again.xlsx")
	must(t, b.Save(out))
	checkPython(t, out, `p=s._pivots[0]
assert s["B2"].value==35 and p.cache.cacheSource.worksheetSource.sheet=="Local data"
assert p.cache.cacheSource.worksheetSource.ref=="A1:D6"`)
}

func TestPivotRowsAndRenamedCache(t *testing.T) {
	b, s := pivotBook(t)
	report, err := b.AddSheet("Summary")
	must(t, err)
	opts := PivotOptions{SourceSheet: s.Name(), Rows: []string{"Region", "Quarter"}, RowSubtotals: true, Measures: []PivotMeasure{{Field: "Sales"}}}
	must(t, report.AddPivotWithOptions(PivotTable{"SalesPivot", "A1:D5", "A1"}, opts))
	file := filepath.Join(t.TempDir(), "source.xlsx")
	must(t, b.Save(file))
	b, err = LoadWorkbook(file)
	must(t, err)
	must(t, b.RenameSheet("Sales", "Raw"))
	must(t, b.Sheets()[0].InsertRows(1, 1))
	report = b.Sheets()[1]
	layout, err := report.PivotLayout("SalesPivot")
	must(t, err)
	if !layout.RowSubtotals || layout.SourceSheet != "Raw" {
		t.Fatal(layout)
	}
	pivots, err := report.PivotTables()
	must(t, err)
	if pivots[0].Source != "A2:D6" {
		t.Fatal(pivots)
	}
	must(t, report.SetPivotLayout("SalesPivot", layout))
	dest := filepath.Join(t.TempDir(), "changed.xlsx")
	must(t, b.Save(dest))
	checkPython(t, dest, `r=b["Summary"]
assert r["A4"].value=="East Total" and r["C4"].value==30 and r["C7"].value==70
assert r["C8"].value==100 and r._pivots[0].pivotFields[0].defaultSubtotal`)
}

func TestComplexPackageRoundTrip(t *testing.T) {
	b, s := pivotBook(t)
	report, err := b.AddSheet("Dashboard")
	must(t, err)
	must(t, s.AddTable(Table{Name: "Facts", Range: "A1:D5"}))
	must(t, s.AddChart("F2", Chart{Type: "column", Categories: "A2:A5", Values: "C2:C5", Series: []ChartSeries{{Type: "line", Values: "D2:D5"}}, SecondarySeries: []int{1}}))
	must(t, report.AddPivotWithOptions(PivotTable{"Summary", "A1:D5", "A1"}, PivotOptions{SourceSheet: "Sales", Rows: []string{"Region"}, Columns: []string{"Quarter"}, Measures: []PivotMeasure{{Field: "Sales"}, {Field: "Cost"}}}))
	must(t, report.AddSlicer(Slicer{Name: "Filter", Pivot: "Summary", Field: "Region"}))
	must(t, report.SetSparkline(Sparkline{Cell: "J1", Formula: "Sales!D2:D5"}))
	_, err = report.AddThreadComment("J2", "Test", "Note", "")
	must(t, err)
	_, err = b.AddExternalLink("other.xlsx", "Data")
	must(t, err)
	file := filepath.Join(t.TempDir(), "base.xlsx")
	must(t, b.Save(file))
	original, err := LoadWorkbook(file)
	must(t, err)
	current := original
	for i := 1; i <= 2; i++ {
		must(t, current.Sheets()[1].SetCell("J5", i))
		out := filepath.Join(t.TempDir(), "next.xlsx")
		must(t, current.Save(out))
		current, err = LoadWorkbook(out)
		must(t, err)
		for path, raw := range original.source {
			if path == original.bookPath || path == original.Sheets()[1].file || path == manifest {
				continue
			}
			if body, ok := current.source[path]; !ok || body != raw {
				t.Errorf("unexpected change in %s", path)
			}
		}
		for _, sheet := range current.Sheets() {
			if _, err := sheet.Objects(); err != nil {
				t.Fatal(err)
			}
		}
		lines, err := current.Sheets()[1].Sparklines()
		must(t, err)
		controls, err := current.Sheets()[1].Slicers()
		must(t, err)
		if len(lines) != 1 || len(controls) != 1 {
			t.Fatal(lines, controls)
		}
		file = out
	}
	checkPython(t, file, `assert b["Dashboard"]["J5"].value==2 and len(b["Dashboard"]._pivots)==1
assert len(s._charts)==1 and "Facts" in s.tables and len(b._external_links)==1`)
}
