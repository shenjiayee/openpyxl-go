package openpyxl

import (
	"path/filepath"
	"reflect"
	"testing"
)

func TestSlicersAndDataModel(t *testing.T) {
	b, s := pivotBook(t)
	must(t, s.AddPivotWithOptions(PivotTable{"RegionSales", "A1:D5", "F1"}, PivotOptions{
		Rows:     []string{"Region"},
		Columns:  []string{"Quarter"},
		Measures: []PivotMeasure{{Field: "Sales"}},
	}))
	view, err := b.AddSheet("View")
	must(t, err)
	if err := s.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Region", ColumnCount: 2}); err != nil {
		t.Fatal(err)
	}
	must(t, view.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Quarter", Name: "QuarterFilter"}))
	slicers, err := s.Slicers()
	must(t, err)
	if !reflect.DeepEqual(slicers, []Slicer{{Name: "Slicer_Region", Pivot: "RegionSales", Field: "Region", Caption: "Region", ColumnCount: 2}}) {
		t.Fatal(slicers)
	}
	for _, err := range []error{
		s.AddSlicer(Slicer{Pivot: "Missing", Field: "Region"}),
		s.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Missing"}),
		s.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Sales"}),
		s.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Region", Name: "Slicer_Region"}),
		s.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Region", Name: "QuarterFilter"}),
		s.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Region", Name: "New", ColumnCount: -1}),
	} {
		if err == nil {
			t.Fatal("invalid slicer accepted")
		}
	}
	file := filepath.Join(t.TempDir(), "slicers.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `import zipfile
z=zipfile.ZipFile(sys.argv[1])
names=z.namelist()
assert "xl/slicers/slicer1.xml" in names and "xl/slicers/slicer2.xml" in names
assert "xl/slicerCaches/slicerCache1.xml" in names and "xl/slicerCaches/slicerCache2.xml" in names
slicer=z.read("xl/slicers/slicer1.xml").decode()
assert 'name="Slicer_Region"' in slicer and 'cache="Slicer_Region"' in slicer and 'caption="Region"' in slicer and 'columnCount="2"' in slicer
slicer2=z.read("xl/slicers/slicer2.xml").decode()
assert 'name="QuarterFilter"' in slicer2 and 'caption="Quarter"' in slicer2
cache=z.read("xl/slicerCaches/slicerCache1.xml").decode()
assert 'sourceName="Region"' in cache and 'name="RegionSales"' in cache and '<i x="0"/>' in cache and '<i x="1"/>' in cache
sheet=z.read("xl/worksheets/sheet1.xml").decode()
assert "A8765BA9-456A-4DAB-B4F3-ACF838C121DE" in sheet and "slicerList" in sheet
view_sheet=z.read("xl/worksheets/sheet2.xml").decode()
assert "slicerList" in view_sheet
wb=z.read("xl/workbook.xml").decode()
assert "BBE1A952-AA13-448e-AADC-164F8A28A991" in wb and "slicerCaches" in wb
ct=z.read("[Content_Types].xml").decode()
assert "application/vnd.ms-excel.slicer+xml" in ct and "application/vnd.ms-excel.slicerCache+xml" in ct
assert "http://schemas.microsoft.com/office/2007/relationships/slicer" in z.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
assert "http://schemas.microsoft.com/office/2007/relationships/slicerCache" in z.read("xl/_rels/workbook.xml.rels").decode()
assert b["View"]["A1"].value is None`)

	loaded, err := LoadWorkbook(file)
	must(t, err)
	dataSheet, err := loaded.Sheet("Sales")
	must(t, err)
	slicers, err = dataSheet.Slicers()
	must(t, err)
	if !reflect.DeepEqual(slicers, []Slicer{{Name: "Slicer_Region", Pivot: "RegionSales", Field: "Region", Caption: "Region", ColumnCount: 2}}) {
		t.Fatal(slicers)
	}
	viewSheet, err := loaded.Sheet("View")
	must(t, err)
	slicers, err = viewSheet.Slicers()
	must(t, err)
	if !reflect.DeepEqual(slicers, []Slicer{{Name: "QuarterFilter", Pivot: "RegionSales", Field: "Quarter", Caption: "Quarter", ColumnCount: 1}}) {
		t.Fatal(slicers)
	}
	// Adding a slicer against a loaded pivot cache reads its shared items.
	must(t, dataSheet.AddSlicer(Slicer{Pivot: "RegionSales", Field: "Quarter", Name: "QuarterOnData"}))
	file2 := filepath.Join(t.TempDir(), "more_slicers.xlsx")
	must(t, loaded.Save(file2))
	loaded, err = LoadWorkbook(file2)
	must(t, err)
	dataSheet, _ = loaded.Sheet("Sales")
	slicers, err = dataSheet.Slicers()
	must(t, err)
	if len(slicers) != 2 || slicers[1].Name != "QuarterOnData" || slicers[1].Field != "Quarter" {
		t.Fatal(slicers)
	}
	// Deleting one loaded slicer removes only its exclusive slicer and cache parts.
	if err := dataSheet.DeleteSlicer("Slicer_Region"); err != nil {
		t.Fatal(err)
	}
	if err := dataSheet.DeleteSlicer("Slicer_Region"); err == nil {
		t.Fatal("deleted slicer twice")
	}
	file3 := filepath.Join(t.TempDir(), "trimmed.xlsx")
	must(t, loaded.Save(file3))
	checkPython(t, file3, `import zipfile
z=zipfile.ZipFile(sys.argv[1])
slicers=[n for n in z.namelist() if n.startswith("xl/slicers/")]
caches=[n for n in z.namelist() if n.startswith("xl/slicerCaches/")]
assert len(slicers)==2 and len(caches)==2, (slicers,caches)`)
	final, err := LoadWorkbook(file3)
	must(t, err)
	dataSheet, _ = final.Sheet("Sales")
	slicers, err = dataSheet.Slicers()
	must(t, err)
	if len(slicers) != 1 || slicers[0].Name != "QuarterOnData" {
		t.Fatal(slicers)
	}
	viewSheet, _ = final.Sheet("View")
	slicers, err = viewSheet.Slicers()
	must(t, err)
	if len(slicers) != 1 || slicers[0].Name != "QuarterFilter" {
		t.Fatal(slicers)
	}
	// Deleting a pending slicer before saving.
	_, s4 := pivotBook(t)
	must(t, s4.AddPivotTable(PivotTable{"P", "A1:D5", "F1"}))
	must(t, s4.AddSlicer(Slicer{Pivot: "P", Field: "Region", Name: "Pending"}))
	if s4.AddSlicer(Slicer{Pivot: "P", Field: "Cost", Name: "Numeric"}) == nil {
		t.Fatal("numeric field slicer accepted")
	}
	must(t, s4.DeleteSlicer("pending"))
	slicers, err = s4.Slicers()
	must(t, err)
	if len(slicers) != 0 {
		t.Fatal(slicers)
	}

	// Data model parts are detected and preserved verbatim.
	plain, err := LoadWorkbook(file3)
	must(t, err)
	if plain.HasDataModel() {
		t.Fatal("unexpected data model")
	}
	plain.source["xl/model/item.data"] = "opaque model bytes"
	must(t, plain.source.override("xl/model/item.data", "application/vnd.ms-excel.model.data"))
	must(t, plain.Sheets()[0].SetCell("Z1", "edited"))
	modelFile := filepath.Join(t.TempDir(), "model.xlsx")
	must(t, plain.Save(modelFile))
	model, err := LoadWorkbook(modelFile)
	must(t, err)
	if !model.HasDataModel() || model.source["xl/model/item.data"] != "opaque model bytes" {
		t.Fatal("data model part lost")
	}
	modelFile2 := filepath.Join(t.TempDir(), "model2.xlsx")
	must(t, model.Save(modelFile2))
	model2, err := LoadWorkbook(modelFile2)
	must(t, err)
	if !model2.HasDataModel() || model2.source["xl/model/item.data"] != "opaque model bytes" {
		t.Fatal("data model part lost on second save")
	}
}

func TestSlicerSelection(t *testing.T) {
	b, s := pivotBook(t)
	must(t, s.Append("North", "Q2", 90, 10))
	must(t, s.AddPivotWithOptions(PivotTable{"Results", "A1:D6", "F1"}, PivotOptions{Rows: []string{"Region"}, Columns: []string{"Quarter"}, Measures: []PivotMeasure{{Field: "Sales"}}, Include: map[string][]string{"Region": {"East", "North"}}}))
	must(t, s.AddSlicer(Slicer{Pivot: "Results", Field: "Region", Style: "SlicerStyleLight2"}))
	check := func(sheet *Worksheet) {
		t.Helper()
		got, err := sheet.Slicers()
		must(t, err)
		if len(got) != 1 || got[0].Style != "SlicerStyleLight2" || !reflect.DeepEqual(got[0].Selected, []string{"East", "North"}) {
			t.Fatal(got)
		}
	}
	check(s)
	file := filepath.Join(t.TempDir(), "selection.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	check(loaded.Sheets()[0])
	checkPython(t, file, `import zipfile,xml.etree.ElementTree as ET
with zipfile.ZipFile(sys.argv[1]) as z:
 root=ET.fromstring(z.read("xl/slicerCaches/slicerCache1.xml"))
 assert [i.get("s") for i in root.findall(".//{*}i")]==["true","false","true"]
assert "West" not in [c.value for c in s["F"]]`)
}

func TestLoadedLayoutAndSelection(t *testing.T) {
	b, s := pivotBook(t)
	must(t, s.AddPivotWithOptions(PivotTable{"Results", "A1:D5", "F1"}, PivotOptions{Rows: []string{"Region"}, Columns: []string{"Quarter"}, Measures: []PivotMeasure{{Field: "Sales"}}}))
	view, err := b.AddSheet("View")
	must(t, err)
	must(t, view.AddSlicer(Slicer{Name: "Filter", Pivot: "Results", Field: "Region"}))
	reload := func() {
		file := filepath.Join(t.TempDir(), "pivot.xlsx")
		must(t, b.Save(file))
		b, err = LoadWorkbook(file)
		must(t, err)
		s = b.Sheets()[0]
		view = b.Sheets()[1]
	}
	reload()
	bad, err := s.PivotLayout("Results")
	must(t, err)
	bad.Rows = []string{"Missing"}
	if s.SetPivotLayout("Results", bad) == nil {
		t.Fatal("invalid layout accepted")
	}
	if view.SetSlicerSelection("Filter", []string{"Missing"}) == nil {
		t.Fatal("bad label")
	}
	must(t, view.SetSlicerSelection("Filter", []string{"West"}))
	reload()
	got, err := view.Slicers()
	must(t, err)
	if len(got) != 1 || !reflect.DeepEqual(got[0].Selected, []string{"West"}) {
		t.Fatal(got)
	}
	opts, err := s.PivotLayout("Results")
	must(t, err)
	opts.Rows, opts.Columns = opts.Columns, opts.Rows
	must(t, s.SetPivotLayout("Results", opts))
	must(t, view.SetSlicerSelection("Filter", nil))
	reload()
	opts, err = s.PivotLayout("Results")
	must(t, err)
	if len(opts.Include) != 0 || opts.Rows[0] != "Quarter" {
		t.Fatal(opts)
	}
}
