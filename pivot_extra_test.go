package openpyxl

import (
	"path/filepath"
	"reflect"
	"testing"
)

func pivotBook(t *testing.T) (*Workbook, *Worksheet) {
	t.Helper()
	b := NewWorkbook()
	s, err := b.AddSheet("Sales")
	must(t, err)
	for _, row := range [][]any{
		{"Region", "Quarter", "Sales", "Cost"},
		{"East", "Q1", 10, 4},
		{"East", "Q2", 20, 8},
		{"West", "Q1", 30, 12},
		{"West", "Q2", 40, 16},
	} {
		must(t, s.Append(row...))
	}
	return b, s
}

func TestPivotLayoutAndMeasures(t *testing.T) {
	b, s := pivotBook(t)
	opts := PivotOptions{
		Rows:    []string{"Region"},
		Columns: []string{"Quarter"},
		Measures: []PivotMeasure{
			{Field: "Sales", Aggregate: "sum"},
			{Field: "Cost", Aggregate: "sum"},
			{Field: "Sales", Aggregate: "average", Name: "Avg Sales"},
		},
	}
	must(t, s.AddPivotWithOptions(PivotTable{"RegionSales", "A1:D5", "F1"}, opts))
	// Output is a two-row header cross-tab: row 0 labels, row 1 measure captions.
	if c, _ := s.Cell("F1"); c.Value != "Region" {
		t.Fatal(c)
	}
	if c, _ := s.Cell("G1"); c.Value != "Q1" {
		t.Fatal(c)
	}
	if c, _ := s.Cell("J1"); c.Value != "Q2" {
		t.Fatal(c)
	}
	if c, _ := s.Cell("G2"); c.Value != "Sum of Sales" {
		t.Fatal(c)
	}
	if c, _ := s.Cell("I2"); c.Value != "Avg Sales" {
		t.Fatal(c)
	}
	want := map[string]any{
		"F3": "East", "G3": 10.0, "H3": 4.0, "I3": 10.0, "J3": 20.0, "K3": 8.0, "L3": 20.0,
		"F4": "West", "G4": 30.0, "H4": 12.0, "I4": 30.0, "J4": 40.0, "K4": 16.0, "L4": 40.0,
		"F5": "Grand Total", "G5": 40.0, "H5": 16.0, "I5": 20.0, "J5": 60.0, "K5": 24.0, "L5": 30.0,
	}
	for ref, value := range want {
		c, err := s.Cell(ref)
		must(t, err)
		if c.Value != value {
			t.Fatalf("%s: got %v, want %v", ref, c.Value, value)
		}
	}
	// Pivot output remains protected from direct edits.
	if s.SetCell("G3", 1) == nil {
		t.Fatal("pivot output writable")
	}
	// A second pivot cannot overlap the first output region.
	if s.AddPivotWithOptions(PivotTable{"Other", "A1:D5", "F3"}, opts) == nil {
		t.Fatal("overlapping pivot accepted")
	}
	// Source changes are reflected when exporting.
	must(t, s.SetCell("C2", 50))
	file := filepath.Join(t.TempDir(), "pivots.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	sh := loaded.Sheets()[0]
	c, err := sh.Cell("G3")
	must(t, err)
	if c.Value != 50.0 {
		t.Fatalf("pivot result not refreshed: %v", c.Value)
	}
	checkPython(t, file, `assert len(s._pivots)==1
p,=s._pivots
assert p.name=="RegionSales" and p.location.ref=="F1:L5"
assert [f.x for f in p.rowFields]==[0] and [f.x for f in p.colFields]==[1]
assert [(d.fld, d.subtotal, d.name) for d in p.dataFields]==[(2,"sum","Sum of Sales"),(3,"sum","Sum of Cost"),(2,"average","Avg Sales")]
assert p.pivotFields[0].axis=="axisRow" and p.pivotFields[1].axis=="axisCol" and p.pivotFields[2].dataField
assert len(p.cache.cacheFields)==4 and p.cache.records.count==4
assert s["G3"].value==50 and s["L5"].value==30`)
}

func TestPivotFiltersMeasureAndErrors(t *testing.T) {
	_, s := pivotBook(t)
	// Multiple measures with Include filters on a dimension not placed in rows.
	must(t, s.AddPivotWithOptions(PivotTable{"Included", "A1:D5", "F1"}, PivotOptions{
		Rows:     []string{"Quarter"},
		Measures: []PivotMeasure{{Field: "Sales", Aggregate: "countNums"}, {Field: "Cost", Aggregate: "max"}},
		Include:  map[string][]string{"Region": {"East"}},
	}))
	// Rows: Q1, Q2; columns: row field + 2 measures and a single header row.
	for ref, value := range map[string]any{
		"F1": "Quarter", "G1": "CountNums of Sales", "H1": "Max of Cost",
		"F2": "Q1", "G2": 1.0, "H2": 4.0,
		"F3": "Q2", "G3": 1.0, "H3": 8.0,
		"F4": "Grand Total", "G4": 2.0, "H4": 8.0,
	} {
		c, err := s.Cell(ref)
		must(t, err)
		if c.Value != value {
			t.Fatalf("%s: got %v, want %v", ref, c.Value, value)
		}
	}
	// Plain AddPivotTable groups all text columns and sums the last source column.
	must(t, s.AddPivotTable(PivotTable{"MultiDim", "A1:C5", "J1"}))
	c, err := s.Cell("J1")
	must(t, err)
	if c.Value != "Region" {
		t.Fatal(c)
	}
	c, err = s.Cell("L1")
	must(t, err)
	if c.Value != "Sum of Sales" {
		t.Fatal(c)
	}
	bad := []struct {
		table PivotTable
		opts  PivotOptions
	}{
		{PivotTable{"Bad1", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Missing"}}},
		{PivotTable{"Bad2", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Sales"}, Measures: []PivotMeasure{{Field: "Sales"}}}},
		{PivotTable{"Bad3", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Region", "Region"}}},
		{PivotTable{"Bad4", "A1:D5", "P1"}, PivotOptions{Rows: []string{}}},
		{PivotTable{"Bad5", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Region"}, Measures: []PivotMeasure{{Field: "Missing"}}}},
		{PivotTable{"Bad6", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Region"}, Measures: []PivotMeasure{{Field: "Sales", Name: "X"}, {Field: "Cost", Name: "x"}}}},
		{PivotTable{"Bad7", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Region"}, Filters: map[string]string{"Region": "East"}, Include: map[string][]string{"Region": {"East"}}}},
		{PivotTable{"Bad8", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Region"}, Measures: []PivotMeasure{{Field: "Sales"}}, Filters: map[string]string{"Sales": "10"}}},
		{PivotTable{"Bad9", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Region"}, Include: map[string][]string{"Region": {}}}},
		{PivotTable{"Bad10", "A1:D5", "P1"}, PivotOptions{Rows: []string{"Region"}, Columns: []string{"Region"}}},
	}
	for i, tc := range bad {
		if err := s.AddPivotWithOptions(tc.table, tc.opts); err == nil {
			t.Fatalf("bad pivot %d accepted", i+1)
		}
	}
	names := func() []string {
		var out []string
		for _, p := range s.extras.pivots {
			out = append(out, p.Name)
		}
		return out
	}
	if !reflect.DeepEqual(names(), []string{"Included", "MultiDim"}) {
		t.Fatal(names())
	}
}

func TestPivotSparseAndLoaded(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Data")
	for _, row := range [][]any{
		{"Group", "Kind", "Value"},
		{"A", "X", 1},
		{"B", "Y", 2},
	} {
		must(t, s.Append(row...))
	}
	must(t, s.AddPivotWithOptions(PivotTable{"Sparse", "A1:C3", "E1"}, PivotOptions{
		Rows:     []string{"Group"},
		Columns:  []string{"Kind"},
		Measures: []PivotMeasure{{Field: "Value"}},
	}))
	// A/Y and B/X intersections are blank instead of zero.
	if c, _ := s.Cell("F3"); c.Value != 1.0 {
		t.Fatal(c)
	}
	if c, _ := s.Cell("G3"); c.Value != nil {
		t.Fatal("expected blank intersection", c)
	}
	if c, _ := s.Cell("G4"); c.Value != 2.0 {
		t.Fatal(c)
	}
	if c, _ := s.Cell("F4"); c.Value != nil {
		t.Fatal("expected blank intersection", c)
	}
	file := filepath.Join(t.TempDir(), "sparse.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	// Reloaded pivot definitions remain readable.
	pivots, err := loaded.Sheets()[0].PivotTables()
	must(t, err)
	if len(pivots) != 1 || pivots[0].Name != "Sparse" {
		t.Fatal(pivots)
	}
	checkPython(t, file, `p,=s._pivots
assert p.name=="Sparse" and p.location.ref=="E1:G5"
assert s["F3"].value==1 and s["G3"].value is None and s["G4"].value==2 and s["F4"].value is None
assert len(p.dataFields)==1 and p.dataFields[0].subtotal=="sum"`)
}

func TestNestedSubtotals(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Totals")
	must(t, err)
	for _, r := range [][]any{{"Name", "Year", "Period", "Value"}, {"A", "FY1", "Q1", 2}, {"A", "FY1", "Q1", 4}, {"A", "FY1", "Q2", 12}, {"A", "FY2", "Q1", 15}} {
		must(t, s.Append(r...))
	}
	opts := PivotOptions{Rows: []string{"Name"}, Columns: []string{"Year", "Period"}, ColumnSubtotals: true, Aggregate: "average"}
	must(t, s.AddPivotWithOptions(PivotTable{"Summary", "A1:D5", "F1"}, opts))
	file := filepath.Join(t.TempDir(), "subtotal.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `assert s["I1"].value=="FY1 Total" and s["I3"].value==6 and s["K3"].value==15
assert s._pivots[0].pivotFields[1].defaultSubtotal`)
}
