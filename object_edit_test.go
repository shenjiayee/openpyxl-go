package openpyxl

import (
	"bytes"
	"image"
	"image/png"
	"path/filepath"
	"strings"
	"testing"
)

func TestEditObjects(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Data")
	must(t, err)
	for ref, v := range map[string]any{"A1": "Group", "B1": "Amount", "A2": "A", "B2": 2, "A3": "B", "B3": 3, "A4": "A", "B4": 5} {
		must(t, s.SetCell(ref, v))
	}
	addRules(t, s)
	var buf bytes.Buffer
	must(t, png.Encode(&buf, image.NewRGBA(image.Rect(0, 0, 2, 2))))
	must(t, s.AddImage("F1", buf.Bytes()))
	must(t, s.AddTable(Table{Name: "Sales", Range: "A1:B4"}))
	must(t, s.SetComment("A2", Comment{"Ann", "note"}))
	must(t, s.SetHyperlink("B2", "https://example.com"))
	v := DataValidation{Range: "A2:A4", Type: "list", Formula1: `"A,B"`, ShowInput: true, Prompt: "A & B", ErrorStyle: "warning"}
	must(t, s.AddDataValidation(v))
	must(t, s.AddDataValidation(v))
	must(t, s.DeleteDataValidation(2))
	var file string
	reload := func() {
		t.Helper()
		file = filepath.Join(t.TempDir(), "objects.xlsx")
		must(t, b.Save(file))
		b, err = LoadWorkbook(file)
		must(t, err)
		s = b.Sheets()[0]
	}
	reload()
	if s.ReplaceImage(0, "A1", buf.Bytes()) == nil || s.ReplaceChart(0, "G2", Chart{}) == nil || s.DeleteObject(2) == nil || s.SetDataValidation(0, DataValidation{}) == nil {
		t.Fatal("invalid change accepted")
	}
	must(t, s.ReplaceChart(0, "D5", Chart{Type: "line", Values: "B2:B4", Categories: "A2:A4"}))
	must(t, s.ReplaceImage(0, "G9", buf.Bytes()))
	must(t, s.AddColorScale(ColorScale{"B2:B4", "000000", "FFFFFF"}))
	must(t, s.AddColorScale(ColorScale{"B2:B3", "000000", "FFFFFF"}))
	formats, err := s.ConditionalFormats()
	must(t, err)
	if len(formats) != 4 {
		t.Fatal(formats)
	}
	must(t, s.ClearConditionalFormatting("$b$2:$b$4"))
	must(t, s.DeleteTable("sales"))
	must(t, s.DeleteComment("A2"))
	must(t, s.DeleteHyperlink("B2"))
	must(t, s.DeleteDataValidation(0))
	v.Range = "C2:C4"
	must(t, s.AddDataValidation(v))
	reload()
	o, err := s.Objects()
	must(t, err)
	if len(o) != 2 || o[0].Anchor != "D5" || o[1].Anchor != "G9" || !bytes.Equal(o[1].Data, buf.Bytes()) {
		t.Fatal("bad replacements")
	}
	if rules := s.DataValidations(); len(rules) != 2 || rules[0].Range != "A2:A4" || rules[1] != v {
		t.Fatal(rules)
	}
	v.Range = "D2:D4"
	must(t, s.SetDataValidation(0, v))
	must(t, s.DeleteDataValidation(1))
	must(t, s.DeleteObject(1))
	must(t, s.DeleteObject(0))
	reload()
	for k := range b.source {
		if strings.HasPrefix(k, "xl/comments") || strings.HasPrefix(k, "xl/drawings/") || strings.HasPrefix(k, "xl/media/") || strings.HasPrefix(k, "xl/charts/") || strings.HasPrefix(k, "xl/tables/") {
			t.Fatal(k)
		}
	}
	t.Run("python", func(t *testing.T) {
		checkPython(t, file, `assert len(s.conditional_formatting)==1 and len(s.conditional_formatting["B2:B3"])==1
assert not s.tables and not s._charts and s["B2"].value==2
assert s["A2"].comment is None and s["B2"].hyperlink is None
v,=s.data_validations.dataValidation
assert str(v.sqref)=="D2:D4" and v.prompt=="A & B"`)
	})
	must(t, s.DeleteDataValidation(0))
	reload()
	if len(s.DataValidations()) != 0 {
		t.Fatal("validation persisted")
	}
}

func TestDeletePivotTable(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Data")
	must(t, err)
	must(t, s.Append("Group", "Cost"))
	must(t, s.Append("East", 2))
	must(t, s.Append("West", 3))
	for _, v := range []PivotTable{{"First", "A1:B3", "D1"}, {"Second", "A1:B3", "H1"}, {"Pending", "A1:B3", "L1"}} {
		must(t, s.AddPivotTable(v))
	}
	must(t, s.DeletePivotTable("Pending"))
	file := filepath.Join(t.TempDir(), "before.xlsx")
	must(t, b.Save(file))
	b, err = LoadWorkbook(file)
	must(t, err)
	s = b.Sheets()[0]
	if len(s.extras.pivotFiles) != 2 {
		t.Fatal(s.extras.pivotFiles)
	}
	first, second := s.extras.pivotFiles[0], s.extras.pivotFiles[1]
	shared := b.source[relFile(first)]
	own := b.source[relFile(second)]
	b.source[relFile(second)] = shared
	must(t, s.DeletePivotTable("First"))
	pivots, err := s.PivotTables()
	must(t, err)
	if len(pivots) != 1 || pivots[0].Source != "A1:B3" {
		t.Fatal(pivots)
	}
	b.source[relFile(second)] = own
	must(t, s.DeletePivotTable("Second"))
	if s.DeletePivotTable("Second") == nil {
		t.Fatal("duplicate deletion")
	}
	if strings.Contains(b.source[b.bookPath], "<pivotCaches") == false {
		t.Fatal("unrelated cache lost")
	}
	b, err = LoadWorkbook(file)
	must(t, err)
	s = b.Sheets()[0]
	must(t, s.DeletePivotTable("first"))
	must(t, s.DeletePivotTable("SECOND"))
	out := filepath.Join(t.TempDir(), "after.xlsx")
	must(t, b.Save(out))
	b, err = LoadWorkbook(out)
	must(t, err)
	for k := range b.source {
		if strings.HasPrefix(k, "xl/pivot") {
			t.Fatal(k)
		}
	}
	checkPython(t, out, `assert not s._pivots and s["A2"].value=="East"`)
}
