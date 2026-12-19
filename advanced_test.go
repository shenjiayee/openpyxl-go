package openpyxl

import (
	"bytes"
	"image"
	"image/png"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"
)

func pythonCheck(t *testing.T, action, file string) {
	t.Helper()
	python := os.Getenv("OPENPYXL_PYTHON")
	if python == "" {
		python = filepath.Join(".venv", "Scripts", "python.exe")
		if _, err := os.Stat(python); os.IsNotExist(err) {
			t.Skip("set OPENPYXL_PYTHON for advanced interoperability tests")
		}
	}
	if data, err := exec.Command(python, "-B", "scripts/advanced.py", action, file).CombinedOutput(); err != nil {
		t.Fatalf("%v: %s", err, data)
	}
}

func addRules(t *testing.T, s *Worksheet) {
	t.Helper()
	must(t, s.AddDataValidation(DataValidation{Range: "B2:B4", Type: "whole", Operator: "between", Formula1: "0", Formula2: "100", ShowError: true, Error: "0 < x < 100"}))
	must(t, s.AddFormulaRule(FormulaRule{Range: "B2:B4", Formula: "=B2<3", FillColor: "FFFF00", FontColor: "AA0000"}))
	must(t, s.AddColorScale(ColorScale{"B2:B4", "FF0000", "00FF00"}))
	must(t, s.AddChart("H20", Chart{Type: "bar", Title: "A & B", Values: "B2:B4", Categories: "A2:A4"}))
}

func TestAdvancedCreate(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Data")
	must(t, err)
	for ref, v := range map[string]any{"A1": "Group", "B1": "Amount", "A2": "A", "B2": 2, "A3": "B", "B3": 3, "A4": "A", "B4": 5} {
		must(t, s.SetCell(ref, v))
	}
	must(t, s.FreezePanes("B2"))
	must(t, s.SetAutoFilter("A1:B4"))
	addRules(t, s)
	for i, kind := range []string{"column", "line", "pie"} {
		must(t, s.AddChart(position{1 + i*20, 20}.String(), Chart{Type: kind, Values: "B2:B4", Categories: "A2:A4"}))
	}
	var buf bytes.Buffer
	must(t, png.Encode(&buf, image.NewRGBA(image.Rect(0, 0, 2, 2))))
	must(t, s.AddImage("F1", buf.Bytes()))
	must(t, s.SetCell("B2", 1))
	must(t, s.AddPivotTable(PivotTable{"Summary", "A1:B4", "D1"}))
	must(t, s.SetCell("B2", 2))
	if s.SetCell("E4", 0) == nil {
		t.Fatal("pivot output writable")
	}
	dir := t.TempDir()
	file := filepath.Join(dir, "new.xlsx")
	must(t, b.Save(file))
	pythonCheck(t, "check_new", file)
	loaded, err := LoadWorkbook(file)
	must(t, err)
	if loaded.source["xl/media/image1.png"] != buf.String() {
		t.Fatal("image changed")
	}
	objects, err := loaded.Sheets()[0].Objects()
	must(t, err)
	if len(objects) != 5 || objects[4].Kind != "image" || objects[4].Anchor != "F1" || !bytes.Equal(objects[4].Data, buf.Bytes()) {
		t.Fatal("missing image or chart")
	}
	pivots, err := loaded.Sheets()[0].PivotTables()
	must(t, err)
	if len(pivots) != 1 || pivots[0].Source != "A1:B4" || !pivots[0].RefreshOnLoad {
		t.Fatal(pivots)
	}
	must(t, loaded.Sheets()[0].SetCell("G8", true))
	next := filepath.Join(dir, "roundtrip.xlsx")
	must(t, loaded.Save(next))
	pythonCheck(t, "check_new", next)
}

func TestPreserveParts(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "source.xlsx")
	pythonCheck(t, "create", src)
	b, err := LoadWorkbook(src)
	must(t, err)
	s := b.Sheets()[0]
	if len(s.DataValidations()) != 1 {
		t.Fatal(s.DataValidations())
	}
	must(t, s.SetCell("B2", 9))
	addRules(t, s)
	other, err := b.AddSheet("Added")
	must(t, err)
	must(t, other.SetCell("A1", "ok"))
	dst := filepath.Join(dir, "copy.xlsx")
	must(t, b.Save(dst))
	pythonCheck(t, "check_old", dst)
}

func TestMacroContainer(t *testing.T) {
	b, err := LoadWorkbook("testdata/basic.xlsx")
	must(t, err)
	b.source[manifest] = strings.Replace(b.source[manifest], spreadsheetType+"sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml", 1)
	b.source["xl/vbaProject.bin"] = "opaque test bytes"
	must(t, b.source.override("xl/vbaProject.bin", "application/vnd.ms-office.vbaProject"))
	b.source[relFile(b.bookPath)], err = appendXML(b.source[relFile(b.bookPath)], `<Relationship Id="vba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`)
	must(t, err)
	dir := t.TempDir()
	if !b.HasMacros() || b.Save(filepath.Join(dir, "unsafe.xlsx")) == nil {
		t.Fatal("macro extension check")
	}
	file := filepath.Join(dir, "macro.xlsm")
	must(t, b.Sheets()[0].SetCell("A1", "edited"))
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	if !out.HasMacros() || out.source["xl/vbaProject.bin"] != "opaque test bytes" {
		t.Fatal("missing macro part")
	}
}

func TestAdvancedFormulas(t *testing.T) {
	file := testSheet(t, `<worksheet><sheetData>
 <row r="1"><c r="B1"><f t="shared" ref="B1:C2" si="0">SUM(A1,$A1,A$1,$A$1,1:2,A:A,'A1'!B1,"A1",LOG10(A1),Table1[A1])</f></c></row>
 <row r="2"><c r="C2"><f t="shared" si="0"/></c></row>
 </sheetData></worksheet>`)
	b, err := LoadWorkbook(file)
	must(t, err)
	c, err := b.Sheets()[0].Cell("C2")
	must(t, err)
	if c.Value != `=SUM(B2,$A2,B$1,$A$1,2:3,B:B,'A1'!C2,"A1",LOG10(B2),Table1[A1])` {
		t.Fatal(c)
	}
	b = NewWorkbook()
	s, err := b.AddSheet("Sheet")
	must(t, err)
	array := ArrayFormula{"C1:C4", "=A1:A4*B1:B4"}
	must(t, s.SetCell("C1", array))
	if s.SetCell("A1", array) == nil {
		t.Fatal("accepted wrong anchor")
	}
	dst := filepath.Join(t.TempDir(), "arrays.xlsx")
	must(t, b.Save(dst))
	out, err := LoadWorkbook(dst)
	must(t, err)
	c, err = out.Sheets()[0].Cell("C1")
	must(t, err)
	if c.Value != array {
		t.Fatal(c)
	}
}
func TestRejectInvalidFeatures(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Sample")
	must(t, err)
	for _, e := range []error{
		s.AddDataValidation(DataValidation{Type: "list", Range: "A0", Formula1: "foo"}),
		s.AddDataValidation(DataValidation{Type: "whole", Range: "B2", Formula1: "1"}),
		s.AddColorScale(ColorScale{Range: "B2", MinColor: "oops"}),
		s.AddFormulaRule(FormulaRule{Range: "B2", Formula: "=", FillColor: "FFFFFF"}),
		s.AddPivotTable(PivotTable{"Summary", "A1:C4", "D1"}),
		s.AddChart("A1", Chart{Type: "pie", Categories: "A1:A2", Values: "B1:B5"}),
		s.AddImage("A1", []byte("invalid")),
		s.FreezePanes("0"), s.SetAutoFilter("bad"),
	} {
		if e == nil {
			t.Fatal("accepted invalid input")
		}
	}
}

func TestInvalidateFormulaCache(t *testing.T) {
	b, err := LoadWorkbook("testdata/basic.xlsx")
	must(t, err)
	first := b.Sheets()[0]
	original := b.source[first.file]
	sheet, err := splitXML(original)
	must(t, err)
	sheet.put("sheetData", `<sheetData><row r="1"><c r="B1"><v>42.5</v></c><c r="D1"><f>B1*2</f><v>85</v></c></row></sheetData>`)
	b.source[first.file] = sheet.String()
	b.source["xl/calcChain.xml"] = `<calcChain/>`
	must(t, b.source.override("xl/calcChain.xml", spreadsheetType+"calcChain+xml"))
	_, err = b.source.link(b.bookPath, "xl/calcChain.xml", "calcChain")
	must(t, err)
	must(t, b.Sheets()[1].SetCell("A1", "changed"))
	path := filepath.Join(t.TempDir(), "changed.xlsx")
	must(t, b.Save(path))
	out, err := LoadWithOptions(path, ReadOptions{DataOnly: true})
	must(t, err)
	c, err := out.Sheets()[0].Cell("D1")
	must(t, err)
	if c.Value != nil || out.source["xl/calcChain.xml"] != "" || strings.Contains(out.source[manifest], "calcChain") {
		t.Fatal("stale formula cache")
	}
}

func TestTablesAndNotes(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Data")
	must(t, err)
	for ref, value := range map[string]any{"A1": "Name", "B1": "Cost", "A2": "A", "B2": 1, "A3": "B", "B3": 2} {
		must(t, s.SetCell(ref, value))
	}
	must(t, s.AddTable(Table{Name: "Sales", Range: "A1:B3"}))
	if s.AddTable(Table{Name: "Overlap", Range: "A1:B2"}) == nil || s.MergeCells("A2:B2") == nil {
		t.Fatal("table overlap allowed")
	}
	must(t, s.SetHyperlink("A2", "https://example.com/?a=1&b=2"))
	must(t, s.SetHyperlink("D1", "#Data!A2"))
	must(t, s.SetComment("B2", Comment{"A & B", " initial "}))
	dir := t.TempDir()
	file := filepath.Join(dir, "first.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	sh := out.Sheets()[0]
	if len(sh.Tables()) != 1 || sh.Tables()[0].Name != "Sales" {
		t.Fatal(sh.Tables())
	}
	note, err := sh.Comment("B2")
	must(t, err)
	if note.Text != " initial " || note.Author != "A & B" {
		t.Fatal(note)
	}
	target, err := sh.Hyperlink("A2")
	must(t, err)
	if target != "https://example.com/?a=1&b=2" {
		t.Fatal(target)
	}
	must(t, sh.SetComment("B2", Comment{"C", "modified"}))
	must(t, sh.SetComment("A3", Comment{"X", "another"}))
	must(t, sh.SetHyperlink("A2", "https://example.com/new"))
	dst := filepath.Join(dir, "second.xlsx")
	must(t, out.Save(dst))
	updated, err := LoadWorkbook(dst)
	must(t, err)
	if strings.Contains(updated.source[relFile(sh.file)], "a=1&amp;b=2") {
		t.Fatal("orphaned relationship")
	}
	pythonCheck(t, "check_notes", dst)
}
func TestWorkbookSizeLimit(t *testing.T) {
	const path = "testdata/basic.xlsx"
	if _, err := LoadWithOptions(path, ReadOptions{MaxUncompressedBytes: 1}); err == nil {
		t.Fatal("size limit ignored")
	}
	r, err := OpenReadOnly(path, ReadOptions{MaxUncompressedBytes: 1 << 20})
	must(t, err)
	must(t, r.Close())
}
