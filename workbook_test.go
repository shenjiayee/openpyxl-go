package openpyxl

import (
	"archive/zip"
	"encoding/json"
	"os"
	"os/exec"
	"path/filepath"
	"testing"
)

func checkSnapshot(t *testing.T, file string) *Workbook {
	t.Helper()
	b, err := LoadWorkbook(file)
	if err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile("testdata/basic.json")
	if err != nil {
		t.Fatal(err)
	}
	var want []struct {
		Name string
		Rows [][][2]any
	}
	if err := json.Unmarshal(data, &want); err != nil {
		t.Fatal(err)
	}
	sheets := b.Sheets()
	if len(sheets) != len(want) {
		t.Fatal("sheet count", len(sheets))
	}
	for i, s := range sheets {
		w := want[i]
		rows, cols := s.Size()
		if s.Name() != w.Name || rows != len(w.Rows) {
			t.Fatalf("unexpected sheet %q with %d rows", s.Name(), rows)
		}
		for r, row := range w.Rows {
			if cols != len(row) {
				t.Fatalf("%s: %d columns", s.Name(), cols)
			}
			for j, pair := range row {
				ref := position{r + 1, j + 1}.String()
				c, err := s.Cell(ref)
				if err != nil || c.DataType != pair[0] || c.Value != pair[1] {
					t.Errorf("%s!%s: got %+v (%v), want %v", s.Name(), ref, c, err, pair)
				}
			}
		}
	}
	return b
}

func TestRoundTrip(t *testing.T) {
	b := checkSnapshot(t, "testdata/basic.xlsx")
	file := filepath.Join(t.TempDir(), "result.xlsx")
	if err := b.Save(file); err != nil {
		t.Fatal(err)
	}
	if err := b.Save(file); !os.IsExist(err) {
		t.Fatal("expected overwrite protection", err)
	}
	checkSnapshot(t, file)
	python := os.Getenv("OPENPYXL_PYTHON")
	if python == "" {
		python = filepath.Join(".venv", "Scripts", "python.exe")
		if _, err := os.Stat(python); os.IsNotExist(err) {
			t.Log("Python comparison skipped")
			return
		}
	}
	cmd := exec.Command(python, "-B", "-c", `from scripts import reference as ref
import json, sys
ref.BOOK = sys.argv[1]
actual = ref.snapshot()
if actual != json.loads(ref.EXPECTED.read_text(encoding="utf-8")):
    raise ValueError(actual)`, file)
	if out, err := cmd.CombinedOutput(); err != nil {
		t.Fatalf("%v: %s", err, out)
	}
}

func TestCreate(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("A&B")
	if err != nil {
		t.Fatal(err)
	}
	if _, err := b.AddSheet("a&b"); err == nil {
		t.Fatal("duplicate name")
	}
	for _, ref := range []string{"A0", "XFE1", "A1048577", "1", "A+1", ""} {
		if err := s.SetCell(ref, 1); err == nil {
			t.Errorf("accepted %q", ref)
		}
	}
	for ref, v := range map[string]any{"A1": "=literal", "B2": false, "Z3": " <你好> & ", "AA4": Formula("=B2<1"), "XFD1048576": 42, "AB5": nil} {
		if err := s.SetCell(ref, v); err != nil {
			t.Fatal(err)
		}
	}
	file := filepath.Join(t.TempDir(), "new.xlsx")
	if err := b.Save(file); err != nil {
		t.Fatal(err)
	}
	out, err := LoadWorkbook(file)
	if err != nil {
		t.Fatal(err)
	}
	got := out.Sheets()[0]
	if got.Name() != s.Name() || len(got.cells) != len(s.cells) {
		t.Fatal("sheet mismatch")
	}
	for p, c := range s.cells {
		if got.cells[p] != c {
			t.Errorf("%s: got %+v, want %+v", p, got.cells[p], c)
		}
	}
}

func testSheet(t *testing.T, xmlData string) string {
	t.Helper()
	file := filepath.Join(t.TempDir(), "shared.xlsx")
	f, err := os.Create(file)
	if err != nil {
		t.Fatal(err)
	}
	z := zip.NewWriter(f)
	for name, body := range map[string]string{
		"_rels/.rels":            `<Relationships><Relationship Id="a" Type="rel/officeDocument" Target="xl/book.xml"/></Relationships>`,
		"xl/book.xml":            `<workbook xmlns:r="rel"><sheets><sheet name="Test" r:id="b"/></sheets></workbook>`,
		"xl/_rels/book.xml.rels": `<Relationships><Relationship Id="b" Type="rel/worksheet" Target="../sheet.xml"/><Relationship Id="c" Type="rel/sharedStrings" Target="/strings.xml"/></Relationships>`,
		"strings.xml":            `<sst><si><r><t>你</t></r><r><t>好</t></r></si></sst>`,
		"sheet.xml":              xmlData,
	} {
		w, err := z.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write([]byte(body)); err != nil {
			t.Fatal(err)
		}
	}
	if err := z.Close(); err != nil {
		t.Fatal(err)
	}
	if err := f.Close(); err != nil {
		t.Fatal(err)
	}
	return file
}

func TestSharedStrings(t *testing.T) {
	file := testSheet(t, `<worksheet><sheetData><row r="5"><c t="s"><v>0</v></c></row></sheetData></worksheet>`)
	b, err := LoadWorkbook(file)
	must(t, err)
	c, err := b.Sheets()[0].Cell("A5")
	if err != nil || c != (Cell{"s", "你好"}) {
		t.Fatal(c, err)
	}
}
