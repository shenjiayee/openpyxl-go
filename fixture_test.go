package openpyxl

import (
	"archive/zip"
	"encoding/json"
	"os"
	"testing"
)

// TestFixture checks the integrity of the sample workbook and expected data.
// TestFixture 检查测试工作簿及预期数据的完整性。
func TestFixture(t *testing.T) {
	book, err := zip.OpenReader("testdata/basic.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	for _, name := range []string{"[Content_Types].xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml"} {
		f, err := book.Reader.Open(name)
		if err != nil {
			t.Fatal(err)
		}
		f.Close()
	}
	raw, err := os.ReadFile("testdata/basic.json")
	if err != nil {
		t.Fatal(err)
	}
	var sheets []struct {
		Name string
		Rows [][]json.RawMessage
	}
	if err := json.Unmarshal(raw, &sheets); err != nil {
		t.Fatal(err)
	}
	if len(sheets) != 2 || sheets[0].Name != "数据" || len(sheets[0].Rows) != 3 || sheets[1].Name != "Empty" || len(sheets[1].Rows) != 0 {
		t.Fatal("unexpected reference sheets")
	}
}
