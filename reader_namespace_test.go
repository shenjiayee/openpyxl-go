package openpyxl

import (
	"encoding/xml"
	"testing"
)

func TestCellReferenceWithNamespaceDeclaration(t *testing.T) {
	const data = `<c r="B2" t="n" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:t="ignored"><v>42</v></c>`
	var cell rawCell
	if err := xml.Unmarshal([]byte(data), &cell); err != nil {
		t.Fatal(err)
	}
	if cell.Ref != "B2" || cell.Type != "n" || cell.Value == nil || *cell.Value != "42" {
		t.Fatalf("unexpected cell: %+v", cell)
	}
}
