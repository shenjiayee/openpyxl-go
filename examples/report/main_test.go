package main

import (
	"os"
	"path/filepath"
	"testing"

	"github.com/shenjiayee/openpyxl-go"
)

func TestReport(t *testing.T) {
	path := filepath.Join(t.TempDir(), "sales.xlsx")
	if err := build(path); err != nil {
		t.Fatal(err)
	}
	if err := build(path); !os.IsExist(err) {
		t.Fatalf("expected overwrite protection, got %v", err)
	}
	book, err := openpyxl.LoadWorkbook(path)
	if err != nil {
		t.Fatal(err)
	}
	sheet := book.Sheets()[0]
	for ref, want := range map[string]any{"A1": "区域", "E2": "华东", "F2": 21000.0, "F3": 9200.0, "F4": 16000.0, "F5": 46200.0} {
		cell, err := sheet.Cell(ref)
		if err != nil || cell.Value != want {
			t.Errorf("%s = %v, want %v, err=%v", ref, cell.Value, want, err)
		}
	}
	objects, err := sheet.Objects()
	if err != nil || len(objects) != 1 || objects[0].Kind != "chart" || objects[0].Anchor != "A8" {
		t.Fatalf("missing chart at A8: %v", err)
	}
	pivots, err := sheet.PivotTables()
	if err != nil || len(pivots) != 1 || pivots[0].Name != "RegionSales" {
		t.Fatalf("missing pivot: %v", err)
	}
	note, err := sheet.Comment("B1")
	if err != nil || note.Author != "销售部" {
		t.Fatalf("unexpected note %+v: %v", note, err)
	}
	if len(sheet.Tables()) != 1 || len(sheet.DataValidations()) != 1 {
		t.Fatal("missing table or validation")
	}
}
