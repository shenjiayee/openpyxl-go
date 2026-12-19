package openpyxl

import (
	"bytes"
	"image"
	"image/png"
	"path/filepath"
	"strings"
	"testing"
)

func TestDeleteSheetParts(t *testing.T) {
	b := NewWorkbook()
	discard, _ := b.AddSheet("Discard")
	keep, _ := b.AddSheet("Keep")
	var data bytes.Buffer
	must(t, png.Encode(&data, image.NewRGBA(image.Rect(0, 0, 3, 3))))
	for _, s := range b.Sheets() {
		must(t, s.Append("Region", "Price"))
		must(t, s.Append("East", 5))
		must(t, s.Append("West", 8))
		must(t, s.AddImage("K1", data.Bytes()))
	}
	must(t, discard.SetComment("A1", Comment{"A", "only on deleted sheet"}))
	must(t, discard.AddChart("A8", Chart{Type: "column", Categories: "A2:A3", Values: "B2:B3"}))
	must(t, discard.AddPivotTable(PivotTable{"Summary", "A1:B3", "D1"}))
	must(t, discard.AddTable(Table{Name: "DeletedTable", Range: "A1:B3"}))
	must(t, keep.SetComment("A1", Comment{"B", "retained"}))
	dir := t.TempDir()
	src := filepath.Join(dir, "before.xlsx")
	must(t, b.Save(src))
	loaded, err := LoadWorkbook(src)
	must(t, err)
	// Redirect the surviving drawing to the first image, simulating shared media.
	// 将保留的绘图指向第一张图片，模拟多个绘图共享媒体的情况。
	rels := relFile(loaded.Sheets()[1].extras.drawingFile)
	loaded.source[rels] = strings.ReplaceAll(loaded.source[rels], "image2.png", "image1.png")
	delete(loaded.source, "xl/media/image2.png")
	loaded.source["custom/unrelated.dat"] = "retain"
	must(t, loaded.DeleteSheet("Discard"))
	dst := filepath.Join(dir, "after.xlsx")
	must(t, loaded.Save(dst))
	out, err := LoadWorkbook(dst)
	must(t, err)
	for file, body := range out.source {
		if strings.HasPrefix(file, "xl/pivot") || strings.HasPrefix(file, "xl/charts/") || strings.HasPrefix(file, "xl/tables/") || strings.Contains(body, "only on deleted sheet") || strings.Contains(body, "pivotCacheDefinition") || strings.Contains(body, "sheet1.xml") {
			t.Errorf("stale reference in %s", file)
		}
	}
	if out.source["custom/unrelated.dat"] != "retain" {
		t.Error("lost unrelated extension")
	}
	objects, err := out.Sheets()[0].Objects()
	must(t, err)
	if len(objects) != 1 || !bytes.Equal(objects[0].Data, data.Bytes()) {
		t.Fatal("lost shared image")
	}
	checkPython(t, dst, `assert b.sheetnames==["Keep"] and s["A1"].comment.text=="retained"
assert not s._pivots and not s._charts`)
}

func TestPackageGraphCycle(t *testing.T) {
	p := parts{"a.xml": "a", "b.xml": "b"}
	_, err := p.link("a.xml", "b.xml", "drawing")
	must(t, err)
	_, err = p.link("b.xml", "a.xml", "drawing")
	must(t, err)
	_, err = p.link("b.xml", "https://example.com/", "hyperlink")
	must(t, err)
	seen, err := p.reachable([]string{"a.xml"}, "")
	must(t, err)
	if len(seen) != 4 || !seen["b.xml"] {
		t.Fatal(seen)
	}
}
