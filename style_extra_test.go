package openpyxl

import (
	"archive/zip"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func editZip(t *testing.T, src, dst string, edit func(name, body string) string) {
	t.Helper()
	zr, err := zip.OpenReader(src)
	must(t, err)
	defer zr.Close()
	f, err := os.Create(dst)
	must(t, err)
	zw := zip.NewWriter(f)
	for _, item := range zr.File {
		r, err := item.Open()
		must(t, err)
		data, err := io.ReadAll(r)
		must(t, r.Close())
		must(t, err)
		w, err := zw.Create(item.Name)
		must(t, err)
		_, err = io.WriteString(w, edit(item.Name, string(data)))
		must(t, err)
	}
	must(t, zw.Close())
	must(t, f.Close())
}

func TestComplexStyles(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Styles")
	must(t, err)
	complex := Style{
		Pattern: "gray125", FillColor: "F0F0F0", BackgroundColor: "00FF00",
		FontName: "Arial", FontSize: 12, Bold: true, Italic: true,
		VertAlign: "superscript", FontFamily: 2, FontCharset: 1, FontColor: "indexed:10",
		Horizontal: "center", Vertical: "center", TextRotation: 45, ShrinkToFit: true, Indent: 2, WrapText: true,
		Bottom: Border{"thin", "112233"},
	}
	must(t, s.SetCell("A1", "A"))
	must(t, s.SetStyle("A1", complex))
	must(t, s.SetCell("A2", "B"))
	must(t, s.SetStyle("A2", Style{
		GradientAngle: 30,
		GradientStops: []GradientStop{{0, "FF0000"}, {0.5, "00FF00"}, {1, "0000FF"}},
	}))
	must(t, s.SetCell("A3", "C"))
	must(t, s.SetStyle("A3", Style{
		GradientStops: []GradientStop{{0.2, "112233"}, {0.8, "445566"}},
	}))
	must(t, s.SetCell("A4", "D"))
	must(t, s.SetStyle("A4", Style{FillColor: "indexed:4"}))
	must(t, s.SetCell("A5", "E"))
	must(t, s.SetStyle("A5", Style{Pattern: "gray125"}))
	must(t, b.AddNamedStyle("Complex", Style{FillColor: "theme:4", Pattern: "lightGrid", VertAlign: "subscript", TextRotation: 90}))
	must(t, s.SetCell("A6", "F"))
	must(t, s.SetNamedStyle("A6", "Complex"))
	for _, bad := range []Style{
		{Pattern: "bogus"},
		{GradientStops: []GradientStop{{0, "FF0000"}}},
		{GradientStops: []GradientStop{{0.8, "FF0000"}, {0.2, "00FF00"}}},
		{GradientStops: []GradientStop{{0, "bad"}, {1, "000000"}}},
		{VertAlign: "baseline?"},
		{FontFamily: 15},
		{TextRotation: 181},
		{Indent: -1},
	} {
		if s.SetStyle("B1", bad) == nil {
			t.Fatalf("invalid complex style accepted: %+v", bad)
		}
	}
	file := filepath.Join(t.TempDir(), "complex.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `from openpyxl.styles import Border
a=s["A1"]
assert a.fill.patternType=="gray125" and a.fill.fgColor.rgb=="FFF0F0F0" and a.fill.bgColor.rgb=="FF00FF00"
assert a.font.name=="Arial" and a.font.sz==12 and a.font.b and a.font.i
assert a.font.vertAlign=="superscript" and a.font.family==2 and a.font.charset==1
assert a.font.color.indexed==10 and a.font.color.type=="indexed"
assert a.alignment.horizontal=="center" and a.alignment.vertical=="center"
assert a.alignment.textRotation==45 and a.alignment.shrinkToFit and a.alignment.indent==2 and a.alignment.wrap_text
assert a.border.bottom.style=="thin" and a.border.bottom.color.rgb=="FF112233"
stops=s["A2"].fill.stop
assert len(stops)==3 and [st.position for st in stops]==[0,0.5,1]
assert [st.color.rgb for st in stops]==["FFFF0000","FF00FF00","FF0000FF"]
assert s["A2"].fill.degree==30
stops=s["A3"].fill.stop
assert len(stops)==2 and [st.position for st in stops]==[0.2,0.8]
assert s["A4"].fill.fgColor.indexed==4
assert s["A5"].fill.patternType=="gray125"
assert s["A6"].style=="Complex" and s["A6"].font.vertAlign=="subscript"
assert s["A6"].fill.patternType=="lightGrid" and s["A6"].fill.fgColor.theme==4
assert s["A6"].alignment.textRotation==90`)

	loaded, err := LoadWorkbook(file)
	must(t, err)
	ls := loaded.Sheets()[0]
	got, err := ls.Style("A1")
	must(t, err)
	if got.Pattern != "gray125" || got.BackgroundColor != "FF00FF00" || got.FontColor != "indexed:10" ||
		got.VertAlign != "superscript" || got.FontFamily != 2 || got.FontCharset != 1 ||
		got.TextRotation != 45 || !got.ShrinkToFit || got.Indent != 2 {
		t.Fatalf("complex style lost: %+v", got)
	}
	g, err := ls.Style("A2")
	must(t, err)
	if len(g.GradientStops) != 3 || g.GradientStops[1] != (GradientStop{0.5, "FF00FF00"}) || g.GradientAngle != 30 {
		t.Fatalf("gradient stops lost: %+v", g)
	}
	g3, _ := ls.Style("A3")
	if len(g3.GradientStops) != 2 || g3.GradientStops[0].Position != 0.2 {
		t.Fatalf("non-standard gradient stops lost: %+v", g3)
	}
	// Editing one property of a complex loaded style keeps the others.
	got.Bold = false
	must(t, ls.SetStyle("A1", got))
	must(t, ls.SetCell("A1", "changed"))
	edited := filepath.Join(t.TempDir(), "complex-edited.xlsx")
	must(t, loaded.Save(edited))
	checkPython(t, edited, `a=s["A1"]
assert a.value=="changed" and not a.font.b
assert a.fill.patternType=="gray125" and a.fill.fgColor.rgb=="FFF0F0F0" and a.fill.bgColor.rgb=="FF00FF00"
assert a.font.vertAlign=="superscript" and a.font.family==2 and a.font.charset==1 and a.font.color.indexed==10
assert a.alignment.textRotation==45 and a.alignment.shrinkToFit and a.alignment.indent==2
assert len(s["A2"].fill.stop)==3 and s["A2"].fill.degree==30
assert s["A6"].style=="Complex" and s["A6"].font.vertAlign=="subscript"`)
}

func TestOfficeExtensionsPreserved(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Data")
	for ref, v := range map[string]any{"A1": "Name", "B1": "Value", "A2": "x", "B2": 1, "A3": "y", "B3": 2} {
		must(t, s.SetCell(ref, v))
	}
	must(t, s.AddTable(Table{Name: "T", Range: "A1:B3"}))
	must(t, s.AddChart("D1", Chart{Type: "column", Categories: "A2:A3", Values: "B2:B3"}))
	must(t, s.SetStyle("A1", Style{Bold: true}))
	file := filepath.Join(t.TempDir(), "base.xlsx")
	must(t, b.Save(file))
	injected, err := LoadWorkbook(file)
	must(t, err)
	sh := injected.Sheets()[0]
	marker := func(name string) string {
		return `<extLst><ext uri="{11111111-2222-3333-4444-555555555555}" xmlns:t="urn:openpyxl-go:test"><t:marker>` + name + `</t:marker></ext></extLst>`
	}
	styleName := injected.stylePath
	tableFile := sh.extras.tableFiles[0]
	drawingFile := sh.extras.drawingFile
	injectedFile := filepath.Join(t.TempDir(), "injected.xlsx")
	editZip(t, file, injectedFile, func(name, body string) string {
		switch name {
		case injected.bookPath:
			return strings.Replace(body, "</workbook>", marker("workbook-ext")+"</workbook>", 1)
		case sh.file:
			return strings.Replace(body, "</worksheet>", marker("sheet-ext")+"</worksheet>", 1)
		case styleName:
			return strings.Replace(body, "</styleSheet>", marker("style-ext")+"</styleSheet>", 1)
		case tableFile:
			return strings.Replace(body, "</table>", marker("table-ext")+"</table>", 1)
		case drawingFile:
			return strings.Replace(body, "</wsDr>", `<t:marker xmlns:t="urn:openpyxl-go:test">drawing-ext</t:marker></wsDr>`, 1)
		}
		return body
	})
	// The unknown extension markup must remain valid XML and round-trip through edits.
	reloaded, err := LoadWorkbook(injectedFile)
	must(t, err)
	rs := reloaded.Sheets()[0]
	must(t, rs.SetCell("A1", "Edited"))
	must(t, rs.SetStyle("A1", Style{Bold: true, Pattern: "lightGrid", FillColor: "theme:4"}))
	must(t, rs.AddFormulaRule(FormulaRule{Range: "B2:B3", Formula: "B2>1", FillColor: "indexed:10"}))
	must(t, rs.InsertRows(3, 1))
	finalFile := filepath.Join(t.TempDir(), "final.xlsx")
	must(t, reloaded.Save(finalFile))
	final, err := LoadWorkbook(finalFile)
	must(t, err)
	for file, want := range map[string]string{
		final.bookPath:                         "workbook-ext",
		final.Sheets()[0].file:                 "sheet-ext",
		final.stylePath:                        "style-ext",
		final.Sheets()[0].extras.tableFiles[0]: "table-ext",
		final.Sheets()[0].extras.drawingFile:   "drawing-ext",
	} {
		if !strings.Contains(final.source[file], want) {
			t.Errorf("extension %q missing in %s", want, file)
		}
	}
	checkPython(t, finalFile, `import zipfile
from xml.etree import ElementTree as ET
z=zipfile.ZipFile(sys.argv[1])
for name in z.namelist():
    if name.endswith((".xml",".rels")):
        ET.fromstring(z.read(name))
assert b["Data"].tables["T"].ref=="A1:B4"
assert b["Data"]["A1"].font.b and b["Data"]["A1"].fill.patternType=="lightGrid"
assert b["Data"].conditional_formatting["B2:B4"][0].dxf.fill.fgColor.indexed==10`)
}

func TestPathTintAndFontEffects(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Styles")
	must(t, err)
	v := Style{FontColor: "theme:4@-0.25", Outline: true, Shadow: true, GradientPath: true, GradientLeft: 0.1, GradientRight: 0.3, GradientTop: 0.2, GradientBottom: 0.4, FillColor: "indexed:4@0.5", GradientEnd: "FF0000"}
	must(t, s.SetStyle("A1", v))
	v.GradientRight = 0.7
	v.Outline = false
	must(t, s.SetStyle("A2", v))
	for _, bad := range []Style{{FontColor: "theme:4@NaN"}, {FillColor: "FFFFFF@1.1"}, {GradientTop: 0.5}, {GradientPath: true, GradientLeft: -1, FillColor: "FFFFFF", GradientEnd: "000000"}} {
		if s.SetStyle("A1", bad) == nil {
			t.Fatal(bad)
		}
	}
	file := filepath.Join(t.TempDir(), "styles.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	got, err := loaded.Sheets()[0].Style("A1")
	must(t, err)
	if !got.Outline || !got.Shadow || !got.GradientPath || got.GradientRight != 0.3 || got.FontColor != v.FontColor || got.FillColor != v.FillColor {
		t.Fatal(got)
	}
	must(t, loaded.Sheets()[0].SetStyle("B1", got))
	out := filepath.Join(t.TempDir(), "again.xlsx")
	must(t, loaded.Save(out))
	checkPython(t, out, `a=s["B1"]
assert a.font.shadow and a.font.outline and a.font.color.tint==-0.25
assert a.fill.type=="path" and (a.fill.left,a.fill.right,a.fill.top,a.fill.bottom)==(0.1,0.3,0.2,0.4)
assert a.fill.stop[0].color.tint==0.5
assert s["A2"].fill.right==0.7 and not s["A2"].font.outline`)
}
