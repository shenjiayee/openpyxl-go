package openpyxl

import (
	"bytes"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"testing"
	"time"
)

func checkPython(t *testing.T, file, script string) {
	t.Helper()
	py := os.Getenv("OPENPYXL_PYTHON")
	if py == "" {
		py = filepath.Join(".venv", "Scripts", "python.exe")
		if _, err := os.Stat(py); os.IsNotExist(err) {
			t.Skip("set OPENPYXL_PYTHON to verify")
		}
	}
	if data, err := exec.Command(py, "-B", "-c", "import sys, openpyxl\nb=openpyxl.load_workbook(sys.argv[1])\ns=b.worksheets[0]\n"+script, file).CombinedOutput(); err != nil {
		t.Fatalf("%v %s", err, data)
	}
}

func TestSheetManagement(t *testing.T) {
	b, err := LoadWorkbook("testdata/basic.xlsx")
	must(t, err)
	s, _ := b.Sheet("数据")
	must(t, s.SetComment("A1", Comment{"office", "info"}))
	must(t, s.SetStyle("B1", Style{Bold: true}))
	other, _ := b.Sheet("Empty")
	must(t, other.SetCell("B2", Formula(`='数据'!B1&"数据!B1"`)))
	must(t, b.DefineName("Sales", "'数据'!$B$1"))
	copy, err := b.CopySheet("数据", "Backup")
	must(t, err)
	must(t, copy.SetCell("B1", 81))
	must(t, b.MoveSheet("Backup", 0))
	must(t, b.RenameSheet("数据", "A's data"))
	if b.RenameSheet("Empty", "backup") == nil {
		t.Fatal("duplicate accepted")
	}
	file := filepath.Join(t.TempDir(), "copy.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	if !reflect.DeepEqual(out.SheetNames(), []string{"Backup", "A's data", "Empty"}) {
		t.Fatal(out.SheetNames())
	}
	if out.DefinedNames()["Sales"] != "'A''s data'!$B$1" {
		t.Fatal(out.DefinedNames())
	}
	c, _ := out.Sheets()[2].Cell("B2")
	if c.Value != `='A''s data'!B1&"数据!B1"` {
		t.Fatal(c)
	}
	must(t, out.DeleteSheet("A's data"))
	dst := filepath.Join(t.TempDir(), "removed.xlsx")
	must(t, out.Save(dst))
	checkPython(t, dst, `assert b.sheetnames == ["Backup","Empty"]
assert s["B1"].value==81 and s["B1"].font.bold and s["A1"].comment.text=="info"
assert b["Empty"]["B2"].value == '=#REF!B1&"数据!B1"'
assert b.defined_names["Sales"].attr_text=="#REF!$B$1"`)
}

func TestGridEdits(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("First")
	must(t, s.Append("X", 1, Formula("=B1+$A$1")))
	if s.Append("partial", struct{}{}) == nil {
		t.Fatal("invalid append")
	}
	must(t, s.Append("Y", 2))
	must(t, s.SetComment("A2", Comment{"Author", "data"}))
	must(t, s.SetStyle("B2", Style{Italic: true}))
	must(t, s.InsertRows(2, 2))
	must(t, s.InsertCols(1, 1))
	must(t, s.DeleteCols(1, 1))
	must(t, s.DeleteRows(2, 1))
	must(t, s.MoveRange("A1:C3", 1, 1, true))
	var values []any
	must(t, s.Range("B2:D2", func(ref string, c Cell) error { values = append(values, c.Value); return nil }))
	if !reflect.DeepEqual(values, []any{"X", 1.0, "=C2+$A$1"}) {
		t.Fatal(values)
	}
	style, _ := s.Style("C4")
	if !style.Italic {
		t.Fatal(style)
	}
	n, _ := s.Comment("B4")
	if n.Text != "data" {
		t.Fatal(n)
	}
	if s.MoveRange("A1:B3", -1, 0, true) == nil {
		t.Fatal("out of bounds")
	}
	must(t, s.SetCell("XFD1", true))
	if s.InsertCols(1, 1) == nil {
		t.Fatal("insert overflow")
	}
	c, _ := s.Cell("XFD1")
	if c.Value != true {
		t.Fatal("non-atomic failure")
	}
}

func TestLayoutAndProperties(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Sales")
	must(t, s.SetCell("A1", 42))
	must(t, s.SetStyle("A1", Style{Unlocked: true, FormulaHidden: true}))
	must(t, s.SetRowDimension(1, Dimension{Size: 25}))
	must(t, s.SetColumnDimension(2, Dimension{Size: 19}))
	must(t, s.GroupCols(3, 5, 2, true))
	must(t, s.GroupRows(4, 6, 1, true))
	must(t, s.SetPageSetup(PageSetup{Orientation: "landscape", PaperSize: 9, FitWidth: 1, Header: "&CReport", Footer: "&R&P", Margins: &PageMargins{Left: 0.4, Right: 0.3}, PrintArea: "A1:D10", RowBreaks: []int{8}, ColumnBreaks: []int{2}}))
	must(t, b.ProtectStructure("secret"))
	must(t, s.Protect("secret"))
	must(t, b.SetProperties(Properties{Creator: "Team", Title: "A & B"}))
	must(t, b.SetCustomProperty("Cost", 99))
	must(t, b.SetCustomProperty("Checked", true))
	must(t, b.DefineName("Total", "Sales!$A$1"))
	file := filepath.Join(t.TempDir(), "print.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	sheet := out.Sheets()[0]
	if sheet.RowDimension(1).Size != 25 || !sheet.ColumnDimension(4).Hidden || sheet.PageSetup().PrintArea != "A1:D10" || out.Properties().Title != "A & B" || out.CustomProperties()["Cost"] != 99 {
		t.Fatal(sheet.PageSetup(), out.Properties(), out.CustomProperties())
	}
	checkPython(t, file, `from openpyxl.utils.protection import hash_password
assert s.protection.sheet and s.protection.password==hash_password("secret")
assert b.security.lockStructure and b.security.workbookPassword==hash_password("secret")
assert not s["A1"].protection.locked and s["A1"].protection.hidden
assert s.column_dimensions["B"].width==19 and s.column_dimensions["C"].outlineLevel==2
assert s.row_dimensions[4].hidden and s.row_dimensions[1].height==25
assert s.page_setup.orientation=="landscape" and s.page_setup.fitToWidth==1
assert s.page_margins.left==0.4 and s.oddHeader.center.text=="Report"
assert s.row_breaks.brk[0].id==8 and s.col_breaks.brk[0].id==2
assert "$A$1:$D$10" in s.print_area
assert b.properties.title=="A & B" and b.properties.creator=="Team"
assert b.custom_doc_props["Cost"].value==99 and b.custom_doc_props["Checked"].value is True
assert b.defined_names["Total"].attr_text=="Sales!$A$1"`)
}

func TestWriteOnly(t *testing.T) {
	var out bytes.Buffer
	w := NewWriteOnly(&out)
	if w.Append(1) == nil {
		t.Fatal("missing sheet")
	}
	must(t, w.StartSheet("Data"))
	for i := 1; i <= 2000; i++ {
		must(t, w.Append(i, fmt.Sprint(i)))
	}
	if len(w.current.cells) != 0 {
		t.Fatal("retained row")
	}
	if w.Append("bad", struct{}{}) == nil {
		t.Fatal("invalid input accepted")
	}
	must(t, w.Append(StyledValue{42, Style{Bold: true}}, time.Date(2026, 12, 18, 0, 0, 0, 0, time.UTC)))
	must(t, w.StartSheet("Empty"))
	must(t, w.Close())
	must(t, w.Close())
	if !errors.Is(w.Append(1), io.ErrClosedPipe) {
		t.Fatal("accepted after close")
	}
	file := filepath.Join(t.TempDir(), "stream.xlsx")
	must(t, os.WriteFile(file, out.Bytes(), 0600))
	b, err := LoadWorkbook(file)
	must(t, err)
	c, _ := b.Sheets()[0].Cell("A2001")
	if c.Value != 42.0 {
		t.Fatal(c)
	}
	checkPython(t, file, `assert b.sheetnames==["Data","Empty"] and s.max_row==2001
assert s["B2000"].value=="2000" and s["A2001"].font.bold
assert s["B2001"].value.year==2026`)
}

func TestExternalLinks(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Data")
	i, err := b.AddExternalLink("z-source.xlsx", "Sales")
	must(t, err)
	if i != 1 {
		t.Fatal(i)
	}
	must(t, s.SetCell("A1", Formula("='[1]Sales'!A1")))
	file := filepath.Join(t.TempDir(), "links.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	i, err = out.AddExternalLink("another.xlsx", "Info")
	must(t, err)
	links, err := out.ExternalLinks()
	must(t, err)
	if i != 2 || !reflect.DeepEqual(links, []string{"z-source.xlsx", "another.xlsx"}) {
		t.Fatal(links)
	}
	dst := filepath.Join(t.TempDir(), "linked.xlsx")
	must(t, out.Save(dst))
	checkPython(t, dst, `assert len(b._external_links)==2 and b._external_links[0].file_link.Target=="z-source.xlsx"
assert b._external_links[1].externalBook.sheetNames.sheetName==["Info"]`)
}

func TestStructuralBoundaries(t *testing.T) {
	b := NewWorkbook()
	s, _ := b.AddSheet("Data")
	must(t, s.MergeCells("B2:F8"))
	if s.MoveRange("D3:E5", 0, 9, false) == nil || s.MoveRange("G1", 3, -4, false) == nil {
		t.Fatal("partial merge move accepted")
	}
	must(t, s.SetCell("A10", ArrayFormula{"A10:C15", "=A1:C6"}))
	if s.MoveRange("B11", 0, 10, true) == nil || s.DeleteRows(11, 2) == nil {
		t.Fatal("split array accepted")
	}
	must(t, s.SetCell("A20", DataTableFormula{Range: "A20:B25", Input1: "F1"}))
	must(t, s.InsertRows(1, 2))
	c, _ := s.Cell("A22")
	if c.Value.(DataTableFormula).Range != "A22:B27" {
		t.Fatal(c)
	}
	if rows, _ := s.Size(); rows != 27 {
		t.Fatalf("formula output extends to row 27, got %d", rows)
	}
	must(t, s.Append("id", "value"))
	must(t, s.Append("A", 1))
	must(t, s.AddTable(Table{Name: "ReportData", Range: "A28:B29"}))
	file := filepath.Join(t.TempDir(), "edit.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	sh := out.Sheets()[0]
	must(t, sh.InsertRows(2, 2))
	dst := filepath.Join(t.TempDir(), "more.xlsx")
	must(t, out.Save(dst))
	checkPython(t, dst, `assert s.tables["ReportData"].ref=="A30:B31" and s.tables["ReportData"].autoFilter.ref=="A30:B31"`)
}

func TestViewsAndIteration(t *testing.T) {
	b := NewWorkbook()
	a, _ := b.AddSheet("Archive")
	s, _ := b.AddSheet("O'Brien")
	must(t, a.SetVisibility("veryHidden"))
	if b.ActiveSheet() != s || s.SetVisibility("hidden") == nil || b.DeleteSheet(s.Name()) == nil {
		t.Fatal("invalid active sheet")
	}
	must(t, b.SetActiveSheet(s.Name()))
	must(t, s.SetView(SheetView{ShowGridLines: false, Selection: "B2:C3", Zoom: 130}))
	must(t, s.SetPrintTitles("1:2", "A:B"))
	must(t, s.SetCell("B3", 7))
	must(t, s.IterRows("A2:B3", func(i int, c []Cell) error {
		if len(c) != 2 || i == 3 && c[1].Value != 7.0 {
			t.Fatal(c)
		}
		return nil
	}))
	must(t, s.IterCols("A2:B3", func(i int, c []Cell) error {
		if len(c) != 2 || i == 2 && c[1].Value != 7.0 {
			t.Fatal(c)
		}
		return nil
	}))
	path := filepath.Join(t.TempDir(), "view.xlsx")
	must(t, b.Save(path))
	out, err := LoadWorkbook(path)
	must(t, err)
	if out.ActiveSheet().Name() != s.Name() || out.ActiveSheet().View() != s.View() {
		t.Fatal(out.ActiveSheet().View())
	}
	checkPython(t, path, `assert b.active.title=="O'Brien" and s.sheet_state=="veryHidden"
v=b.active
assert v.sheet_view.zoomScale==130 and not v.sheet_view.showGridLines and v.active_cell=="B2"
assert v.print_title_rows=="$1:$2" and v.print_title_cols=="$A:$B"`)
}
