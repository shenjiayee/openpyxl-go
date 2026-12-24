package openpyxl

import (
	"path/filepath"
	"strings"
	"testing"
)

func TestReferenceRewriting(t *testing.T) {
	rowIns := rowShiftMapping("Data", true, 3, 1)
	cases := []struct{ expr, want string }{
		{
			`=SUM(A1:A4,$B$2,B$3,Data!C2,'Data'!D4,'A''s data'!E2,"A1",LOG10(A2),T1[A1],T1[[#Headers],[A1]],[1]Data!A1,'[2]Data'!A2,Data!B:D,Data!2:4)`,
			`=SUM(A1:A5,$B$2,B$4,Data!C2,'Data'!D5,'A''s data'!E2,"A1",LOG10(A2),T1[A1],T1[[#Headers],[A1]],[1]Data!A1,'[2]Data'!A2,Data!B:D,Data!2:5)`,
		},
		{`=Data!A1`, `=Data!A1`},
		{`=Other!A1`, `=Other!A1`},
		{`A1:A2`, `A1:A2`},
	}
	for _, tc := range cases {
		got, err := rewriteFormulaRefs(tc.expr, "Data", rowIns)
		must(t, err)
		if got != tc.want {
			t.Errorf("row shift: got %q want %q", got, tc.want)
		}
	}
	colIns := colShiftMapping("Data", true, 2, 1)
	got, err := rewriteFormulaRefs(`=SUM(A1:C1,$B$2,B:C,2:3,LOG10(B1),A1:B2)`, "Data", colIns)
	must(t, err)
	if got != `=SUM(A1:D1,$C$2,C:D,2:3,LOG10(C1),A1:C2)` {
		t.Fatal(got)
	}
	rowDel := rowShiftMapping("Data", false, 2, 2)
	got, err = rewriteFormulaRefs(`=SUM(A1:A5,B2,C5,D4)`, "Data", rowDel)
	must(t, err)
	if got != `=SUM(A1:A3,#REF!,C3,D2)` {
		t.Fatal(got)
	}
	// Unqualified references are not rewritten in a sheet-less context.
	got, err = rewriteFormulaRefs(`=A4+Data!A4`, "", rowIns)
	must(t, err)
	if got != `=A4+Data!A5` {
		t.Fatal(got)
	}
	// Move updates references inside the moved rectangle and rejects splits.
	move := moveRefMapping("Data", region{position{1, 2}, position{2, 2}}, 1, 1)
	got, err = rewriteFormulaRefs(`=B1+SUM(B1:B2,A1)`, "Data", move)
	must(t, err)
	if got != `=C2+SUM(C2:C3,A1)` {
		t.Fatal(got)
	}
	if _, err := rewriteFormulaRefs(`=SUM(B1:C1)`, "Data", move); err == nil {
		t.Fatal("split reference accepted")
	}
}

func TestRowColEditUpdatesReferences(t *testing.T) {
	b := NewWorkbook()
	sh, err := b.AddSheet("Calc")
	must(t, err)
	for ref, v := range map[string]any{
		"A1": "Name", "B1": "Qty", "A2": "x", "B2": 1, "A3": "y", "B3": 2, "A4": "z", "B4": 3,
		"C2": Formula(`=SUM(B$2:B$4)+$B$2+LOG10(B2)`),
		"C3": Formula(`=B3*2`),
	} {
		must(t, sh.SetCell(ref, v))
	}
	other, err := b.AddSheet("Other")
	must(t, err)
	must(t, other.SetCell("A1", Formula(`=Calc!B2+'Calc'!B$3+SUM(Calc!B2:B4)`)))
	must(t, other.SetCell("A2", Formula(`="B2"&Calc!B2&[1]Calc!B4`)))
	must(t, b.DefineName("DataSum", "SUM(Calc!B2:B4)"))
	must(t, sh.AddTable(Table{Name: "CalcTable", Range: "A1:B4"}))
	must(t, sh.AddFormulaRule(FormulaRule{Range: "B2:B4", Formula: "B4>1", FillColor: "FF0000"}))
	must(t, sh.AddColorScale(ColorScale{"B2:B4", "FF0000", "00FF00"}))
	must(t, sh.AddDataValidation(DataValidation{Range: "B2:B4", Type: "custom", Formula1: "B3>0"}))
	must(t, sh.SetHyperlink("D1", "#Calc!B3"))
	must(t, sh.AddChart("F1", Chart{Type: "column", Categories: "A2:A4", Values: "B2:B4"}))

	must(t, sh.InsertRows(3, 1))
	check := func(sheet *Worksheet, ref string, want any) {
		t.Helper()
		c, err := sheet.Cell(ref)
		must(t, err)
		if c.Value != want {
			t.Fatalf("%s!%s: got %v, want %v", sheet.name, ref, c.Value, want)
		}
	}
	check(sh, "C2", `=SUM(B$2:B$5)+$B$2+LOG10(B2)`)
	check(sh, "C4", `=B4*2`)
	check(other, "A1", `=Calc!B2+'Calc'!B$4+SUM(Calc!B2:B5)`)
	check(other, "A2", `="B2"&Calc!B2&[1]Calc!B4`)
	if b.DefinedNames()["DataSum"] != "SUM(Calc!B2:B5)" {
		t.Fatal(b.DefinedNames())
	}
	if got := sh.extras.rules[0]; got.Range != "B2:B5" || got.Formula != "B5>1" {
		t.Fatalf("rule %+v", got)
	}
	if got := sh.extras.scales[0].Range; got != "B2:B5" {
		t.Fatal(got)
	}
	if got := sh.extras.validations[0]; got.Range != "B2:B5" || got.Formula1 != "B4>0" {
		t.Fatalf("validation %+v", got)
	}
	if link, _ := sh.Hyperlink("D1"); link != "#Calc!B4" {
		t.Fatal(link)
	}
	if sh.extras.tables[0].Range != "A1:B5" {
		t.Fatal(sh.extras.tables[0].Range)
	}
	objects, err := sh.Objects()
	must(t, err)
	chart := string(objects[0].Data)
	if !strings.Contains(chart, "$A$2:$A$5") || !strings.Contains(chart, "$B$2:$B$5") {
		t.Fatal(chart)
	}
	file := filepath.Join(t.TempDir(), "refs.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `c=b["Calc"]
assert c["C2"].value=="=SUM(B$2:B$5)+$B$2+LOG10(B2)"
assert b["Other"]["A1"].value=="=Calc!B2+'Calc'!B$4+SUM(Calc!B2:B5)"
assert b["Other"]["A2"].value=='="B2"&Calc!B2&[1]Calc!B4'
assert b.defined_names["DataSum"].attr_text=="SUM(Calc!B2:B5)"
assert c.tables["CalcTable"].ref=="A1:B5"
assert c.data_validations.dataValidation[0].sqref=="B2:B5" and c.data_validations.dataValidation[0].formula1=="B4>0"
assert c["D1"].hyperlink.location=="Calc!B4"
chart=c._charts[0]
assert chart.series[0].val.numRef.f=="'Calc'!$B$2:$B$5"
assert chart.series[0].cat.strRef.f=="'Calc'!$A$2:$A$5"
rules=c.conditional_formatting["B2:B5"]
assert any(r.formula==["B5>1"] for r in rules)`)

	must(t, sh.DeleteRows(3, 1))
	check(sh, "C2", `=SUM(B$2:B$4)+$B$2+LOG10(B2)`)
	check(sh, "C3", `=B3*2`)
	check(other, "A1", `=Calc!B2+'Calc'!B$3+SUM(Calc!B2:B4)`)
	check(other, "A2", `="B2"&Calc!B2&[1]Calc!B4`)
	if got := sh.extras.rules[0]; got.Range != "B2:B4" || got.Formula != "B4>1" {
		t.Fatalf("rule after delete %+v", got)
	}
	if got := sh.extras.validations[0]; got.Range != "B2:B4" || got.Formula1 != "B3>0" {
		t.Fatalf("validation after delete %+v", got)
	}
	if got := sh.extras.tables[0].Range; got != "A1:B4" {
		t.Fatal(got)
	}
	if got := b.DefinedNames()["DataSum"]; got != "SUM(Calc!B2:B4)" {
		t.Fatal(got)
	}
}

func TestColEditAndStructuredReferences(t *testing.T) {
	b := NewWorkbook()
	sh, err := b.AddSheet("Calc")
	must(t, err)
	for ref, v := range map[string]any{
		"A1": "Name", "B1": "Qty", "C1": "Price",
		"A2": "a", "B2": 1, "C2": 2,
		"A3": "b", "B3": 3, "C3": 4,
		"D2": Formula(`=SUM(B2:C2)`),
		"D3": Formula(`=SUM(CalcTable[Qty])+SUM(B:C)+LOG10(B3)`),
	} {
		must(t, sh.SetCell(ref, v))
	}
	must(t, sh.AddTable(Table{Name: "CalcTable", Range: "A1:C3"}))
	// Inserting inside a table would add a blank header column and is rejected.
	if err := sh.InsertCols(2, 1); err == nil {
		t.Fatal("blank table column accepted")
	}
	must(t, sh.InsertCols(1, 1))
	check := func(ref string, want any) {
		t.Helper()
		c, err := sh.Cell(ref)
		must(t, err)
		if c.Value != want {
			t.Fatalf("%s: got %v, want %v", ref, c.Value, want)
		}
	}
	check("E2", `=SUM(C2:D2)`)
	check("E3", `=SUM(CalcTable[Qty])+SUM(C:D)+LOG10(C3)`)
	if sh.extras.tables[0].Range != "B1:D3" {
		t.Fatal(sh.extras.tables[0].Range)
	}
	file := filepath.Join(t.TempDir(), "cols.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `c=b["Calc"]
assert c["E2"].value=="=SUM(C2:D2)"
assert c["E3"].value=="=SUM(CalcTable[Qty])+SUM(C:D)+LOG10(C3)"
assert c.tables["CalcTable"].ref=="B1:D3" and c.tables["CalcTable"].autoFilter.ref=="B1:D3"`)
}

func TestMoveRangeUpdatesCrossReferences(t *testing.T) {
	b := NewWorkbook()
	sh, err := b.AddSheet("Sheet1")
	must(t, err)
	for ref, v := range map[string]any{
		"A1": 10, "B1": 1, "B2": 2, "A2": 20,
		"C1": Formula(`=B2+A1`),
	} {
		must(t, sh.SetCell(ref, v))
	}
	other, err := b.AddSheet("Other")
	must(t, err)
	must(t, other.SetCell("A1", Formula(`=Sheet1!B2*2`)))
	must(t, sh.AddFormulaRule(FormulaRule{Range: "B1:B2", Formula: "B1>0", FillColor: "FF0000"}))
	must(t, sh.AddDataValidation(DataValidation{Range: "B1:B2", Type: "custom", Formula1: "B1>0"}))
	must(t, sh.SetHyperlink("D1", "#Sheet1!B2"))
	must(t, sh.AddChart("F1", Chart{Type: "column", Categories: "A1:A2", Values: "B1:B2"}))
	must(t, sh.MoveRange("B1:B2", 1, 1, false))
	c, _ := sh.Cell("C1")
	if c.Value != `=C3+A1` {
		t.Fatal(c.Value)
	}
	if c, _ := sh.Cell("C2"); c.Value != 1.0 {
		t.Fatal(c)
	}
	if c, _ := sh.Cell("C3"); c.Value != 2.0 {
		t.Fatal(c)
	}
	if c, _ := other.Cell("A1"); c.Value != `=Sheet1!C3*2` {
		t.Fatal(c.Value)
	}
	if got := sh.extras.rules[0]; got.Range != "C2:C3" || got.Formula != "C2>0" {
		t.Fatalf("rule %+v", got)
	}
	if got := sh.extras.validations[0]; got.Range != "C2:C3" || got.Formula1 != "C2>0" {
		t.Fatalf("validation %+v", got)
	}
	if link, _ := sh.Hyperlink("D1"); link != "#Sheet1!C3" {
		t.Fatal(link)
	}
	objects, _ := sh.Objects()
	if chart := string(objects[0].Data); !strings.Contains(chart, "$C$2:$C$3") || !strings.Contains(chart, "$A$1:$A$2") {
		t.Fatal(chart)
	}
	file := filepath.Join(t.TempDir(), "moved.xlsx")
	must(t, b.Save(file))
	checkPython(t, file, `s=b["Sheet1"]
assert s["C1"].value=="=C3+A1"
assert b["Other"]["A1"].value=="=Sheet1!C3*2"
assert s["D1"].hyperlink.location=="Sheet1!C3"
chart=s._charts[0]
assert chart.series[0].val.numRef.f=="'Sheet1'!$C$2:$C$3"
assert chart.series[0].cat.strRef.f=="'Sheet1'!$A$1:$A$2"
assert s.conditional_formatting["C2:C3"][0].formula==["C2>0"]
assert s.data_validations.dataValidation[0].sqref=="C2:C3"`)
}

func TestMoveRangeSplitRejected(t *testing.T) {
	b := NewWorkbook()
	sh, err := b.AddSheet("Sheet1")
	must(t, err)
	must(t, sh.SetCell("B1", 1))
	must(t, sh.SetCell("B2", 2))
	must(t, sh.AddFormulaRule(FormulaRule{Range: "B1:B2", Formula: "B1>0", FillColor: "FF0000"}))
	must(t, sh.AddChart("D1", Chart{Type: "column", Categories: "B1:B2", Values: "B1:B2"}))
	// The chart range straddles the moved rectangle: the move must not touch B1.
	if err := sh.MoveRange("B1", 1, 0, false); err == nil {
		t.Fatal("split reference move accepted")
	}
	if c, _ := sh.Cell("B1"); c.Value != 1.0 {
		t.Fatal("cell changed after rejected move")
	}
	if got := sh.extras.rules[0].Range; got != "B1:B2" {
		t.Fatal(got)
	}
}

func TestMoveRangeLoadedAndTranslate(t *testing.T) {
	b := NewWorkbook()
	sh, _ := b.AddSheet("Calc")
	for ref, v := range map[string]any{"A1": 1, "A2": Formula(`=A1+$A$1+1`), "B2": Formula(`=A2*2`)} {
		must(t, sh.SetCell(ref, v))
	}
	other, _ := b.AddSheet("Other")
	must(t, other.SetCell("A1", Formula(`=Calc!A2`)))
	file := filepath.Join(t.TempDir(), "before.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	ls, _ := loaded.Sheet("Calc")
	must(t, ls.MoveRange("A2", 1, 0, true))
	c, _ := ls.Cell("A3")
	if c.Value != `=A2+$A$1+1` {
		t.Fatal(c.Value)
	}
	c, _ = ls.Cell("B2")
	if c.Value != `=A3*2` {
		t.Fatal(c.Value)
	}
	lo, _ := loaded.Sheet("Other")
	c, _ = lo.Cell("A1")
	if c.Value != `=Calc!A3` {
		t.Fatal(c.Value)
	}
}

func TestDeleteRowsShrinksLoadedTableAndRules(t *testing.T) {
	b := NewWorkbook()
	sh, _ := b.AddSheet("Sales")
	for ref, v := range map[string]any{
		"A1": "Item", "B1": "Qty",
		"A2": "a", "B2": 1,
		"A3": "b", "B3": 2,
		"A4": "c", "B4": 3,
	} {
		must(t, sh.SetCell(ref, v))
	}
	must(t, sh.AddTable(Table{Name: "Items", Range: "A1:B4"}))
	must(t, sh.AddFormulaRule(FormulaRule{Range: "B2:B4", Formula: "B3>0", FillColor: "FF0000"}))
	must(t, sh.AddDataValidation(DataValidation{Range: "B2:B4", Type: "custom", Formula1: "B3>0"}))
	file := filepath.Join(t.TempDir(), "table.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	ls, _ := loaded.Sheet("Sales")
	must(t, ls.DeleteRows(4, 1))
	file2 := filepath.Join(t.TempDir(), "table2.xlsx")
	must(t, loaded.Save(file2))
	checkPython(t, file2, `s=b["Sales"]
assert s.tables["Items"].ref=="A1:B3" and s.tables["Items"].autoFilter.ref=="A1:B3"
rules=s.conditional_formatting["B2:B3"]
assert rules[0].formula==["B3>0"]
assert s.data_validations.dataValidation[0].sqref=="B2:B3" and s.data_validations.dataValidation[0].formula1=="B3>0"`)
}

func TestLoadedChartReferencesUpdated(t *testing.T) {
	b := NewWorkbook()
	sh, _ := b.AddSheet("Calc")
	for ref, v := range map[string]any{
		"A1": "Name", "B1": "Qty", "A2": "x", "B2": 1, "A3": "y", "B3": 2, "A4": "z", "B4": 3,
	} {
		must(t, sh.SetCell(ref, v))
	}
	must(t, sh.AddChart("F1", Chart{Type: "column", Categories: "A2:A4", Values: "B2:B4"}))
	file := filepath.Join(t.TempDir(), "chart.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	ls, _ := loaded.Sheet("Calc")
	must(t, ls.InsertRows(3, 1))
	file2 := filepath.Join(t.TempDir(), "chart2.xlsx")
	must(t, loaded.Save(file2))
	checkPython(t, file2, `chart=b["Calc"]._charts[0]
assert chart.series[0].val.numRef.f=="'Calc'!$B$2:$B$5"
assert chart.series[0].cat.strRef.f=="'Calc'!$A$2:$A$5"`)
}

func TestDeleteDropsCollapsedRules(t *testing.T) {
	b := NewWorkbook()
	sh, _ := b.AddSheet("Data")
	must(t, sh.SetCell("A1", "head"))
	must(t, sh.SetCell("A2", "old"))
	must(t, sh.AddFormulaRule(FormulaRule{Range: "A2", Formula: "A2>0", FillColor: "FF0000"}))
	must(t, sh.AddColorScale(ColorScale{"A2", "FF0000", "00FF00"}))
	must(t, sh.AddDataValidation(DataValidation{Range: "A2", Type: "custom", Formula1: "A2>0"}))
	file := filepath.Join(t.TempDir(), "drop.xlsx")
	must(t, b.Save(file))
	loaded, err := LoadWorkbook(file)
	must(t, err)
	ls, _ := loaded.Sheet("Data")
	must(t, ls.DeleteRows(2, 1))
	file2 := filepath.Join(t.TempDir(), "drop2.xlsx")
	must(t, loaded.Save(file2))
	checkPython(t, file2, `s=b["Data"]
assert len(s.conditional_formatting)==0
assert len(s.data_validations.dataValidation)==0
assert s["A1"].value=="head"`)
}
