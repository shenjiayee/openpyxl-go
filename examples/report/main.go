// Command report builds a sales workbook from a small in-memory data set.
// report 命令使用内存中的小型数据集生成销售工作簿。
package main

import (
	"fmt"
	"log"
	"os"
	"time"

	"github.com/shenjiayee/openpyxl-go"
)

func main() {
	file := "report.xlsx"
	if len(os.Args) > 1 {
		file = os.Args[1]
	}
	if err := build(file); err != nil {
		log.Fatal(err)
	}
	fmt.Println(file)
}

func build(file string) error {
	book := openpyxl.NewWorkbook()
	sheet, err := book.AddSheet("销售")
	if err != nil {
		return err
	}
	records := [][]any{
		{"区域", "销售额", "日期"},
		{"华东", 12500, time.Date(2026, 12, 1, 0, 0, 0, 0, time.UTC)},
		{"华南", 9200, time.Date(2026, 12, 2, 0, 0, 0, 0, time.UTC)},
		{"华东", 8500, time.Date(2026, 12, 3, 0, 0, 0, 0, time.UTC)},
		{"华北", 16000, time.Date(2026, 12, 4, 0, 0, 0, 0, time.UTC)},
	}
	for i, row := range records {
		for j, value := range row {
			ref := fmt.Sprintf("%c%d", 'A'+j, i+1)
			if err := sheet.SetCell(ref, value); err != nil {
				return err
			}
			if i > 0 && j > 0 {
				format := "#,##0.00"
				if j == 2 {
					format = "yyyy-mm-dd"
				}
				if err := sheet.SetStyle(ref, openpyxl.Style{NumberFormat: format}); err != nil {
					return err
				}
			}
		}
	}
	if err := sheet.AddTable(openpyxl.Table{Name: "Sales", Range: "A1:C5"}); err != nil {
		return err
	}
	if err := sheet.FreezePanes("A2"); err != nil {
		return err
	}
	if err := sheet.AddDataValidation(openpyxl.DataValidation{
		Range: "B2:B5", Type: "decimal", Operator: "greaterThanOrEqual", Formula1: "0", ShowError: true, Error: "销售额不能为负数",
	}); err != nil {
		return err
	}
	if err := sheet.AddFormulaRule(openpyxl.FormulaRule{Range: "B2:B5", Formula: "B2<10000", FillColor: "FFF1C7"}); err != nil {
		return err
	}
	if err := sheet.SetComment("B1", openpyxl.Comment{Author: "销售部", Text: "金额单位为人民币元"}); err != nil {
		return err
	}
	if err := sheet.AddPivotTable(openpyxl.PivotTable{Name: "RegionSales", Source: "A1:B5", Destination: "E1"}); err != nil {
		return err
	}
	if err := sheet.AddChart("A8", openpyxl.Chart{Type: "column", Title: "各区域销售额", Categories: "E2:E4", Values: "F2:F4"}); err != nil {
		return err
	}
	return book.Save(file)
}
