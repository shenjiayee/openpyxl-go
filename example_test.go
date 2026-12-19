package openpyxl_test

import (
	"fmt"
	"log"
	"time"

	"github.com/shenjiayee/openpyxl-go"
)

func ExampleOpenReadOnly() {
	book, err := openpyxl.OpenReadOnly("testdata/basic.xlsx", openpyxl.ReadOptions{})
	if err != nil {
		log.Fatal(err)
	}
	defer book.Close()
	err = book.Rows("数据", func(row int, cells []openpyxl.RowCell) error {
		for _, c := range cells {
			fmt.Println(row, c.Column, c.Value)
		}
		return nil
	})
	if err != nil {
		log.Fatal(err)
	}
	// Output:
	// 1 1 你好
	// 1 2 42.5
	// 1 3 true
	// 1 4 =B1*2
	// 3 2 尾行
}

func ExampleNewWorkbook() {
	book := openpyxl.NewWorkbook()
	sheet, err := book.AddSheet("日程")
	if err != nil {
		log.Fatal(err)
	}
	check := func(err error) {
		if err != nil {
			log.Fatal(err)
		}
	}
	check(sheet.SetCell("A1", "交付日期"))
	check(sheet.MergeCells("A1:C1"))
	check(sheet.SetStyle("A1", openpyxl.Style{
		Bold: true, Horizontal: "center", FillColor: "DAE9FF",
	}))
	check(sheet.SetCell("A2", time.Date(2026, 12, 18, 0, 0, 0, 0, time.UTC)))
	check(sheet.SetStyle("A2", openpyxl.Style{NumberFormat: "yyyy-mm-dd"}))
	fmt.Println(sheet.MergedRanges())
	fmt.Println(sheet.Size())
	// Output:
	// [A1:C1]
	// 2 3
}
