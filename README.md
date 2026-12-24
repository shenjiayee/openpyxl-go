# openpyxl-go

openpyxl-go 使用 Go 标准库读写 Excel 工作簿（`.xlsx`），以 Python openpyxl 3.1.5 为行为基准。

[开发进度与未测试项目](doc/progress.md) · [中文 API 手册](doc/api.md) · [开发和验证](doc/development.md) · [销售报表示例](examples/report/main.go)

## 运行示例

在项目根目录执行 `go run ./examples/report report.xlsx`。这会创建一份带日期、金额格式、冻结首行、数据验证、批注、条件格式、透视表和柱形图的销售报表。如果目标文件已存在，请换一个文件名。示例源码见 [examples/report/main.go](examples/report/main.go)。

## 读取与另存

```go
package main

import (
    "fmt"
    "log"

    "github.com/shenjiayee/openpyxl-go"
)

func main() {
    book, err := openpyxl.LoadWorkbook("testdata/basic.xlsx")
    if err != nil { log.Fatal(err) }
    sheet, err := book.Sheet("数据")
    if err != nil { log.Fatal(err) }
    cell, err := sheet.Cell("D1")
    if err != nil { log.Fatal(err) }
    fmt.Println(sheet.Name(), cell.DataType, cell.Value) // 数据 f =B1*2
    if err := sheet.SetCell("D2", openpyxl.Formula("=B1*3")); err != nil {
        log.Fatal(err)
    }
    if err := book.Save("result.xlsx"); err != nil { log.Fatal(err) }
}
```

新建工作簿时，先调用 `openpyxl.NewWorkbook()`，再用 `book.AddSheet("数据")` 添加工作表。普通字符串即使以等号开头也按文本写入。数字读取为 `float64`，空单元格的值为 `nil`。

## 单元格与格式

| 需求 | 用法 |
| --- | --- |
| 设置日期 | `sheet.SetCell("A2", time.Now())` |
| 设置累计时长 | `sheet.SetCell("B2", 27*time.Hour)` |
| 设置日期格式 | `sheet.SetStyle("A2", openpyxl.Style{NumberFormat: "yyyy-mm-dd"})` |
| 读取已有样式 | `style, err := sheet.Style("A2")` |
| 合并或取消合并 | `sheet.MergeCells("A1:C1")`、`sheet.UnmergeCells("A1:C1")` |
| 查询合并区域 | `sheet.MergedRanges()` |

上述写操作均返回错误。合并时只保留左上角的值，取消合并不会恢复其他值。修改某一项格式时，先读出原样式，修改后再调用 `SetStyle`。支持常用数字格式、字体、纯色和图案填充、两端及多段渐变、对齐、换行、旋转/缩进、边框、富文本和命名样式。颜色可使用 RRGGBB、AARRGGBB、主题色或索引色。

日期和时间使用 `time.Time`，以 UTC 保存原始钟面时间，精度为毫秒。纯时间用公元 0 年 1 月 1 日表示。累计时长使用 `time.Duration`。自动识别 1900 和 1904 日期系统。

## 逐行只读

```go
func printRows(path string) error {
    book, err := openpyxl.OpenReadOnly(path, openpyxl.ReadOptions{})
    if err != nil { return err }
    defer book.Close()
    return book.Rows("数据", func(row int, cells []openpyxl.RowCell) error {
        for _, c := range cells {
            fmt.Println(row, c.Column, c.Value)
        }
        return nil
    })
}
```

行号和列号从 1 开始。回调只接收文件中实际存储的行和单元格，省略的空行和空列通过坐标识别。返回错误可提前停止。共享字符串和样式表常驻内存，工作表按行解码。完整示例见 [example_test.go](example_test.go)。

## 结构编辑与逐行写入

工作簿支持新建、复制、删除、重命名和排序工作表，设置活动页、可见性和单独的图表页。工作表支持追加、区域遍历、插删行列、移动区域、行高列宽及分组。

使用 `NewWriteOnly(dst)` 大批量导出时，先调用 `StartSheet(name)`，再按顺序 `Append(values...)`。最后检查 `Close()` 的错误以确保 ZIP 已写完。调用者负责关闭底层输出。已输出的行不能回改。

## 报表功能

| 功能 | Go 接口 | 当前范围 |
| --- | --- | --- |
| 表格 | `AddTable`、`Tables` | 唯一文本表头、内置表格样式、筛选按钮 |
| 视图 | `FreezePanes`、`SetAutoFilter` | 指定首个可滚动单元格或筛选范围 |
| 批注和链接 | `SetComment`、`Comment`、`SetHyperlink`、`Hyperlink` | 传统批注、网页、邮件和工作簿内部链接 |
| 数据验证 | `AddDataValidation`、`DataValidations` | 整数、小数、列表、日期、时间、文本长度和自定义公式 |
| 条件格式 | `AddColorScale`、`AddFormulaRule` | 双色渐变、公式规则、数据条、图标集、重复值和排名 |
| 绘图 | `AddChart`、`AddImage`、`Objects` | 十八种图表配置、次坐标轴、系列数据源与绘图区布局，PNG、JPEG 图片和对象提取 |
| 透视表 | `AddPivotTable`、`AddPivotWithOptions`、`PivotTables` | 支持多列分组、行列交叉布局、多度量值、标签筛选、求和、计数、均值和极值，跨页与外部快照、行列小计、布局重建及切片器多选 |
| 数据模型 | `HasDataModel` | 检测与替换 Power Pivot 模型部件。可选的 `SaveWithExcelModel` 依赖 Windows 桌面 Excel，实机运行未测试 |
| 宏文件 | `HasMacros` | 保留原有 VBA 部件，含宏工作簿使用 `.xlsm` 另存，不创建、修改或执行 VBA |

新建透视表会立即写入结果，另存时根据当前源数据重新生成输出和缓存。已从文件载入的透视表按原定义保留，修改源数据后需要在 Excel 中刷新。视图和验证设置由 Excel 应用，Go 的 `SetCell` 不执行数据验证规则。

## 公式、另存与内存

- 用 `openpyxl.Formula("=B1*2")` 写入普通公式。读取共享公式时展开常见的 A1 相对和绝对引用。数组公式使用 `ArrayFormula{Range: "C1:C4", Formula: "=A1:A4*B1:B4"}` 写入区域左上角。支持模拟运算表公式、常见引用平移和公式分词。库不计算公式。
- 要读取文件中的公式缓存，使用 `LoadWithOptions(path, openpyxl.ReadOptions{DataOnly: true})`，也可将相同选项传给 `OpenReadOnly`。没有缓存时返回空值。使用该选项另存会丢失公式。普通模式修改数据时会清除旧的计算链和公式缓存，需由支持计算的客户端重新计算。
- `Save` 只创建新文件，`Write` 接受 `io.Writer`。编辑已有文件时保留原始 ZIP 部件，并更新工作簿、工作表及相关引用。请保留原件，复杂扩展、数字签名和所有 Excel 客户端的显示一致性没有完整验证。带有 OOXML 包签名的文件会拒绝另存。
- `LoadWorkbook` 会在内存中保留原文件解压后的部件和可编辑单元格。大文件只读时推荐 `OpenReadOnly`。可用 `ReadOptions{MaxUncompressedBytes: 128 << 20}` 限制 ZIP 条目声明的解压总大小，默认不限制。这不是进程内存上限。请使用可信来源的工作簿。
- 未经编辑的部件可能仍含共享字符串、外部链接、宏及透视缓存。另存不能用于清除敏感信息。

更多限制、参数和示例见[中文 API 手册](doc/api.md)。

## 许可证

openpyxl-go 采用 [MIT 许可证](LICENSE)，与 Python openpyxl 3.1.5 一致。原始版权声明和许可全文见[上游许可](UPSTREAM-LICENSE.rst)。
