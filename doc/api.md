# openpyxl-go 中文 API 手册

在项目根目录运行 `go doc -all .` 查看完整签名和字段。所有返回 `error` 的调用都需要检查错误。下文的 `book` 指 `*Workbook`，`sheet` 指 `*Worksheet`。坐标采用 A1 格式，行、列从 1 开始，工作表索引从 0 开始。

## 选择读写方式

| 操作 | 接口与行为 |
| --- | --- |
| 新建 | `NewWorkbook()` 返回空工作簿。先用 `AddSheet(name)` 创建数据页。 |
| 编辑 | `LoadWorkbook(path)` 或 `LoadWithOptions(path, ReadOptions{...})`。文件在载入后关闭，工作簿在内存中保留可编辑数据和原始文件部件。 |
| 限制输入 | `ReadOptions.MaxUncompressedBytes` 限制 ZIP 条目声明的解压总大小，0 表示不限。仍需使用可信来源。 |
| 获取缓存 | `ReadOptions.DataOnly` 读取公式缓存，无缓存时值为空。用此模式另存将丢失公式。 |
| 另存 | `Save(path)` 使用排他创建，已有文件会返回错误。含宏工作簿可用 `HasMacros()` 检查，需另存为 `.xlsm`。 |
| 写入流 | `Write(dst)` 输出至 `io.Writer`，调用者负责关闭目标。 |
| 日期系统 | `Date1904()` 查询，`SetDate1904(true)` 切换为 1904 系统。已解析的日期保持原时刻。 |

### 只读模式

`OpenReadOnly(path, options)` 返回 `ReadOnlyWorkbook`。用 `SheetNames()` 获取页名，`Rows(name, visit)` 按文件顺序回调。每个 `RowCell` 含列号、单元格、样式和富文本片段。空行或空列可能在文件中省略。回调返回错误即停止，再次调用会重新扫描。最后调用 `Close()`。图表页没有单元格，不能调用 `Rows`。

### 只写模式

`NewWriteOnly(dst)` 返回 `WriteOnlyWorkbook`。每次 `StartSheet(name)` 结束上一页。通过 `Append(values...)` 按顺序写行，`StyledValue` 为单元格指定样式。调用 `Close()` 写完 ZIP 目录后才能读取结果。已写入的行不能回改，写入失败时应丢弃不完整的输出。下面的函数可在已导入 `io` 和本项目的 Go 文件中使用。

```go
func export(dst io.Writer) error {
    w := openpyxl.NewWriteOnly(dst)
    if err := w.StartSheet("销售"); err != nil { return err }
    title := openpyxl.StyledValue{
        Value: "地区", Style: openpyxl.Style{Bold: true},
    }
    if err := w.Append(title, "金额"); err != nil { return err }
    if err := w.Append("华东", 21000); err != nil { return err }
    return w.Close()
}
```

普通工作簿支持只读状态下并发导出。编辑同一工作簿时请由调用方同步。不要在扫描或写入过程中并发关闭流。

## 管理工作表

| 接口 | 行为 |
| --- | --- |
| `Sheets()`、`SheetNames()`、`Sheet(name)`、`SheetIndex(name)` | 获取工作表、页名和位置。查找不区分大小写。返回的工作表指针仍指向原工作簿。 |
| `AddSheet(name)`、`RenameSheet(old, name)` | 名称最长 31 个字符。重命名会改写常规跨表公式、定义名称与支持的图表引用。 |
| `MoveSheet(name, index)` | 移到指定的最终位置。 |
| `CopySheet(source, name)` | 在本工作簿内复制单元格、样式、合并区域、尺寸、批注、超链接和基本页面设置。表格、透视表与绘图不随副本复制。 |
| `DeleteSheet(name)` | 删除工作表，保留至少一个可见页。指向删除页的普通公式引用变为 `#REF!`。另存时清除该页独占的关联部件。 |
| `ActiveSheet()`、`SetActiveSheet(name)` | 获取或指定活动页。空工作簿返回 nil。 |
| `Name()`、`Visibility()`、`SetVisibility(state)` | 查询页名，查看或设置 `visible`、`hidden`、`veryHidden`。 |
| `AddChartSheet(name, source, chart)`、`IsChartSheet()` | 从数据页创建独立图表页。工作表列表包括图表页，处理网格前可据此跳过。 |

## 单元格、范围和结构编辑

- `Cell(ref)` 返回 `Cell{DataType, Value}`。数字为 `float64`，空白为 `nil`，文本为 `string`，布尔为 `bool`。类型代码分别为 `n`、`n`、`s`、`b`。日期为 `d`，公式为 `f`，Excel 错误值为 `e`。
- `SetCell(ref, value)` 可写入 nil、int、float64、bool、string、time.Time、time.Duration 和下述公式类型。普通字符串以等号开头时仍是文本。日期无时区，保留原钟面时间至毫秒。纯时间以公元 0 年 1 月 1 日表示。
- `Size()` 返回最后占用的行、列，包含合并和区域公式的范围。空表为 (0, 0)。`Append(values...)` 在末尾追加一行。
- `Range("B2:D8", visit)` 逐格回调坐标和值。`IterRows` 和 `IterCols` 在指定矩形内按行或列回调一组 `Cell`，包含空白位置，回调返回错误可提前终止。
- `InsertRows(at, count)`、`InsertCols(at, count)` 从指定位置前插入。`DeleteRows`、`DeleteCols` 从指定位置起删除。编辑会同步改写公式、定义名称、超链接、数据验证、条件格式、图表和已载入透视缓存中的单元格引用及区域；删除后失效的公式引用变为 `#REF!`，完全失效的条件格式、颜色刻度和验证规则会被移除，表格范围随插删自动扩展或收缩。在表格内部插入列会增加无表头列，因此返回错误。
- `MoveRange(ref, rows, cols, translate)` 支持正负偏移，覆盖目标区域。传入 true 平移被移动公式里的相对引用；区域外指向被移动单元格的公式、定义名称、条件格式、数据验证、超链接和图表引用同步平移，跨越移动区域边界的引用返回错误。行列编辑不会自动修复外部工作簿中的引用，已载入文件中的透视表仍由客户端刷新。
- `MergeCells(ref)` 仅保留左上角的值，`MergedRanges()` 返回范围列表，`UnmergeCells(ref)` 不会恢复已清除的值。

## 公式与工作簿引用

普通公式使用 `Formula("=SUM(B2:B5)")`。数组公式用 `ArrayFormula{Range: "C1:C4", Formula: "=A1:A4*B1:B4"}`。模拟运算表公式用 `DataTableFormula{Range: "D2:D5", Input1: "B1"}`。区域公式写在左上角。普通公式读取后为带等号的字符串。共享公式会转换为各个单元格对应的表达式。

`TokenizeFormula(expr)` 返回保留空白的 `FormulaToken` 列表，`TranslateFormula(expr, from, to)` 平移常见的 A1 引用。公式工具不提供求值或完整 Excel 语法检查。

`DefineName(name, expression)` 设置全局名称，`DefinedNames()` 返回副本。`AddExternalLink(target, sheets...)` 返回从 1 开始的链接索引，公式示例为 `='[1]Sales'!A1`。`ExternalLinks()` 按索引顺序返回目标。库不会访问链接指向的文件。

## 格式、批注、视图与打印

| 接口 | 设置 |
| --- | --- |
| `Style(ref)`、`SetStyle(ref, style)` | 读取并替换整套 `Style`。可设置字体、数字格式、对齐、填充、渐变、边框和保护。颜色使用 RRGGBB、AARRGGBB、`theme:4` 主题索引或 `indexed:4` 索引色。颜色可追加 -1 到 1 的明暗值，例如 `theme:4@-0.25`。字体轮廓和阴影分别使用 `Outline` 和 `Shadow`。路径渐变设置 `GradientPath: true`，四边偏移 `GradientLeft`、`GradientRight`、`GradientTop`、`GradientBottom` 各取 0 到 1，角度须为零。渐变用 `FillColor`、`GradientEnd`、`GradientAngle`，或 `GradientStops` 指定多段及任意位置色标。`Pattern` 设置图案填充类型，`BackgroundColor` 设置图案背景色。字体支持 `VertAlign`（上/下标）、`FontFamily`、`FontCharset`；对齐支持 `TextRotation`、`ShrinkToFit`、`Indent`。边框使用 `Border`。 |
| `AddNamedStyle(name, style)`、`NamedStyles()`、`SetNamedStyle(ref, name)` | 在工作簿中注册和查询命名样式，在工作表中应用。 |
| `SetRichText(ref, runs...)`、`RichText(ref)` | 写入或读取 `TextRun`。普通 `Cell` 仍返回拼接的文本。 |
| `SetComment`、`Comment` | 写入和读取传统批注，包含作者与文本。 |
| `SetHyperlink`、`Hyperlink` | 支持 HTTP(S)、mailto 和以 # 开头的内部地址。 |
| `SetRowDimension`、`RowDimension`、`SetColumnDimension`、`ColumnDimension` | `Dimension.Size` 行高单位为磅，列宽单位为 Excel 字符宽度。`Hidden` 控制隐藏。 |
| `GroupRows`、`GroupCols` | 依次传入起始位置、结束位置、0 至 7 的大纲级别和是否隐藏。 |
| `View()`、`SetView(v)` | `SheetView` 控制网格线、选区和缩放比例。 |
| `FreezePanes(ref)`、`SetAutoFilter(ref)` | 冻结位置为首个可滚动单元格，A1 取消冻结。筛选范围包含表头。 |
| `PageSetup()`、`SetPageSetup(p)` | 支持方向、纸张代码、缩放、打印区域、页眉页脚、手动分页和以英寸计的 `PageMargins`。 |
| `SetPrintTitles("1:2", "A:B")` | 重复打印第 1、2 行和 A、B 列，空字符串表示清除对应设置。 |

## 报表与数据规则

- `AddTable(Table{...})` 创建带筛选的 Excel 表格。表头必须是唯一且非空的文本。用 `Tables()` 查询。`DeleteTable(name)` 删除表格定义，保留单元格。
- `AddDataValidation(DataValidation{...})` 支持 whole、decimal、list、date、time、textLength 和 custom。列表常量示例为 `"A,B"`，公式不要带前导等号。`DataValidations()` 查询规则。用从零开始的索引调用 `SetDataValidation(index, rule)` 或 `DeleteDataValidation(index)`。可设置 `Prompt`、`PromptTitle`、`ShowInput`、`ErrorTitle`、`ErrorStyle` 和 `HideDropdown`。替换会重建该条规则，未修改规则的原始 XML 会保留。
- `ConditionalFormats()` 按文档顺序列出标准条件格式的区域、类型、优先级和规则 XML。`ClearConditionalFormatting(ref)` 清除完整区域匹配的所有规则，忽略大小写和绝对引用符号，保留仅部分重叠的区域。Go 写入时不会自动执行规则。
- `AddColorScale`、`AddFormulaRule` 接受 `ColorScale` 和 `FormulaRule`。`AddDataBar(ref, color)`、`AddIconSet(ref, "3Arrows")`、`AddDuplicateRule(ref, color)`、`AddRankRule(ref, color, rank, bottom)` 分别设置数据条、图标、重复值和排名。
- `AddChart(anchor, Chart{...})` 支持 column、bar、line、area、pie、doughnut、scatter、radar，以及 column3D、bar3D、line3D、area3D、pie3D、surface、surface3D、stock、bubble、ofPie。气泡图使用 `BubbleSizes` 为每个系列指定等长的大小区域。多系列用 `[]ChartSeries` 指定名称和数值区域。柱形、面积和折线可以组合。类别和数值必须是同一数据表中等长的单列范围。
- `SetChartTitle(index, title)` 单独修改图表标题。`SetChartAxis(index, "x"|"y"|"y2"|"z", ChartAxis{...})` 替换类别/首个数值轴、数值轴、次值轴或系列轴的标题、数字格式、`Min`/`Max`（`nil` 表示自动）、主次单位、对数底、主网格线和 `Hidden`。`SetChartSeriesName`、`SetChartSeriesColor`、`SetChartSeriesLabels`、`SetChartSeriesMarker`、`SetChartSeriesSmooth` 按 `idx` 修改单个系列；颜色使用 RRGGBB 或 AARRGGBB，标记和信号平滑仅适用于折线、散点、雷达等对应图表类型。
- `AddImage(anchor, data)` 嵌入 PNG 或 JPEG。`Objects()` 返回 `EmbeddedObject`，可读取类型、锚点、名称、像素宽高、图表 XML 和图片原始字节。`SetObjectAnchor(index, ref)`、`SetObjectSize(index, width, height)`、`SetObjectName(index, name)` 修改单单元格锚点或绝对锚点对象的绘图属性；双单元格锚点不支持移动或缩放。`DeleteObject(index)`、`ReplaceImage(index, anchor, data)`、`ReplaceChart(index, anchor, chart)` 使用 `Objects()` 的零基索引。替换后的对象排到绘图顺序末尾，连续编辑时需重新确认索引。这些单元格相关操作仅适用于普通工作表，图表页使用绝对锚点且无网格。
- `DeleteComment(ref)` 和 `DeleteHyperlink(ref)` 删除指定单元格的传统批注和链接，保留单元格值。
- `AddPivotTable(PivotTable{...})` 根据相邻的文本列与数字列分组求和，默认以最后一列为数值字段、其余文本列为行字段。`AddPivotWithOptions` 使用 `PivotOptions` 指定 sum、count、average、min、max、countNums、product、var、varp、stdDev、stdDevp。`Rows` 和 `Columns` 选择文本维度字段并决定行/列布局；两者均为 nil 时所有文本维度作为行字段，显式 `Columns` 而 `Rows` 为 nil 时其余文本维度作为行字段。`Measures`（`[]PivotMeasure`）可列出一个或多个数值字段及其聚合方式和显示名称，同一字段可多次出现。未选作度量值的数值列仍保存在缓存中，但不能用作行、列或筛选字段。`Filters` 为每个字段匹配一个标签，`Include` 可匹配多个标签。带列字段的输出使用两行表头，行字段与列字段组合交叉处无数据时留空。`PivotTables()` 返回 `PivotInfo`。`DeletePivotTable(name)` 删除透视表定义并清理独占缓存，保留已写入的结果单元格。已载入文件中的原有透视表需在 Excel 中刷新。
- `AddSlicer(Slicer{...})` 在工作表上添加绑定透视表维度字段的切片器，`Name` 默认 `Slicer_<字段>`，`Caption` 默认字段名，`ColumnCount` 默认 1。`Style` 引用样式名，例如 `SlicerStyleLight2`。新建透视表时通过 `PivotOptions.Include` 指定多选标签，绑定切片器会沿用同一筛选条件。`Selected` 是查询结果，添加切片器时应留空。`Slicers()` 返回已载入和待写入的切片器，`DeleteSlicer(name)` 删除切片器并清理其独占的切片器部件和缓存。`HasDataModel()` 检测包中是否包含 Power Pivot 数据模型部件；默认保留这些部件。模型导出要求见下文。

## 文档属性与保护

`Properties()`、`SetProperties` 读取或替换核心文档属性。`CustomProperties()`、`SetCustomProperty` 处理文本、32 位整数、布尔、有限浮点数和时间。

`ProtectStructure`、`UnprotectStructure` 设置或清除工作簿结构保护。`Protect`、`Unprotect` 设置或清除工作表编辑限制。`Style.Unlocked` 和 `Style.FormulaHidden` 控制受保护工作表内的单元格行为。传统编辑保护不加密文件。宏仅按原始部件保留，不创建或执行 VBA。

## 图表布局、透视表与切片器

- 柱形、折线和面积图可用 `Chart.SecondarySeries: []int{1}` 将第二个系列放到右侧坐标轴，`SecondaryAxisTitle` 设置标题。若提供 `Values`，它占用索引 0。至少保留一个主轴系列。
- `SetChartLayout(index, x, y, width, height)` 使用相对于整个图表的比例，矩形须落在 0 到 1 之间。`SetChartSeriesData(index, series, sheet, categories, values, sizes)` 替换等长单列数据源，气泡图传入大小区域，其他图表将 sizes 设为 `""`。
- `PivotOptions.ColumnSubtotals` 要求至少两个列字段。小计按各层原始记录聚合。`PivotLayout(name)` 读取行列、度量和筛选配置，`SetPivotLayout(name, opts)` 在原位置重建同页或跨工作表的区域型透视表及关联切片器。重建只保留公开模型可表达的配置，复杂外部缓存和第三方布局扩展可能丢失。
- `AddSlicerStyle(name, bodyFill, headerFill, font)` 在工作簿中注册主体和标题填充色、字体色。将样式名传给 `Slicer.Style`。`SetSlicerSelection(name, labels)` 在切片器所在页调用，按关联透视表的筛选条件重建输出。传入 nil 清除筛选。

## 引用和 Office 扩展

- `RenameTableColumn(table, oldName, newName)` 更新表头及匹配的单元格结构化引用。`SetExternalLink(index, target)` 使用从 1 开始的外部工作簿编号。外部表格增删行列后，调用 `ShiftExternalReferences(1, "Sales", "row", 2, 3)` 更新本工作簿中的引用。行列类型为 `row` 或 `column`，正数插入，负数删除。调用方负责提供实际变动，库不会打开外部文件。
- `SetSparkline(Sparkline{Cell:"E2", Formula:"'Sales'!B2:D2", Type:"line"})` 设置迷你图，类型可选 line、column、stacked。用 `Sparklines()` 和 `DeleteSparkline(cell)` 查询和删除。
- `AddThreadComment(cell, author, text, parentID)` 返回评论 ID。发起讨论时 parentID 为空，回复时传同一单元格的根评论 ID。用 `ThreadComments()` 查询，`EditThreadComment(id, text)` 编辑纯文本，`DeleteThreadComment(id)` 删除。删除根评论会同时删除回复。含提及位置的文本暂不支持修改。

## Power Pivot

`DataModel()` 读取模型二进制副本，`SetDataModel(payload)` 写入完整的 MS-XLDM 载荷。原始部件接口不检查二进制内容或生成配套的连接定义。

`SaveWithExcelModel(ctx, filename, plan)` 适用于装有 Power Pivot 的 Windows 桌面 Excel 和可信的无宏 XLSX 工作簿。它通过 PowerShell 和 Excel COM 处理临时副本。目标须为新文件，输出目录须支持硬链接。**桌面 Excel 集成未测试**。当前环境仅完成脚本语法、参数和取消路径检查。

```go
plan := openpyxl.ModelPlan{
    Tables: []string{"SalesTable"},
    Measures: []openpyxl.ModelMeasure{
        {Table: "SalesTable", Name: "TotalSales", Formula: "=SUM(SalesTable[Sales])"},
    },
}
err := book.SaveWithExcelModel(ctx, "sales-model.xlsx", plan)
```

`Tables` 填写工作簿内待加入模型的 Excel 表格名称。已有模型表只需在度量或关系中引用。`Relationships` 按外键表、外键列、主键表、主键列指定关联。已有同表同名度量会更新公式。

## 跨页透视表与外部快照

`PivotOptions.SourceSheet` 指向同一工作簿内的工作表，留空使用输出页。`RowSubtotals` 与 `ColumnSubtotals` 分别要求至少两层行字段或列字段。小计直接使用原始记录聚合，避免重复计入下级小计。

```go
opts := openpyxl.PivotOptions{
    SourceSheet: "Sales",
    Rows: []string{"Region", "Quarter"},
    RowSubtotals: true,
    Measures: []openpyxl.PivotMeasure{{Field: "Sales", Aggregate: "sum"}},
}
err := report.AddPivotWithOptions(openpyxl.PivotTable{
    Name: "Summary", Source: "A1:D100", Destination: "A1",
}, opts)
```

若数据来自其他工作簿，可调用 `report.AddPivotFromWorkbook(pivot, opts, src, "RawData")`。其中 `src` 是已加载的源工作表。方法将指定区域的值复制到目标工作簿新建的隐藏页，保留原坐标并使用该页作为源。隐藏页中的数据会随文件一起交付。导入失败时撤销新页。公式源需用 `ReadOptions{DataOnly: true}` 读取有效的缓存结果。此操作只导入快照，后续刷新以目标文件中的数据为准。

`TranslateFormula` 支持 `Q1:Q4!A2` 和 `'Jan sales:Mar sales'!$B2` 等跨页区间。复制公式时平移相对坐标，重命名工作表时更新匹配的区间端点。只在区间内单页插删行列时，保留跨页共用的地址。
