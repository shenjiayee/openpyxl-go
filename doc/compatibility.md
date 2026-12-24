# 与 openpyxl 3.1.5 的兼容性清单

本项目对照 openpyxl 3.1.5 的读写行为实现 Go 接口。下表按使用场景列出对应关系和验证边界。公开方法的参数见 [API 手册](api.md)，验证命令见 [开发指南](development.md)。

| 原库入口或能力 | Go 实现 | 已验证的范围 | 主要限制 |
| --- | --- | --- | --- |
| Workbook、load_workbook、save | NewWorkbook、LoadWorkbook、LoadWithOptions、Write、Save | 新建、读取、编辑和另存，Python 复读 | 新建时没有默认页，保存拒绝覆盖 |
| create_sheet、copy_worksheet、move_sheet、remove | AddSheet、CopySheet、MoveSheet、DeleteSheet | 顺序、独立副本、跨表引用、删除独占关联部件、保留共享图片 | 复制不含表格和绘图对象 |
| active、sheet_state、sheet_view | ActiveSheet、SetVisibility、SetView | 隐藏、活动页、缩放、网格线和选区 | 只操作首个视图 |
| create_chartsheet、chartsheets | AddChartSheet、IsChartSheet | 建立、激活、重命名源页、删除和保留独立图表页 | 独立图表页没有数据网格 |
| read_only、write_only | OpenReadOnly、NewWriteOnly | 稀疏行、提前停止、空表、带格式的多页流式输出 | 流式写入不能修改已提交的行 |
| cell、append、iter_rows、iter_cols、values | Cell、SetCell、Append、Range、IterRows、IterCols | A1 边界、空白、类型、回调终止、失败回滚 | 数值默认使用 float64 |
| insert_rows、delete_rows、insert_cols、delete_cols、move_range | InsertRows、DeleteRows、InsertCols、DeleteCols、MoveRange | 重叠移动、公式/定义名称/超链接/数据验证/条件格式/图表/透视缓存引用同步更新、表格结构化引用范围维护、样式和批注随单元格移动，拆分移动返回错误 | 外部变动须显式传给 ShiftExternalReferences。布局重建须调用 SetPivotLayout。表格内部插列返回错误；不重算公式 |
| 合并与维度 | MergeCells、UnmergeCells、SetRowDimension、SetColumnDimension、GroupRows、GroupCols | 合并范围、尺寸、隐藏和大纲 | 合并丢弃非左上角的值 |
| epoch、日期格式 | Date1904、SetDate1904、time.Time、time.Duration | 1900 和 1904、ISO 日期、时刻、累计时长、跨系统转换 | 毫秒精度，无时区，采用 Go 时长范围 |
| 样式、富文本 | Style、AddNamedStyle、SetNamedStyle、SetRichText、RichText | 名称、字体、主题色/索引色、图案填充、两端及多段渐变、上/下标、旋转/缩进/收缩、边框、锁定、内联富文本、共享字符串，经 openpyxl 复读 | 支持 tint、字体轮廓和阴影、路径渐变。实际渲染取决于客户端和主题 |
| 公式及公式工具 | Formula、ArrayFormula、DataTableFormula、TokenizeFormula、TranslateFormula | 普通公式、数组、模拟运算表、共享公式、缓存结果 | 不执行公式，不保证所有新函数、三维引用或外部引用的平移 |
| 批注和链接 | SetComment、DeleteComment、SetHyperlink、DeleteHyperlink、AddExternalLink | 传统批注、内部及外部超链接、外部工作簿引用顺序 | 仅维护本地引用，外部数据由调用方提供 |
| 数据验证和条件格式 | AddDataValidation、SetDataValidation、DeleteDataValidation、ConditionalFormats、ClearConditionalFormatting、AddFormulaRule、AddColorScale、AddDataBar、AddIconSet、AddRankRule、AddDuplicateRule | 规则经过 openpyxl 复读及样本 XML 对比 | 不执行规则，不覆盖全部 Office 扩展 |
| 表格、筛选与冻结 | AddTable、DeleteTable、SetAutoFilter、FreezePanes | 表头、表格范围、内置样式、筛选按钮和冻结位置 | 不执行排序筛选 |
| 图表、图片 | AddChart、AddImage、Objects、SetChartTitle、SetChartAxis、SetChartSeriesName、SetChartSeriesColor、SetChartSeriesLabels、SetChartSeriesMarker、SetChartSeriesSmooth、SetObjectAnchor、SetObjectSize、SetObjectName、ReplaceImage、ReplaceChart、DeleteObject | 十八种图表配置、组合图、次值轴、布局及数据源替换、轴范围/单位/网格线/标题、系列名称/颜色/标签/标记/平滑、对象锚点/尺寸/名称、PNG 字节和引用关系，经 openpyxl 复读 | 双单元格锚点不支持移动或缩放，图表颜色仅支持 RGB，次值轴适用于二维柱形、折线和面积组合图；桌面 Excel 渲染和任意形状未测试 |
| 数据透视与切片器 | AddPivotTable、AddPivotWithOptions、PivotTables、DeletePivotTable、AddSlicer、Slicers、DeleteSlicer、HasDataModel | 多列文本分组、行列交叉布局、多度量值与重复字段聚合、多标签筛选、十一种聚合、缓存和结果、单字段切片器部件与独占部件清理，经 openpyxl 复读 | 支持跨页区域型透视表重建、外部工作簿值快照、嵌套行列小计、多选与自定义主体和标题样式。客户端交互未测试 |
| 打印 | PageSetup、SetPageSetup、SetPrintTitles | 方向、纸张、页边距、打印区域、重复行列、常规页眉页脚和分页 | 打印预览、各打印机及不同奇偶页配置未测试 |
| 元数据、定义名称 | Properties、CustomProperties、DefinedNames | 核心属性、常见自定义值、全局名称和局部名称索引调整 | 不提供完整的自定义 XML 编辑 |
| 文件保护与 VBA | ProtectStructure、Protect、HasMacros | 传统编辑限制、宏容器及关联部件保留 | 宏测试使用占位字节。无文件加密和 VBA 执行能力，拒绝另存带包签名的文件 |

## 扩展验证范围

- 迷你图及线程式批注经过 Go 重载、部件 XML 解析和关联检查。openpyxl 可能忽略这些扩展。
- Power Pivot 的二进制部件往返使用占位数据。Windows Excel 接口已检查参数和 PowerShell 语法，真实 Excel 和 Power Pivot 集成未测试。
- 结构化引用覆盖命名表列及当前行的常见单元格公式。已验证常见三维区间的复制与端点更名。复杂计算列和跨工作簿实时依赖仍有限制，桌面 Excel 公式重算未测试。

完整的[未测试项目及原因](progress.md#未测试项目)按客户端和样本条件列出。

## 验证说明

- 对照样本使用 Python 原库、项目内测试生成的工作簿和 Apache POI 的公开 XLSX 文件。外部样本清单由 SHA-256 固定，下载与校验脚本见 [fetch_samples.py](../scripts/fetch_samples.py)。
- Apache POI 样本对照包括 24 个工作簿、2,005 个非空单元格。对部分 openpyxl 会忽略的条件格式和扩展，测试还直接比对了 XML。样式、工作表、表格和绘图中的未知 `extLst` 标记经编辑和另存后仍保持有效并可往返。有限样本不能证明所有工作簿都能无损往返。
- 请在实际使用的 Excel 客户端验证关键报表的布局、公式重算、宏和透视表刷新效果。源文件尽量保留，尤其是含外部链接和高级扩展的模板。
