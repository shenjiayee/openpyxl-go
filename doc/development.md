# openpyxl-go 开发指南

以 Python openpyxl 3.1.5 为行为基准。工作簿模型见 workbook.go，读取与写入分别见 reader.go 和 writer.go。

## 本地开发

在 VS Code 单独打开项目根目录。以下命令均在项目根目录执行。按 **Ctrl+Shift+B** 依次执行 Python 样本校验、Go 测试和 go vet。按 **F5** 可选调试 Go 测试或 Python 基准。新建集成终端后可直接运行以下命令。

```powershell
go version
.\.venv\Scripts\python.exe scripts/reference.py
go test -count=1 ./...
go vet ./...
```

Go 1.27.5、gopls 和 dlv 位于父目录的 `.tools`。普通 PowerShell 可先运行 `$env:Path = "$PWD\..\.tools\go\bin;$PWD\..\.tools\bin;$env:Path"`。移动工作区后需同步修改 ?

Python 3.12 环境仅用于对照。重建时运行以下命令。

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## 实现范围

1. 用 archive/zip 和 encoding/xml 解析包关系，按工作簿顺序列出工作表。可对照 `.venv/Lib/site-packages/openpyxl/` 的 reader/excel.py、reader/workbook.py 和 worksheet/_reader.py。
2. 支持内联文本、共享字符串、数字、布尔和公式。保留 A1 坐标和空行。样本按 data_only=False 读取，D1 应返回公式文本。
3. date.go 处理日期系统、时刻和时长。style.go 与 style_append.go 负责样式读写和追加。merge.go 管理合并区域。stream.go 提供按行读取，普通模式和只读模式共用解析逻辑。
4. features_test.go 调用 scripts/interop.py 在测试临时目录生成 Windows、Mac、ISO 三组样本，再由 Python 复核 Go 输出。单独运行跨语言验证可使用 `go test -v -count=1 -run 'TestPythonInterop|TestRoundTrip' ./...`。运行全部测试时也会检查 example_test.go 中的示例。

## 回归约定

- `testdata/basic.xlsx` 由 openpyxl 写入并重新读取。basic.json 按工作表顺序记录 name 和 rows，每格为 [data_type, value]，布尔真为 ["b", true]，空格为 ["n", null]。
- fixture_test.go 检查容器和基准文件结构。workbook_test.go 中的 TestRoundTrip 对原文件和 Go 输出逐格比较类型和值。默认使用 .venv 下的 Windows Python 复核输出，找不到该解释器时跳过 Python 步骤。可设置 OPENPYXL_PYTHON 指定解释器路径。
- 只有主动更新基准时才运行 `.\.venv\Scripts\python.exe scripts/reference.py --generate`。它会覆盖样本和 JSON，需检查差异。普通校验保持只读。
- 原库许可保存在 [上游许可](../UPSTREAM-LICENSE.rst)。参考实现或移植代码时保留相应声明。

## 高级功能验证

- parts.go 保存原始 ZIP 部件并管理内容类型和关系。rows.go 合并编辑过的行和原始 XML。新建工作表以缓冲方式直接写入 ZIP。
- features.go、conditional.go、table.go 和 annotations.go 处理筛选、冻结窗格、验证、条件格式、表格、批注和链接。drawing.go、objects.go 和 pivot.go 负责绘图及透视表。formula.go 展开共享公式。
- advanced_test.go 调用 scripts/advanced.py，检查 Python 生成的文件经 Go 另存后是否保留原有部件，并用 Python 复核 Go 新建的工作簿。图片测试校验 PNG 原始字节、锚点和绘图关系，不依赖 Pillow。宏容器测试使用不含可执行代码的占位字节。
- 发布前在 Excel 中检查示例的图表显示、透视表刷新和打印效果。自动测试覆盖 OOXML 和 openpyxl 语义，未自动操作桌面 Excel。

## 编辑与导出

- sheets.go、views.go、chartsheet.go 管理标签页、视图和打印标题。cleanup.go 只移除删除页独占的关联部件，并保留其他工作表共享的媒体。
- edit.go 和 layout.go 管理范围、维度和打印。结构操作会先检查坐标与冲突。移动区域时可按相对偏移翻译内部公式，不会自动修复所有外部引用。
- writeonly.go 直接输出工作表行。基准用 10,000 行、4 列，`B/op` 表示一次导出累计分配的内存，不能据此推断峰值内存。
- properties.go、external.go、protection.go 处理文档属性、定义名称、外部工作簿和编辑保护。rich.go、named_style.go、tokens.go 处理富文本、命名样式及公式词法。

## 扩展验证

默认测试不下载任何文件。使用以下命令可在临时目录复现 [Apache POI 样本](https://github.com/apache/poi/tree/trunk/test-data/spreadsheet) 对照测试。清单 scripts/poi.sha256 指定了 24 个文件及其校验值。样本不随本项目分发，按上游许可使用。已有文件的校验值不符时，脚本会停止，不会覆盖。

```powershell
$env:OPENPYXL_PYTHON = (Resolve-Path .\.venv\Scripts\python.exe).Path
$env:OPENPYXL_CORPUS = Join-Path $env:TEMP "openpyxl-go-poi"
& $env:OPENPYXL_PYTHON scripts/fetch_samples.py $env:OPENPYXL_CORPUS
go test -count=1 -v -run '^TestCorpus$' .
go test -count=1 -cover ./...
go vet ./...
go test -run '^$' -bench . -benchmem -benchtime=5x .
go test -run '^$' -fuzz '^FuzzReference$' -fuzztime=10s .
go test -run '^$' -fuzz '^FuzzFormula$' -fuzztime=10s .
go test -race -count=1 ./...
```

- 竞态检测需要合适的 C 工具链和 CGO。GitHub Actions 配置位于 .github/workflows/test.yml，包含 Linux 和 Windows 常规测试以及 Linux 下的竞态检测、模糊测试和基准。手动触发 workflow_dispatch 时，Linux 还会下载并校验上述样本。仅配置工作流不会自动发布模块。
- TestCorpus 在临时目录写入每个样本的副本，强制重新序列化工作表。scripts/corpus.py 比较原文件、Go 读取快照及重写文件中的非空单元格和主要对象。openpyxl 对部分条件格式扩展会发出警告，因此另行检查原始 XML 和图表、图片、透视表等部件。测试无法替代桌面 Excel 的渲染和交互验证。
- 原库公开接口按用途映射到[中文 API 手册](api.md)。已覆盖的操作与未验证的部分见[兼容性清单](compatibility.md)。

当前版本与开发状态见[开发进度](progress.md)。

## 桌面 Excel 集成验证（未测试）

在已安装 Power Pivot 的 Windows 测试机上，可以显式启用模型创建测试。该测试会启动独立的 Excel 实例并使用临时工作簿。

```powershell
$env:OPENPYXL_EXCEL_MODEL = "1"
go test -count=1 -run '^TestModelPlanValidation$' .
```

默认测试检查参数、取消操作与二进制部件往返。另需用桌面 Excel 验证多选切片器、透视表刷新、线程式批注及迷你图渲染。
