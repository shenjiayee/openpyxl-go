// Package openpyxl reads and writes OOXML spreadsheet workbooks.
// openpyxl 包用于读写 OOXML 电子表格工作簿。
//
// Use NewWorkbook for new files, LoadWorkbook for editing and OpenReadOnly
// for streaming rows. Save creates a new file and refuses to overwrite an
// existing one. Formula values are expressions unless DataOnly is requested.
// The package does not evaluate formulas or execute macros.
//
// 使用 NewWorkbook 新建工作簿，使用 LoadWorkbook 加载并编辑已有文件，使用 OpenReadOnly 流式读取各行。
// Save 只创建新文件，遇到同名文件时返回错误。默认读取公式表达式，启用 DataOnly 后读取缓存结果。
// 本包不计算公式，也不执行宏。
package openpyxl
