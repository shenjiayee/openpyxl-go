package openpyxl

import (
	"bytes"
	"context"
	_ "embed"
	"encoding/base64"
	"encoding/json"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
)

// ModelPlan describes changes to an Excel-managed Power Pivot model.
// ModelPlan 指定由桌面 Excel 执行的 Power Pivot 模型变更。
type ModelPlan struct {
	Tables        []string
	Relationships []ModelRelationship
	Measures      []ModelMeasure
}

// ModelRelationship connects the many side to the unique key of a lookup table.
// ModelRelationship 将多端外键连接到查找表的唯一键。
type ModelRelationship struct{ ForeignTable, ForeignColumn, PrimaryTable, PrimaryColumn string }

// ModelMeasure adds or updates a named DAX expression beginning with "=".
// ModelMeasure 添加或更新以等号开头的命名 DAX 表达式。
type ModelMeasure struct{ Table, Name, Formula string }

//go:embed scripts/model_excel.ps1
var modelScript string

func (plan ModelPlan) validate() error {
	if len(plan.Tables)+len(plan.Relationships)+len(plan.Measures) == 0 {
		return fmt.Errorf("empty model plan")
	}
	valid := func(values ...string) bool {
		for _, v := range values {
			if strings.TrimSpace(v) == "" || !validText(v) {
				return false
			}
		}
		return true
	}
	for _, name := range plan.Tables {
		if !valid(name) {
			return fmt.Errorf("invalid table name")
		}
	}
	for _, r := range plan.Relationships {
		if !valid(r.ForeignTable, r.ForeignColumn, r.PrimaryTable, r.PrimaryColumn) {
			return fmt.Errorf("invalid model relationship")
		}
	}
	for _, m := range plan.Measures {
		if !valid(m.Table, m.Name, m.Formula) || !strings.HasPrefix(m.Formula, "=") || strings.TrimSpace(m.Formula[1:]) == "" {
			return fmt.Errorf("invalid model measure")
		}
	}
	return nil
}

// SaveWithExcelModel exports a trusted workbook using desktop Excel on Windows.
// Excel opens a temporary copy with macros and link updates disabled.
// SaveWithExcelModel 使用 Windows 桌面 Excel 导出可信工作簿。
// Excel 打开临时副本，禁用宏及打开时的链接更新。
func (b *Workbook) SaveWithExcelModel(ctx context.Context, filename string, plan ModelPlan) error {
	if err := plan.validate(); err != nil {
		return err
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if runtime.GOOS != "windows" {
		return fmt.Errorf("Power Pivot requires desktop Excel on Windows")
	}
	if !strings.EqualFold(filepath.Ext(filename), ".xlsx") || b.HasMacros() {
		return fmt.Errorf("model export requires a macro-free xlsx workbook")
	}
	if _, err := os.Lstat(filename); err == nil {
		return os.ErrExist
	} else if !os.IsNotExist(err) {
		return err
	}
	dir, err := os.MkdirTemp(filepath.Dir(filename), ".openpyxl-model-")
	if err != nil {
		return err
	}
	defer os.RemoveAll(dir)
	path, err := filepath.Abs(filepath.Join(dir, filepath.Base(filename)))
	if err != nil {
		return err
	}
	if err := b.Save(path); err != nil {
		return err
	}
	payload, err := json.Marshal(struct {
		Path string
		Plan ModelPlan
	}{path, plan})
	if err != nil {
		return err
	}
	// Only the fixed embedded script is executable. Workbook values travel via stdin.
	// 仅执行内嵌的固定脚本。工作簿参数通过标准输入传递。
	cmd := exec.CommandContext(ctx, "powershell.exe", "-NoProfile", "-NonInteractive", "-Command", modelScript)
	cmd.Stdin = bytes.NewBufferString(base64.StdEncoding.EncodeToString(payload))
	if msg, err := cmd.CombinedOutput(); err != nil {
		if ctx.Err() != nil {
			return ctx.Err()
		}
		return fmt.Errorf("Excel model export: %w: %s", err, strings.TrimSpace(string(msg)))
	}
	saved, err := LoadWorkbook(path)
	if err != nil {
		return err
	}
	if !saved.HasDataModel() {
		return fmt.Errorf("Excel did not save a model")
	}
	return os.Link(path, filename)
}
