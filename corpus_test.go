package openpyxl

import (
	"encoding/json"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"testing"
	"time"
)

// TestCorpus exercises external workbooks without writing to the sample directory.
// TestCorpus 使用外部工作簿进行测试，所有输出均写到样本目录之外。
func TestCorpus(t *testing.T) {
	dir := os.Getenv("OPENPYXL_CORPUS")
	if dir == "" {
		t.Skip("set OPENPYXL_CORPUS to a directory of XLSX samples")
	}
	files, err := filepath.Glob(filepath.Join(dir, "*.xlsx"))
	must(t, err)
	if len(files) == 0 {
		t.Fatal("empty XLSX corpus")
	}
	dst := t.TempDir()
	for _, file := range files {
		t.Run(filepath.Base(file), func(t *testing.T) {
			b, err := LoadWithOptions(file, ReadOptions{MaxUncompressedBytes: 64 << 20})
			must(t, err)
			var sheets []map[string]any
			for _, s := range b.Sheets() {
				values := map[string]any{}
				for p, c := range s.cells {
					if c.Value == nil {
						continue
					}
					v := c.Value
					switch x := v.(type) {
					case time.Time:
						v = x.Format("2006-01-02T15:04:05.000")
					case time.Duration:
						v = x.Milliseconds()
					case ArrayFormula:
						v = x.Formula
					case DataTableFormula:
						v = x.Range
					}
					values[p.String()] = []any{c.DataType, v}
				}
				sheets = append(sheets, map[string]any{"name": s.Name(), "cells": values})
			}
			data, err := json.Marshal(sheets)
			must(t, err)
			result := filepath.Join(dst, filepath.Base(file))
			must(t, os.WriteFile(result+".json", data, 0600))
			// Force reserialization of every sheet without modifying cell semantics.
			// 强制重新序列化每张工作表，同时保持单元格含义不变。
			for _, s := range b.sheets {
				s.dirty = true
			}
			must(t, b.Save(result))
			reloaded, err := LoadWorkbook(result)
			must(t, err)
			if len(reloaded.Sheets()) != len(sheets) {
				t.Fatal("lost worksheets")
			}
		})
	}
	py := os.Getenv("OPENPYXL_PYTHON")
	if py == "" {
		py = filepath.Join(".venv", "Scripts", "python.exe")
	}
	out, err := exec.Command(py, "-B", "scripts/corpus.py", dir, dst).CombinedOutput()
	if err != nil {
		t.Fatal(fmt.Errorf("Python comparison: %w\n%s", err, out))
	}
	t.Log(string(out))
}
