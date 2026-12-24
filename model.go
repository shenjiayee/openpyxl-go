package openpyxl

import (
	"fmt"
	"strings"
)

// DataModel returns a copy of the embedded MS-XLDM payload.
// DataModel 返回嵌入的 MS-XLDM 模型二进制数据副本。
func (b *Workbook) DataModel() ([]byte, error) {
	if b.modelData != "" {
		return []byte(b.modelData), nil
	}
	file, err := b.modelFile()
	if err != nil {
		return nil, err
	}
	return []byte(b.source[file]), nil
}
func (b *Workbook) modelFile() (string, error) {
	var file string
	for k := range b.source {
		if strings.HasPrefix(k, "xl/model/") && strings.HasSuffix(k, ".data") {
			if file != "" {
				return "", fmt.Errorf("ambiguous data model parts")
			}
			file = k
		}
	}
	return file, nil
}

// SetDataModel embeds an existing model binary. The caller supplies a complete
// MS-XLDM stream compatible with the workbook connections.
// SetDataModel 嵌入完整的 MS-XLDM 模型二进制流。调用方需确保模型与工作簿连接匹配。
func (b *Workbook) SetDataModel(payload []byte) error {
	if len(payload) == 0 {
		return fmt.Errorf("empty data model")
	}
	if _, err := b.modelFile(); err != nil {
		return err
	}
	b.modelData = string(payload)
	return nil
}
func (b *Workbook) writeModel(p parts) error {
	if b.modelData == "" {
		return nil
	}
	file, err := b.modelFile()
	if err != nil {
		return err
	}
	if file == "" {
		file = "xl/model/item.data"
		if err := p.override(file, "application/vnd.openxmlformats-officedocument.model+data"); err != nil {
			return err
		}
	}
	p[file] = b.modelData
	return nil
}
