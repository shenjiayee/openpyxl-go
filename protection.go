package openpyxl

import (
	"fmt"
	"unicode/utf16"
)

// Excel's legacy worksheet protection is an editing restriction, not encryption.
// Excel 传统工作表保护用于限制编辑，不提供数据加密。
func passwordTag(key, password string) (string, error) {
	if password == "" {
		return "", nil
	}
	chars := utf16.Encode([]rune(password))
	if len(chars) > 15 {
		return "", fmt.Errorf("legacy protection supports at most 15 UTF-16 units")
	}
	hash := len(chars) ^ 0xce4b
	for i, c := range chars {
		v := int(c) << (i + 1)
		hash ^= v&0x7fff | v>>15
	}
	return fmt.Sprintf(` %s="%04X"`, key, hash), nil
}

func (b *Workbook) ProtectStructure(password string) error {
	attr, err := passwordTag("workbookPassword", password)
	if err != nil {
		return err
	}
	v := `<workbookProtection lockStructure="1"` + attr + `/>`
	b.settings.protection = &v
	return nil
}
func (b *Workbook) UnprotectStructure() { v := ""; b.settings.protection = &v }

func (s *Worksheet) Protect(password string) error {
	if s.chartOnly {
		return s.gridError()
	}
	attr, err := passwordTag("password", password)
	if err != nil {
		return err
	}
	v := `<sheetProtection sheet="1" objects="1" scenarios="1"` + attr + `/>`
	s.protection = &v
	return nil
}
func (s *Worksheet) Unprotect() { v := ""; s.protection = &v }

type cellProtection struct {
	Locked bool `xml:"locked,attr"`
	Hidden bool `xml:"hidden,attr"`
}
