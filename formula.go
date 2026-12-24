package openpyxl

import (
	"fmt"
	"regexp"
	"strconv"
	"strings"
)

// ArrayFormula stores the range and the expression (including the leading '=') at its anchor.
// ArrayFormula 在锚点单元格中记录作用区域和带前导等号的公式表达式。
type ArrayFormula struct{ Range, Formula string }

func (a ArrayFormula) validate(anchor position) error {
	first, _, _ := strings.Cut(a.Range, ":")
	p, err := parseRef(first)
	if err != nil || anchor != p || !validRange(a.Range) || !strings.HasPrefix(a.Formula, "=") || len(a.Formula) < 2 || !validText(a.Formula) {
		return fmt.Errorf("invalid array formula at %s", anchor)
	}
	return nil
}

type sharedFormula struct {
	anchor position
	text   string
}

// Translate A1 references while leaving literals, quoted sheet names, structured
// references, names and function identifiers untouched.
// 平移 A1 引用时，保留字面量、带引号的工作表名、结构化引用、名称和函数标识符。
var referenceToken = regexp.MustCompile(`^(\$?)([a-zA-Z]{1,3})(\$?)([1-9][0-9]*)$`)
var wholeColumn = regexp.MustCompile(`^\$?[a-zA-Z]{1,3}$`)
var wholeRow = regexp.MustCompile(`^\$?[1-9][0-9]*$`)

func formulaWord(c byte) bool {
	return c >= 'a' && c <= 'z' || c >= 'A' && c <= 'Z' || c >= '0' && c <= '9' || c == '_' || c == '.' || c == '$' || c >= 128
}
func (f sharedFormula) translate(dst position) (string, error) {
	var out strings.Builder
	expr := f.text
	dr, dc := dst.row-f.anchor.row, dst.col-f.anchor.col
	for i := 0; i < len(expr); {
		start := i
		if n := sheetSpan(expr, i); n > 0 {
			out.WriteString(expr[i : i+n])
			i += n
			continue
		}
		ch := expr[i]
		i++
		if ch == '"' || ch == '\'' || ch == '[' {
			end := ch
			if ch == '[' {
				end = ']'
			}
			depth := 1
			for i < len(expr) && depth > 0 {
				if ch == '[' && expr[i] == '\'' && i+1 < len(expr) {
					i += 2
					continue
				}
				if expr[i] == end {
					depth--
				} else if expr[i] == '[' && ch == '[' {
					depth++
				}
				i++
			}
			out.WriteString(expr[start:i])
			continue
		}
		if !formulaWord(ch) {
			out.WriteByte(ch)
			continue
		}
		for i < len(expr) && formulaWord(expr[i]) {
			i++
		}
		word := expr[start:i]
		if i < len(expr) && strings.ContainsRune("!([", rune(expr[i])) {
			out.WriteString(word)
			continue
		}
		rangeEnd := (start > 0 && expr[start-1] == ':') || (i < len(expr) && expr[i] == ':')
		match := referenceToken.FindStringSubmatch(word)
		isCol, isRow := rangeEnd && wholeColumn.MatchString(word), rangeEnd && wholeRow.MatchString(word)
		if match == nil && !isCol && !isRow {
			out.WriteString(word)
			continue
		}
		// 整列引用临时补上固定行 $1，整行引用补上固定列 $A。
		// 这样可以复用单元格平移逻辑，输出时再省略补入的坐标。
		// Supply a fixed $1 for whole columns or $A for whole rows. This lets both
		// use cell translation while omitting the synthetic coordinate on output.
		if isCol {
			match = referenceToken.FindStringSubmatch(word + "$1")
		}
		if isRow {
			match = referenceToken.FindStringSubmatch("$A" + word)
		}
		p, err := parseRef(match[2] + match[4])
		if err != nil {
			out.WriteString(word)
			continue
		}
		if match[1] == "" {
			p.col += dc
		}
		if match[3] == "" {
			p.row += dr
		}
		if p.row < 1 || p.row > maxRow || p.col < 1 || p.col > maxCol {
			return "", fmt.Errorf("shared formula at %s shifted outside worksheet", dst)
		}
		row := strconv.Itoa(p.row)
		if !isRow {
			out.WriteString(match[1])
			out.WriteString(strings.TrimSuffix(p.String(), row))
		}
		if !isCol {
			out.WriteString(match[3])
			out.WriteString(row)
		}
	}
	return out.String(), nil
}
