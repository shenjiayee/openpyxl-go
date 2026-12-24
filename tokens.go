package openpyxl

import (
	"fmt"
	"strconv"
	"strings"
)

// DataTableFormula stores an Excel What-If Analysis data table definition.
// DataTableFormula 保存 Excel 假设分析中的模拟运算表定义。
type DataTableFormula struct {
	Range          string `xml:"ref,attr"`
	Input1         string `xml:"r1,attr,omitempty"`
	Input2         string `xml:"r2,attr,omitempty"`
	TwoDimensional bool   `xml:"dt2D,attr,omitempty"`
	RowInput       bool   `xml:"dtr,attr,omitempty"`
	Deleted1       bool   `xml:"del1,attr,omitempty"`
	Deleted2       bool   `xml:"del2,attr,omitempty"`
	Calculate      bool   `xml:"ca,attr,omitempty"`
}

func (v DataTableFormula) validate(p position) error {
	r, err := cellRegion(v.Range)
	if err != nil || r.first != p {
		return fmt.Errorf("invalid data table range")
	}
	for i, ref := range []string{v.Input1, v.Input2} {
		if ref == "" && (i == 1 && !v.TwoDimensional || i == 0 && v.Deleted1 || i == 1 && v.Deleted2) {
			continue
		}
		if _, err := parseRef(strings.ReplaceAll(ref, "$", "")); err != nil {
			return err
		}
	}
	return nil
}

type FormulaToken struct{ Kind, Text string }

// TokenizeFormula splits common Excel formulas into lexical tokens, retaining whitespace.
// TokenizeFormula 将常见 Excel 公式拆分为词法单元，并保留空白字符。
func TokenizeFormula(formula string) ([]FormulaToken, error) {
	var tokens []FormulaToken
	for i := 0; i < len(formula); {
		start := i
		c := formula[i]
		i++
		kind := "operator"
		switch {
		case c == '"' || c == '\'' || c == '[':
			close := c
			if c == '[' {
				close = ']'
			}
			depth := 1
			for i < len(formula) && depth > 0 {
				if c == '[' && formula[i] == '\'' && i+1 < len(formula) {
					i += 2
					continue
				}
				if formula[i] == close {
					if close != ']' && i+1 < len(formula) && formula[i+1] == close {
						i += 2
						continue
					}
					depth--
				} else if c == '[' && formula[i] == '[' {
					depth++
				}
				i++
			}
			if depth > 0 {
				return nil, fmt.Errorf("unterminated token at %d", start)
			}
			kind = "reference"
			if c == '"' {
				kind = "text"
			}
		case strings.ContainsRune(" \r\n\t", rune(c)):
			kind = "space"
			for i < len(formula) && strings.ContainsRune(" \r\n\t", rune(formula[i])) {
				i++
			}
		case formulaWord(c):
			for i < len(formula) && formulaWord(formula[i]) {
				i++
			}
			if i < len(formula) && i > start+1 && (formula[i-1] == 'e' || formula[i-1] == 'E') && (formula[i] == '+' || formula[i] == '-') && formula[start] >= '0' && formula[start] <= '9' {
				i++
				for i < len(formula) && formula[i] >= '0' && formula[i] <= '9' {
					i++
				}
			}
			token := formula[start:i]
			kind = "reference"
			if _, err := strconv.ParseFloat(token, 64); err == nil {
				kind = "number"
			} else if i < len(formula) && formula[i] == '(' {
				kind = "function"
			} else if strings.EqualFold(token, "true") || strings.EqualFold(token, "false") {
				kind = "logical"
			}
		case c == ',' || c == ';':
			kind = "separator"
		case c == '(' || c == '{' || c == ')' || c == '}':
			kind = "delimiter"
		case (c == '<' || c == '>') && i < len(formula) && (formula[i] == '=' || c == '<' && formula[i] == '>'):
			i++
		}
		tokens = append(tokens, FormulaToken{kind, formula[start:i]})
	}
	return tokens, nil
}

func TranslateFormula(expr, from, to string) (string, error) {
	p, err := parseRef(from)
	if err != nil {
		return "", err
	}
	q, err := parseRef(to)
	if err != nil {
		return "", err
	}
	return (sharedFormula{p, expr}).translate(q)
}
