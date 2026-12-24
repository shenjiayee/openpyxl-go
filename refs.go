package openpyxl

import (
	"encoding/xml"
	"fmt"
	"strconv"
	"strings"
)

type refStatus int

const (
	refKept refStatus = iota
	refChanged
	refGone
	refSplit
)

type refMapping struct {
	external bool
	sheet    string
	mapCell  func(first, last position) (position, position, refStatus)
	mapCols  func(first, last int) (int, int, refStatus)
	mapRows  func(first, last int) (int, int, refStatus)
}

func axisRangeMap(insert bool, at, count int) func(first, last int) (int, int, refStatus) {
	return func(first, last int) (int, int, refStatus) {
		if insert {
			shift := func(n int) int {
				if n >= at {
					return n + count
				}
				return n
			}
			f, l := shift(first), shift(last)
			if f == first && l == last {
				return first, last, refKept
			}
			return f, l, refChanged
		}
		if last < at {
			return first, last, refKept
		}
		if first >= at+count {
			return first - count, last - count, refChanged
		}
		nf, nl := first, last
		if nf >= at {
			nf = at
		}
		if nl >= at {
			if nl < at+count {
				nl = at - 1
			} else {
				nl -= count
			}
		}
		if nf > nl {
			return 0, 0, refGone
		}
		if nf == first && nl == last {
			return first, last, refKept
		}
		return nf, nl, refChanged
	}
}

func rowShiftMapping(sheet string, insert bool, at, count int) *refMapping {
	rows := axisRangeMap(insert, at, count)
	return &refMapping{
		sheet: sheet,
		mapCell: func(first, last position) (position, position, refStatus) {
			f, l, st := rows(first.row, last.row)
			if st == refGone {
				return position{}, position{}, refGone
			}
			first.row, last.row = f, l
			return first, last, st
		},
		mapRows: rows,
	}
}

func colShiftMapping(sheet string, insert bool, at, count int) *refMapping {
	cols := axisRangeMap(insert, at, count)
	return &refMapping{
		sheet: sheet,
		mapCell: func(first, last position) (position, position, refStatus) {
			f, l, st := cols(first.col, last.col)
			if st == refGone {
				return position{}, position{}, refGone
			}
			first.col, last.col = f, l
			return first, last, st
		},
		mapCols: cols,
	}
}

func moveRefMapping(sheet string, r region, dr, dc int) *refMapping {
	return &refMapping{
		sheet: sheet,
		mapCell: func(first, last position) (position, position, refStatus) {
			inFirst, inLast := r.contains(first), r.contains(last)
			switch {
			case inFirst && inLast:
				if dr == 0 && dc == 0 {
					return first, last, refKept
				}
				first.row += dr
				first.col += dc
				last.row += dr
				last.col += dc
				return first, last, refChanged
			case inFirst || inLast:
				return position{}, position{}, refSplit
			}
			return first, last, refKept
		},
	}
}

func columnLetters(col int) string {
	var buf [8]byte
	i := len(buf)
	for n := col; n > 0; n /= 26 {
		n--
		i--
		buf[i] = byte('A' + n%26)
	}
	return string(buf[i:])
}

type a1Part struct {
	col, row       int
	colAbs, rowAbs bool
}

func formatA1Part(a a1Part) string {
	var b strings.Builder
	if a.colAbs {
		b.WriteByte('$')
	}
	b.WriteString(columnLetters(a.col))
	if a.rowAbs {
		b.WriteByte('$')
	}
	b.WriteString(strconv.Itoa(a.row))
	return b.String()
}

type refKind int

const (
	cellRef refKind = iota
	colRangeRef
	rowRangeRef
)

type parsedRef struct {
	sheetPrefix string
	sheet       string
	hasSheet    bool
	external    bool
	kind        refKind
	first, last a1Part
	colon       bool
}

func isSheetChar(c byte) bool {
	return c >= 'a' && c <= 'z' || c >= 'A' && c <= 'Z' || c >= '0' && c <= '9' || c == '_' || c == '.' || c >= 128
}

func scanQuotedName(s string, i int) (string, int, bool) {
	if i >= len(s) || s[i] != '\'' {
		return "", i, false
	}
	var b strings.Builder
	for j := i + 1; j < len(s); j++ {
		if s[j] == '\'' {
			if j+1 < len(s) && s[j+1] == '\'' {
				b.WriteByte('\'')
				j++
				continue
			}
			return b.String(), j + 1, true
		}
		b.WriteByte(s[j])
	}
	return "", len(s), false
}

func parsePart(s string, i int, allowAbs bool) (a1Part, int, bool) {
	var part a1Part
	start := i
	if allowAbs && i < len(s) && s[i] == '$' {
		part.colAbs = true
		i++
	}
	j := i
	for j < len(s) && s[j] >= 'A' && s[j] <= 'Z' || j < len(s) && s[j] >= 'a' && s[j] <= 'z' {
		j++
	}
	if j-i < 1 || j-i > 3 {
		return a1Part{}, start, false
	}
	col := 0
	for k := i; k < j; k++ {
		c := s[k]
		if c >= 'a' && c <= 'z' {
			c -= 32
		}
		col = col*26 + int(c-'A') + 1
	}
	if col > maxCol {
		return a1Part{}, start, false
	}
	i = j
	if allowAbs && i < len(s) && s[i] == '$' {
		part.rowAbs = true
		i++
	}
	r := i
	for i < len(s) && s[i] >= '0' && s[i] <= '9' {
		i++
	}
	if i == r {
		return a1Part{}, start, false
	}
	row, err := strconv.Atoi(s[r:i])
	if err != nil || row < 1 || row > maxRow {
		return a1Part{}, start, false
	}
	part.col, part.row = col, row
	return part, i, true
}

func parseColLetters(s string, i int, allowAbs bool) (a1Part, int, bool) {
	var part a1Part
	start := i
	if allowAbs && i < len(s) && s[i] == '$' {
		part.colAbs = true
		i++
	}
	j := i
	for j < len(s) && (s[j] >= 'A' && s[j] <= 'Z' || s[j] >= 'a' && s[j] <= 'z') {
		j++
	}
	if j-i < 1 || j-i > 3 {
		return a1Part{}, start, false
	}
	col := 0
	for k := i; k < j; k++ {
		c := s[k]
		if c >= 'a' && c <= 'z' {
			c -= 32
		}
		col = col*26 + int(c-'A') + 1
	}
	if col > maxCol {
		return a1Part{}, start, false
	}
	part.col = col
	return part, j, true
}

func parseRowNumber(s string, i int, allowAbs bool) (a1Part, int, bool) {
	var part a1Part
	start := i
	if allowAbs && i < len(s) && s[i] == '$' {
		part.rowAbs = true
		i++
	}
	r := i
	for i < len(s) && s[i] >= '0' && s[i] <= '9' {
		i++
	}
	if i == r {
		return a1Part{}, start, false
	}
	row, err := strconv.Atoi(s[r:i])
	if err != nil || row < 1 || row > maxRow {
		return a1Part{}, start, false
	}
	part.row = row
	return part, i, true
}

// parseRefToken parses one A1 reference (optionally sheet-qualified) starting
// at i. matched tokens are always consumed even when left unchanged.
func parseRefToken(s string, i int) (parsedRef, int, bool) {
	start := i
	var ref parsedRef
	if i < len(s) && s[i] == '\'' {
		name, end, ok := scanQuotedName(s, i)
		if !ok || end >= len(s) || s[end] != '!' {
			return ref, start, false
		}
		ref.sheetPrefix, ref.sheet, ref.hasSheet = s[i:end+1], name, true
		if strings.HasPrefix(name, "[") {
			ref.external = true
		}
		i = end + 1
	} else {
		j := i
		for j < len(s) && isSheetChar(s[j]) {
			j++
		}
		if j > i && j < len(s) && s[j] == '!' {
			ref.sheetPrefix, ref.sheet, ref.hasSheet = s[i:j+1], s[i:j], true
			if i > 0 && s[i-1] == ']' {
				ref.external = true
			}
			i = j + 1
		}
	}
	refStart := i
	if i < len(s) && (s[i] >= 'A' && s[i] <= 'Z' || s[i] >= 'a' && s[i] <= 'z' || s[i] == '$') {
		if p, end, ok := parsePart(s, i, true); ok &&
			(end >= len(s) || !formulaWord(s[end]) && s[end] != '[' && s[end] != '(') {
			ref.kind, ref.first, ref.last = cellRef, p, p
			i = end
			if i < len(s) && s[i] == ':' {
				if q, end2, ok := parsePart(s, i+1, true); ok &&
					(end2 >= len(s) || !formulaWord(s[end2]) && s[end2] != '[' && s[end2] != '(') {
					ref.last, ref.colon, i = q, true, end2
				}
			}
		}
	}
	if ref.kind == cellRef && ref.first.col == 0 {
		if p, end, ok := parseColLetters(s, i, true); ok && end < len(s) && s[end] == ':' {
			if q, end2, ok := parseColLetters(s, end+1, true); ok &&
				(end2 >= len(s) || !formulaWord(s[end2]) && s[end2] != '[' && s[end2] != '(') {
				ref.kind, ref.first, ref.last, ref.colon, i = colRangeRef, p, q, true, end2
			}
		}
	}
	if ref.kind == cellRef && ref.first.col == 0 {
		if p, end, ok := parseRowNumber(s, i, true); ok && end < len(s) && s[end] == ':' {
			if q, end2, ok := parseRowNumber(s, end+1, true); ok &&
				(end2 >= len(s) || !formulaWord(s[end2]) && s[end2] != '[' && s[end2] != '(') {
				ref.kind, ref.first, ref.last, ref.colon, i = rowRangeRef, p, q, true, end2
			}
		}
	}
	matchedRef := i > refStart
	if !ref.hasSheet && !matchedRef {
		return parsedRef{}, start, false
	}
	if !matchedRef {
		// Sheet-qualified name or function that is not an A1 reference.
		return parsedRef{sheetPrefix: ref.sheetPrefix, sheet: ref.sheet, hasSheet: ref.hasSheet, external: ref.external, kind: -1}, i, true
	}
	if !ref.hasSheet && start > 0 && formulaWord(s[start-1]) {
		return parsedRef{}, start, false
	}
	if ref.hasSheet && ref.sheet == "" {
		return ref, i, true
	}
	return ref, i, true
}

func (r parsedRef) raw(s string, start, end int) string { return s[start:end] }

func rewriteFormulaRefs(expr, sheetOf string, m *refMapping) (string, error) {
	var out strings.Builder
	changed := false
	i := 0
	for i < len(expr) {
		// A single sheet edit cannot shift the shared address of a 3-D reference.
		// 单页变更不能平移三维引用中各页共用的地址。
		if n := sheetSpan(expr, i); n > 0 {
			end := i + n
			if _, next, ok := parseRefToken(expr, end); ok {
				end = next
			}
			out.WriteString(expr[i:end])
			i = end
			continue
		}
		c := expr[i]
		if c == '"' {
			j := i + 1
			for j < len(expr) {
				if expr[j] == '"' {
					if j+1 < len(expr) && expr[j+1] == '"' {
						j += 2
						continue
					}
					j++
					break
				}
				j++
			}
			out.WriteString(expr[i:j])
			i = j
			continue
		}
		if c == '[' {
			// Parse the complete external prefix before emitting it. A deleted
			// target must become #REF! without a leftover workbook index.
			// 先识别完整外部引用，删除目标时避免在 #REF! 前残留工作簿编号。
			if m.external && len(expr)-i > len(m.sheet) && strings.EqualFold(expr[i:i+len(m.sheet)+1], m.sheet+"!") {
				end := i + strings.IndexByte(m.sheet, ']') + 1
				ref, next, ok := parseRefToken(expr, end)
				if ok && ref.external && ref.kind >= 0 {
					ref.sheetPrefix = expr[i:end] + ref.sheetPrefix
					repl, err := mapParsedRef(ref, m)
					if err != nil {
						return "", err
					}
					changed = changed || repl != expr[i:next]
					out.WriteString(repl)
					i = next
					continue
				}
			}
			depth := 1
			j := i + 1
			for j < len(expr) && depth > 0 {
				if expr[j] == '\'' && j+1 < len(expr) {
					j += 2
					continue
				}
				if expr[j] == '[' {
					depth++
				} else if expr[j] == ']' {
					depth--
				}
				j++
			}
			out.WriteString(expr[i:j])
			i = j
			continue
		}
		if c == '\'' {
			_, end, ok := scanQuotedName(expr, i)
			if !ok || end >= len(expr) || expr[end] != '!' {
				if !ok {
					end = len(expr)
				}
				out.WriteString(expr[i:end])
				i = end
				continue
			}
		}
		ref, next, matched := parseRefToken(expr, i)
		if !matched {
			out.WriteByte(c)
			i++
			continue
		}
		raw := expr[i:next]
		if ref.kind < 0 {
			out.WriteString(raw)
			i = next
			continue
		}
		repl := raw
		if ref.external == m.external {
			apply := ref.hasSheet && strings.EqualFold(ref.sheet, m.sheet) ||
				!ref.hasSheet && sheetOf != "" && strings.EqualFold(sheetOf, m.sheet)
			if apply {
				var err error
				repl, err = mapParsedRef(ref, m)
				if err != nil {
					return "", err
				}
			}
		}
		if repl != raw {
			changed = true
		}
		out.WriteString(repl)
		i = next
	}
	if !changed {
		return expr, nil
	}
	return out.String(), nil
}

func mapParsedRef(ref parsedRef, m *refMapping) (string, error) {
	switch ref.kind {
	case cellRef:
		first, last := position{ref.first.row, ref.first.col}, position{ref.last.row, ref.last.col}
		nf, nl, st := m.mapCell(first, last)
		if st == refKept {
			return rawParsedRef(ref), nil
		}
		if st == refGone {
			return "#REF!", nil
		}
		if st == refSplit {
			return "", fmt.Errorf("edit splits reference")
		}
		ref.first.col, ref.first.row = nf.col, nf.row
		ref.last.col, ref.last.row = nl.col, nl.row
		return rawParsedRef(ref), nil
	case colRangeRef:
		if m.mapCols == nil {
			return rawParsedRef(ref), nil
		}
		nf, nl, st := m.mapCols(ref.first.col, ref.last.col)
		if st == refKept {
			return rawParsedRef(ref), nil
		}
		if st == refGone {
			return "#REF!", nil
		}
		if st == refSplit {
			return "", fmt.Errorf("edit splits reference")
		}
		ref.first.col, ref.last.col = nf, nl
		return rawParsedRef(ref), nil
	case rowRangeRef:
		if m.mapRows == nil {
			return rawParsedRef(ref), nil
		}
		nf, nl, st := m.mapRows(ref.first.row, ref.last.row)
		if st == refKept {
			return rawParsedRef(ref), nil
		}
		if st == refGone {
			return "#REF!", nil
		}
		if st == refSplit {
			return "", fmt.Errorf("edit splits reference")
		}
		ref.first.row, ref.last.row = nf, nl
		return rawParsedRef(ref), nil
	}
	return "", nil
}

func rawParsedRef(ref parsedRef) string {
	var b strings.Builder
	b.WriteString(ref.sheetPrefix)
	switch ref.kind {
	case cellRef:
		b.WriteString(formatA1Part(ref.first))
		if ref.colon {
			b.WriteByte(':')
			b.WriteString(formatA1Part(ref.last))
		}
	case colRangeRef:
		if ref.first.colAbs {
			b.WriteByte('$')
		}
		b.WriteString(columnLetters(ref.first.col))
		b.WriteByte(':')
		if ref.last.colAbs {
			b.WriteByte('$')
		}
		b.WriteString(columnLetters(ref.last.col))
	case rowRangeRef:
		if ref.first.rowAbs {
			b.WriteByte('$')
		}
		b.WriteString(strconv.Itoa(ref.first.row))
		b.WriteByte(':')
		if ref.last.rowAbs {
			b.WriteByte('$')
		}
		b.WriteString(strconv.Itoa(ref.last.row))
	}
	return b.String()
}

func rewriteSqref(sqref string, m *refMapping, target bool) (string, error) {
	if !target || sqref == "" {
		return sqref, nil
	}
	tokens := strings.Fields(sqref)
	var out []string
	for _, token := range tokens {
		area, err := cellRegion(token)
		if err != nil {
			return "", err
		}
		nf, nl, st := m.mapCell(area.first, area.last)
		if st == refKept {
			out = append(out, token)
			continue
		}
		if st == refGone {
			continue
		}
		if st == refSplit {
			return "", fmt.Errorf("edit splits reference")
		}
		if nf == nl {
			out = append(out, nf.String())
		} else {
			out = append(out, nf.String()+":"+nl.String())
		}
	}
	return strings.Join(out, " "), nil
}

func rewriteConditionalFormattingXML(raw, sheetName string, m *refMapping, target bool) (string, bool, error) {
	doc, err := splitXML(raw)
	if err != nil {
		return raw, false, err
	}
	changed := false
	for bi, block := range doc.blocks {
		if block.tag != "conditionalFormatting" {
			continue
		}
		group, err := splitXML(block.raw)
		if err != nil {
			return raw, false, err
		}
		if target {
			sqref := attr(block.raw, "sqref")
			next, err := rewriteSqref(sqref, m, true)
			if err != nil {
				return raw, false, err
			}
			if next == "" {
				doc.blocks[bi].raw = ""
				changed = true
				continue
			}
			if next != sqref {
				group.head = setAttr(group.head, "sqref", next)
			}
		}
		for ri, rule := range group.blocks {
			if rule.tag != "cfRule" {
				continue
			}
			ruleDoc, err := splitXML(rule.raw)
			if err != nil {
				return raw, false, err
			}
			ruleChanged := false
			for ci, child := range ruleDoc.blocks {
				switch child.tag {
				case "formula", "formula1", "formula2":
				default:
					continue
				}
				var text string
				if err := xml.Unmarshal([]byte(child.raw), &text); err != nil {
					return raw, false, err
				}
				next, err := rewriteFormulaRefs(text, sheetName, m)
				if err != nil {
					return raw, false, err
				}
				if next != text {
					ruleDoc.blocks[ci].raw = setElementText(child.raw, escape(next))
					ruleChanged = true
				}
			}
			if ruleChanged {
				group.blocks[ri].raw = ruleDoc.String()
			}
		}
		updated := group.String()
		if updated != block.raw {
			doc.blocks[bi].raw = updated
			changed = true
		}
	}
	if !changed {
		return raw, false, nil
	}
	doc.blocks = deleteEmptyBlocks(doc.blocks)
	return doc.String(), true, nil
}

func deleteEmptyBlocks(blocks []xmlBlock) []xmlBlock {
	out := blocks[:0]
	for _, b := range blocks {
		if b.raw != "" {
			out = append(out, b)
		}
	}
	return out
}

func rewriteChartXML(raw string, m *refMapping) (string, error) {
	var firstErr error
	out := chartRef.ReplaceAllStringFunc(raw, func(elem string) string {
		if firstErr != nil {
			return elem
		}
		var text string
		if err := xml.Unmarshal([]byte(elem), &text); err != nil {
			return elem
		}
		next, err := rewriteFormulaRefs(text, "", m)
		if err != nil {
			firstErr = err
			return elem
		}
		if next == text {
			return elem
		}
		i, j := strings.IndexByte(elem, '>'), strings.LastIndexByte(elem, '<')
		if i < 0 || j <= i {
			return elem
		}
		return elem[:i+1] + escape(next) + elem[j:]
	})
	if firstErr != nil {
		return "", firstErr
	}
	return out, nil
}

func rewritePivotCacheRef(raw, sheetName string, m *refMapping, renames [][2]string) (string, bool, error) {
	if !strings.Contains(raw, "worksheetSource") {
		return raw, false, nil
	}
	doc, err := splitXML(raw)
	if err != nil {
		return raw, false, err
	}
	changed := false
	for bi, block := range doc.blocks {
		if block.tag != "cacheSource" {
			continue
		}
		cs, err := splitXML(block.raw)
		if err != nil {
			return raw, false, err
		}
		for wi, ws := range cs.blocks {
			if ws.tag != "worksheetSource" {
				continue
			}
			if attr(ws.raw, "id") != "" {
				continue
			}
			source := attr(ws.raw, "sheet")
			for _, pair := range renames {
				if strings.EqualFold(source, pair[0]) {
					source = pair[1]
				}
			}
			if !strings.EqualFold(source, sheetName) {
				continue
			}
			ref := attr(ws.raw, "ref")
			if ref == "" {
				continue
			}
			next, err := rewriteSqref(ref, m, true)
			if err != nil {
				return raw, false, err
			}
			if next == "" {
				return raw, false, fmt.Errorf("edit removes pivot cache source")
			}
			if next != ref {
				cs.blocks[wi].raw = setAttr(ws.raw, "ref", next)
				changed = true
			}
		}
		if changed {
			doc.blocks[bi].raw = cs.String()
		}
	}
	if !changed {
		return raw, false, nil
	}
	return doc.String(), true, nil
}
