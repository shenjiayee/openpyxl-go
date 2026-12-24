package openpyxl

import (
	"fmt"
	"strings"
)

// applyRefMap rewrites formulas, defined names, validation/conditional rules,
// hyperlinks, charts and pivot cache references for one structural edit. All
// changes are computed before anything is committed, so reference errors leave
// the workbook untouched.
func (s *Worksheet) applyRefMap(m *refMapping, skip func(*Worksheet, position) bool, commitChanges bool) error {
	b := s.book
	var commit []func()
	add := func(f func()) { commit = append(commit, f) }

	// Cell formulas with shared-formula semantics expanded to plain expressions.
	for _, sh := range b.sheets {
		for p, c := range sh.cells {
			if c.DataType != "f" || skip != nil && skip(sh, p) {
				continue
			}
			switch v := c.Value.(type) {
			case string:
				next, err := rewriteFormulaRefs(v, sh.name, m)
				if err != nil {
					return err
				}
				if next != v {
					sh, p, nc := sh, p, c
					nc.Value = next
					add(func() { sh.cells[p] = nc; sh.touch(p) })
				}
			case ArrayFormula:
				next, err := rewriteFormulaRefs(v.Formula, sh.name, m)
				if err != nil {
					return err
				}
				if next != v.Formula {
					sh, p, nc := sh, p, c
					nv := v
					nv.Formula = next
					nc.Value = nv
					add(func() { sh.cells[p] = nc; sh.touch(p) })
				}
			case DataTableFormula:
				changed := false
				for _, field := range []*string{&v.Input1, &v.Input2} {
					if *field == "" {
						continue
					}
					next, err := rewriteFormulaRefs(*field, sh.name, m)
					if err != nil {
						return err
					}
					if next == "#REF!" {
						return fmt.Errorf("%s: edit removes data table input", p)
					}
					if next != *field {
						*field = next
						changed = true
					}
				}
				if changed {
					sh, p, nc := sh, p, c
					nc.Value = v
					add(func() { sh.cells[p] = nc; sh.touch(p) })
				}
			}
		}
	}

	// Workbook-scoped defined names.
	for name, expr := range b.settings.names {
		next, err := rewriteFormulaRefs(expr, "", m)
		if err != nil {
			return err
		}
		if next != expr {
			name, next := name, next
			add(func() {
				if b.settings.names == nil {
					b.settings.names = map[string]string{}
				}
				b.settings.names[name] = next
				if b.settings.changedNames == nil {
					b.settings.changedNames = map[string]bool{}
				}
				b.settings.changedNames[name] = true
			})
		}
	}

	for _, sh := range b.sheets {
		sameSheet := strings.EqualFold(sh.name, m.sheet)
		sh := sh
		e := &sh.extras

		if !sh.chartOnly {
			if err := sh.mapExtensions(m, sameSheet, add); err != nil {
				return err
			}
		}
		if len(e.rules) > 0 {
			var out []conditionalRule
			changed := false
			for _, r := range e.rules {
				if sameSheet && r.Range != "" {
					next, err := rewriteSqref(r.Range, m, true)
					if err != nil {
						return err
					}
					if next == "" {
						changed = true
						continue
					}
					if next != r.Range {
						r.Range = next
						changed = true
					}
				}
				if r.Formula != "" {
					next, err := rewriteFormulaRefs(r.Formula, sh.name, m)
					if err != nil {
						return err
					}
					if next != r.Formula {
						r.Formula = next
						changed = true
					}
				}
				out = append(out, r)
			}
			if changed {
				add(func() { sh.extras.rules = out })
			}
		}
		if sameSheet && len(e.scales) > 0 {
			var out []ColorScale
			changed := false
			for _, v := range e.scales {
				next, err := rewriteSqref(v.Range, m, true)
				if err != nil {
					return err
				}
				if next == "" {
					changed = true
					continue
				}
				if next != v.Range {
					v.Range = next
					changed = true
				}
				out = append(out, v)
			}
			if changed {
				add(func() { sh.extras.scales = out })
			}
		}
		if sameSheet && len(e.visuals) > 0 {
			var out []visualRule
			changed := false
			for _, v := range e.visuals {
				next, err := rewriteSqref(v.ref, m, true)
				if err != nil {
					return err
				}
				if next == "" {
					changed = true
					continue
				}
				if next != v.ref {
					v.ref = next
					changed = true
				}
				out = append(out, v)
			}
			if changed {
				add(func() { sh.extras.visuals = out })
			}
		}
		if len(e.validations) > 0 {
			var outVal []DataValidation
			var outSrc []int
			changed := false
			for i, v := range e.validations {
				src := -1
				if i < len(e.validationSource) {
					src = e.validationSource[i]
				}
				drop := false
				if sameSheet {
					next, err := rewriteSqref(v.Range, m, true)
					if err != nil {
						return err
					}
					if next == "" {
						drop = true
						changed = true
					} else if next != v.Range {
						v.Range = next
						changed, src = true, -1
					}
				}
				for _, f := range []*string{&v.Formula1, &v.Formula2} {
					if *f == "" {
						continue
					}
					next, err := rewriteFormulaRefs(*f, sh.name, m)
					if err != nil {
						return err
					}
					if next != *f {
						*f = next
						changed, src = true, -1
					}
				}
				if drop {
					continue
				}
				outVal = append(outVal, v)
				outSrc = append(outSrc, src)
			}
			if changed {
				add(func() {
					sh.extras.validations = outVal
					sh.extras.validationSource = outSrc
					sh.extras.validationChanged = true
				})
			}
		}
		if len(e.links) > 0 {
			updates := map[position]string{}
			for pos, target := range e.links {
				if !strings.HasPrefix(target, "#") {
					continue
				}
				next, err := rewriteFormulaRefs(target[1:], sh.name, m)
				if err != nil {
					return err
				}
				if next != target[1:] {
					updates[pos] = "#" + next
				}
			}
			if len(updates) > 0 {
				updates := updates
				add(func() {
					for pos, next := range updates {
						sh.extras.links[pos] = next
						if sh.extras.linksChanged == nil {
							sh.extras.linksChanged = map[position]bool{}
						}
						sh.extras.linksChanged[pos] = true
					}
				})
			}
		}
		for i := range e.drawings {
			if e.drawings[i].format != "chart" {
				continue
			}
			next, err := rewriteChartXML(e.drawings[i].data, m)
			if err != nil {
				return err
			}
			if next != e.drawings[i].data {
				i, next := i, next
				add(func() { sh.extras.drawings[i].data = next })
			}
		}
		if !m.external {
			for i := range e.pivots {
				pt := e.pivots[i]
				source := e.pivotOptions[pt.Name].SourceSheet
				if source == "" {
					source = sh.name
				}
				if !strings.EqualFold(source, m.sheet) {
					continue
				}
				next, err := rewriteSqref(pt.Source, m, true)
				if err != nil {
					return err
				}
				if next == "" {
					return fmt.Errorf("edit removes pivot source")
				}
				if next != pt.Source {
					i, next := i, next
					add(func() { sh.extras.pivots[i].Source = next })
				}
			}
		}
		if sh.file != "" && b.source[sh.file] != "" {
			if strings.Contains(b.source[sh.file], "conditionalFormatting") {
				next, changed, err := rewriteConditionalFormattingXML(b.source[sh.file], sh.name, m, sameSheet)
				if err != nil {
					return err
				}
				if changed {
					file, next := sh.file, next
					add(func() { b.source[file] = next })
				}
			}
		}
	}

	for file, raw := range b.source {
		if strings.HasPrefix(file, "xl/pivotCache/") && strings.HasSuffix(file, ".xml") {
			next, changed, err := rewritePivotCacheRef(raw, m.sheet, m, b.renames)
			if err != nil {
				return err
			}
			if changed {
				file, next := file, next
				add(func() { b.source[file] = next })
			}
		}
		if strings.HasPrefix(file, "xl/charts/") && strings.HasSuffix(file, ".xml") {
			next, err := rewriteChartXML(raw, m)
			if err != nil {
				return err
			}
			if next != raw {
				file, next := file, next
				add(func() { b.source[file] = next })
			}
		}
	}
	if !commitChanges {
		return nil
	}
	for _, f := range commit {
		f()
	}
	return nil
}
