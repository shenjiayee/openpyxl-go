package openpyxl

import (
	"encoding/xml"
	"fmt"
	"net/url"
	"path"
	"strings"
)

// reachable follows internal package relationships only. The empty source is
// the package root. An iterative walk also handles cycles in drawing metadata.
// reachable 沿包内关系遍历，空路径代表包根。迭代遍历配合已访问集合可处理绘图元数据中的循环引用。
func (p parts) reachable(roots []string, skipWorkbookCaches string) (map[string]bool, error) {
	seen := make(map[string]bool)
	todo := append([]string(nil), roots...)
	for len(todo) > 0 {
		src := todo[len(todo)-1]
		todo = todo[:len(todo)-1]
		if seen[src] {
			continue
		}
		seen[src] = true
		file := relFile(src)
		data, ok := p[file]
		if !ok {
			continue
		}
		seen[file] = true
		var links struct {
			Items []relationship `xml:"Relationship"`
		}
		if err := xml.Unmarshal([]byte(data), &links); err != nil {
			return nil, fmt.Errorf("%s: %w", file, err)
		}
		for _, link := range links.Items {
			if link.Mode == "External" || src == skipWorkbookCaches && src != "" && pathKind(link.Kind) == "pivotCacheDefinition" {
				continue
			}
			target, _, _ := strings.Cut(link.Target, "#")
			if target == "" {
				continue
			}
			if strings.HasPrefix(target, "/") {
				target = strings.TrimPrefix(path.Clean(target), "/")
			} else {
				target = path.Join(path.Dir(src), target)
			}
			if _, found := p[target]; !found {
				if decoded, err := url.PathUnescape(target); err == nil {
					target = decoded
				}
			}
			todo = append(todo, target)
		}
	}
	return seen, nil
}

// Remove only parts owned by deleted sheets. Shared media and unrelated
// extensions must survive even if they are also reachable from a deleted sheet.
// 只清理被删除工作表独占的部件。即使该页引用了共享媒体或其他扩展，也要保留仍在使用的部件。
func (p parts) removeSheets(bookPath string, book *document, removed map[string]xmlBlock) error {
	file := relFile(bookPath)
	rels, err := splitXML(p[file])
	if err != nil {
		return err
	}
	var roots []string
	for i, rel := range rels.blocks {
		id := attr(rel.raw, "Id")
		if _, drop := removed[id]; !drop {
			continue
		}
		if kind := pathKind(attr(rel.raw, "Type")); kind != "worksheet" && kind != "chartsheet" {
			return fmt.Errorf("unexpected relationship %s for removed sheet", id)
		}
		target, err := p.target(bookPath, id)
		if err != nil {
			return err
		}
		roots = append(roots, target)
		rels.blocks[i].raw = ""
	}
	candidates, err := p.reachable(roots, "")
	if err != nil {
		return err
	}
	p[file] = rels.String()
	return p.pruneCaches(bookPath, book, candidates)
}

func (p parts) pruneCaches(bookPath string, book *document, candidates map[string]bool) error {
	file := relFile(bookPath)
	if data := book.get("pivotCaches"); data != "" {
		rels, err := splitXML(p[file])
		if err != nil {
			return err
		}
		// A pivot cache is also directly linked by the workbook. Ignore that
		// link while checking if any surviving pivot still needs the cache.
		// 工作簿本身也引用缓存。检查剩余透视表时要暂时忽略这条直接路径，
		// 否则即使最后一个使用者已删除，缓存仍然可达。
		// Ignore direct workbook-to-cache edges during this walk. Otherwise every
		// cache would still look live after its last pivot table was removed.
		used, err := p.reachable([]string{""}, bookPath)
		if err != nil {
			return err
		}
		caches, err := splitXML(data)
		if err != nil {
			return err
		}
		left := len(caches.blocks)
		for i, rel := range rels.blocks {
			if pathKind(attr(rel.raw, "Type")) != "pivotCacheDefinition" {
				continue
			}
			id := attr(rel.raw, "Id")
			target, err := p.target(bookPath, id)
			if err != nil {
				return err
			}
			if used[target] || !candidates[target] {
				continue
			}
			rels.blocks[i].raw = ""
			for j, entry := range caches.blocks {
				if attr(entry.raw, "id") == id {
					caches.blocks[j].raw = ""
					left--
				}
			}
		}
		if left == 0 {
			book.put("pivotCaches", "")
		} else {
			book.put("pivotCaches", caches.String())
		}
		p[file] = rels.String()
	}
	return p.prune(candidates)
}
func (p parts) prune(candidates map[string]bool) error {
	// 候选集合来自被删除的关系，存活集合从包根重新遍历。只删除两者的差集，
	// 以保留共享图片、共享缓存和不属于此次操作的扩展部件。
	// Candidates come from detached relationships. Walk again from the package root
	// and remove only candidates outside that live set, preserving shared assets and unrelated parts.
	live, err := p.reachable([]string{""}, "")
	if err != nil {
		return err
	}
	for name := range candidates {
		if !live[name] && name != manifest {
			delete(p, name)
		}
	}
	types, err := splitXML(p[manifest])
	if err != nil {
		return err
	}
	for i, item := range types.blocks {
		part := strings.TrimPrefix(attr(item.raw, "PartName"), "/")
		if item.tag == "Override" && candidates[part] && !live[part] {
			types.blocks[i].raw = ""
		}
	}
	p[manifest] = types.String()
	return nil
}
