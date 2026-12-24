"""Compare external XLSX files against Go snapshots and reserialized copies.

将外部 XLSX 文件与 Go 生成的快照和重新保存的副本进行比对。
"""
from datetime import date, datetime, time, timedelta
from pathlib import Path
from math import isclose
import json
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula


def normalize(cell):
    v = cell.value
    if isinstance(v, ArrayFormula):
        v = v.text
    elif isinstance(v, DataTableFormula):
        v = v.ref
    elif isinstance(v, timedelta):
        v = round(v.total_seconds() * 1000)
    elif isinstance(v, time):
        v = "0000-01-01T" + v.isoformat(timespec="milliseconds")
    elif isinstance(v, date):
        if not isinstance(v, datetime):
            v = datetime.combine(v, time())
        v = v.isoformat(timespec="milliseconds")
    return [cell.data_type, v]


def check_parts(path, target):
    with ZipFile(path) as before, ZipFile(target) as after:
        # An edit can invalidate the calculation chain. Every other original part must survive.
        # 编辑可能使计算链失效，其余原有部件均须保留。
        missing = set(before.namelist()) - set(after.namelist())
        assert not [n for n in missing if not n.endswith("/") and n != "xl/calcChain.xml"], missing
        for name in before.namelist():
            if name.endswith("/"):
                continue
            if name.startswith(("xl/charts/", "xl/drawings/", "xl/media/",
                                "xl/tables/", "xl/pivotTables/", "xl/pivotCache/",
                                "xl/externalLinks/", "xl/slicers/", "xl/slicerCaches/",
                                "xl/threadedComments/", "xl/persons/", "xl/model/",
                                "xl/embeddings/", "customXml/", "xl/vbaProject.bin")):
                assert before.read(name) == after.read(name), name
            if not name.startswith("xl/worksheets/") or not name.endswith(".xml"):
                continue
            # The reference library omits some extensions. Compare XML directly.
            # 参考库会忽略部分扩展，因此直接比对 XML。
            left = ET.fromstring(before.read(name))
            right = ET.fromstring(after.read(name))
            for tag in ("extLst", "conditionalFormatting", "dataValidations", "drawing",
                        "sheetProtection", "tableParts", "hyperlinks"):
                def nodes(root):
                    return [ET.tostring(n) for n in root.findall("{*}" + tag)]
                assert nodes(left) == nodes(right), (name, tag)


def compare(path, target):
    check_parts(path, target)
    expected = openpyxl.load_workbook(path)
    result = openpyxl.load_workbook(target)
    data = json.loads(Path(str(target) + ".json").read_text(encoding="utf-8"))
    assert expected.sheetnames == result.sheetnames == [item["name"] for item in data]
    count = 0
    for ws, output, parsed in zip(expected, result, data):
        assert set(ws.merged_cells.ranges) == set(output.merged_cells.ranges)
        assert len(ws._charts) == len(output._charts)
        assert len(ws._pivots) == len(output._pivots)
        assert sorted(ws.tables) == sorted(output.tables)
        assert len(ws.conditional_formatting) == len(output.conditional_formatting)
        assert len(ws.data_validations.dataValidation) == len(output.data_validations.dataValidation)
        # Sparse iteration avoids materializing empty cells in large rectangular ranges.
        # 稀疏遍历可以避免为大型矩形区域中的空白单元格创建对象。
        original = {c.coordinate: normalize(c) for c in ws._cells.values() if c.value is not None}
        saved = {c.coordinate: normalize(c) for c in output._cells.values() if c.value is not None}
        for label, actual in (("read", parsed["cells"]), ("saved", saved)):
            for ref in original.keys() | actual.keys():
                a, b = original.get(ref), actual.get(ref)
                if a == b:
                    continue
                if a and b and a[0] == b[0] == "n" and isclose(a[1], b[1], rel_tol=1e-14):
                    continue
                raise AssertionError(f"{label} {ws.title}!{ref}: {a!r} != {b!r}")
        count += len(original)
    expected.close()
    result.close()
    return count


if __name__ == "__main__":
    source, dest = map(Path, sys.argv[1:])
    failures = total = cells = 0
    for output in sorted(dest.glob("*.xlsx")):
        try:
            cells += compare(source / output.name, output)
            total += 1
        except Exception as exc:
            print(output.name, type(exc).__name__, ascii(str(exc))[:400])
            failures += 1
    print(f"{total} workbooks, {cells} populated cells, {failures} failures")
    sys.exit(bool(failures))
