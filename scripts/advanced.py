"""Verify XLSX relationships and application-level semantics in test fixtures.

验证测试工作簿的 XLSX 部件关系和应用层行为。
"""
import sys
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.chart import LineChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

action, path = sys.argv[1:]
if action == "create":
    book = Workbook()
    ws = book.active
    ws.title = "Data"
    for row in [("Group", "Amount"), ("A", 2), ("B", 3), ("A", 5)]:
        ws.append(row)
    ws.add_table(Table(displayName="Sales", ref="A1:B4"))
    ws["A2"].comment = Comment("Keep this", "Example")
    ws["A3"].hyperlink = "https://example.com/"
    ws.row_dimensions[2].height = 29
    ws.column_dimensions["A"].width = 24
    ws.freeze_panes = "B2"
    rule = DataValidation(type="list", formula1='"A,B"')
    ws.add_data_validation(rule)
    rule.add("A2:A4")
    chart = LineChart()
    chart.add_data(Reference(ws, min_col=2, min_row=2, max_row=4))
    ws.add_chart(chart, "H1")
    book.create_sheet("Hidden").sheet_state = "hidden"
    book.save(path)
else:
    book = load_workbook(path)
    ws = book["Data"]
    if action == "check_notes":
        assert ws["A2"].hyperlink.target == "https://example.com/new"
        assert ws["D1"].hyperlink.location == "Data!A2"
        assert ws["B2"].comment.text == "modified" and ws["B2"].comment.author == "C"
        assert ws["A3"].comment.text == "another"
        assert ws.tables["Sales"].tableStyleInfo.name == "TableStyleMedium2"
        assert ws.tables["Sales"].column_names == ["Name", "Cost"]
        book.close()
        sys.exit(0)
    if action == "check_old":
        assert ws["A2"].comment.text == "Keep this"
        assert ws["A3"].hyperlink.target == "https://example.com/"
        assert ws.row_dimensions[2].height == 29
        assert ws.column_dimensions["A"].width == 24
        assert ws.tables["Sales"].ref == "A1:B4"
        assert book["Hidden"].sheet_state == "hidden"
        assert book["Added"]["A1"].value == "ok"
        assert ws["B2"].value == 9
        assert len(ws._charts) == 2
        assert len(ws.data_validations.dataValidation) == 2
    elif action == "check_new":
        assert len(ws._charts) == 4
        assert ws._charts[0].series[0].val.numRef.f == "'Data'!$B$2:$B$4"
        assert ws.auto_filter.ref == "A1:B4"
        assert len(ws.conditional_formatting) == 1
        assert ws.data_validations.dataValidation[0].formula1 == "0"
        assert ws["E2"].value == 7 and ws["E4"].value == 10
        pivot, = ws._pivots
        assert pivot.name == "Summary" and pivot.location.ref == "D1:E4"
        assert pivot.cache.cacheSource.worksheetSource.ref == "A1:B4"
        assert pivot.cache.records.count == 3
        with ZipFile(path) as archive:
            assert archive.read("xl/media/image1.png").startswith(b"\x89PNG")
            drawing = ET.fromstring(archive.read("xl/drawings/drawing1.xml"))
            pic, = [anchor for anchor in drawing if anchor.find("{*}pic") is not None]
            assert pic.findtext("{*}from/{*}col") == "5"
            assert pic.findtext("{*}from/{*}row") == "0"
            embed = next(iter(pic.find(".//{*}blip").attrib.values()))
            rels = ET.fromstring(archive.read("xl/drawings/_rels/drawing1.xml.rels"))
            assert any(rel.get("Id") == embed and rel.get("Target") == "/xl/media/image1.png"
                       for rel in rels)
            for name in archive.namelist():
                if name.endswith((".xml", ".rels")):
                    ET.fromstring(archive.read(name))
    else:
        raise ValueError(action)
    rules = ws.conditional_formatting["B2:B4"]
    assert len(rules) == 2
    assert rules[1].formula == ["B2<3"]
    assert rules[1].dxf.fill.fgColor.rgb == "FFFFFF00"
    assert ws.freeze_panes == "B2"
book.close()
