"""Build and check temporary workbooks for the Go interoperability tests.

为 Go 互操作测试创建并检查临时工作簿。
"""
import sys
from datetime import datetime, time, timedelta

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side, GradientFill, Protection
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH

action, path, mode = sys.argv[1:]
epoch = MAC_EPOCH if mode == "mac" else WINDOWS_EPOCH
stamp = datetime(2024, 2, 29, 13, 14, 15, 123000)
clock = time(9, 15, 42)
elapsed = timedelta(hours=49, minutes=10)

if action == "create":
    book = Workbook(iso_dates=mode == "iso")
    book.epoch = epoch
    sheet = book.active
    sheet.title = "数据"
    sheet["B2"] = "标题"
    sheet.merge_cells("B2:D3")
    sheet["B2"].font = Font(name="Arial", size=14, bold=True, italic=True,
                            color="FF123456", underline="single")
    sheet["B2"].fill = PatternFill("solid", fgColor="FFCCDDEE")
    sheet["B2"].alignment = Alignment(horizontal="center", wrap_text=True)
    sheet["B2"].border = Border(left=Side(style="thin", color="FF001122"))
    sheet["A5"] = stamp
    sheet["B5"] = clock
    sheet["C5"] = elapsed
    sheet["D5"] = 0.125
    sheet["D5"].number_format = '0.0% "days"'
    sheet["E5"] = "=D5*2"
    sheet["F2"] = "preserve"
    sheet["F2"].fill = GradientFill(stop=("FF112233", "FF445566"))
    sheet["F2"].protection = Protection(locked=False)
    book.save(path)
elif action == "check":
    book = load_workbook(path)
    assert book["数据"]["F2"].fill.type == "linear"
    assert not book["数据"]["F2"].protection.locked
    assert book.epoch == epoch
    sheet = book["数据"]
    assert "B2:D3" in sheet.merged_cells
    title = sheet["B2"]
    assert title.value == "标题"
    assert title.font.bold and title.font.italic and title.font.underline == "single"
    assert title.font.color.rgb == "FF123456" and title.font.size == 14
    assert title.fill.fgColor.rgb == "FFCCDDEE"
    assert title.alignment.horizontal == "center" and title.alignment.wrap_text
    assert title.border.left.style == "thin"
    assert sheet["A5"].value == stamp, sheet["A5"].value
    assert sheet["B5"].value == clock, sheet["B5"].value
    assert sheet["C5"].value == elapsed, sheet["C5"].value
    assert sheet["D5"].number_format == '0.0% "days"'
    assert sheet["E5"].value == "=D5*2"
    assert sheet["A7"].value == stamp
    assert sheet["A7"].font.strike and sheet["A7"].fill.fgColor.rgb == "FF00FF00"
    assert "A7:B7" in sheet.merged_cells
else:
    raise ValueError(action)
book.close()
