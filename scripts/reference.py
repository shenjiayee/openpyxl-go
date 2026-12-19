"""Generate the fixture explicitly, or verify it without modifying files.

按需生成测试样本，或在保留原文件的情况下执行校验。
"""
import argparse
import json
from pathlib import Path

import openpyxl

DATA = Path(__file__).resolve().parents[1] / "testdata"
BOOK = DATA / "basic.xlsx"
EXPECTED = DATA / "basic.json"


def generate():
    DATA.mkdir(exist_ok=True)
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "数据"
    sheet.append(["你好", 42.5, True, "=B1*2"])
    sheet["B3"] = "尾行"
    book.create_sheet("Empty")
    book.save(BOOK)
    book.close()


def snapshot():
    book = openpyxl.load_workbook(BOOK, data_only=False)
    try:
        return [
            {"name": sheet.title, "rows": [
                [[c.data_type, c.value] for c in row]
                for row in sheet.iter_rows()
            ]}
            for sheet in book
        ]
    finally:
        book.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--generate", action="store_true")
    args = parser.parse_args()
    if args.generate:
        generate()
        EXPECTED.write_text(json.dumps(snapshot(), ensure_ascii=False, indent=2) + "\n",
                            encoding="utf-8")
    if snapshot() != json.loads(EXPECTED.read_text(encoding="utf-8")):
        raise SystemExit("Reference mismatch: review basic.json and workbook")
    print("openpyxl", openpyxl.__version__, "OK", BOOK.name)
