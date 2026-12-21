"""Exercise the read-only XLSX route with generated workbooks."""
import hashlib
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

import xlsxwriter

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
from xlsx_source import read_xlsx


class XlsxSourceTests(unittest.TestCase):
    def test_cli_profiles_typed_rows_and_preserves_original(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "source.xlsx"
            with xlsxwriter.Workbook(path, {"date_1904": True}) as book:
                book.add_worksheet("دیگر")
                sheet = book.add_worksheet("بازرسی")
                sheet.write_row("B3", ["شناسه", "وزن", "توضیحات"])
                sheet.write_string("B4", "001")
                sheet.write_number("C4", 0)
                sheet.write_string("D4", "=متن")
                sheet.write_string("B5", "002")
                sheet.write_formula("C5", "=1+1", None, 2)
                sheet.write_number("B6", 3, book.add_format({"num_format": "000"}))
                sheet.write_number("C6", 1.25)
                sheet.write_string("B7", "004")
                sheet.write_string("C7", "۱٫۲۵")
                sheet.write_string("B9", "005")
                sheet.write_formula("C9", "=NA()", None, "#N/A")
                sheet.write_string("B10", "006")
                sheet.write_string("C10", "۰")
                sheet.write_string("B11", "007")

            schema = Path(directory) / "schema.json"
            schema.write_text(json.dumps({"key": ["id"], "fields": [
                {"name": "id", "source": "شناسه", "kind": "identifier"},
                {"name": "mass", "source": "وزن", "kind": "number", "required": True, "decimal": "٫"},
            ]}), encoding="utf-8")
            original = hashlib.sha256(path.read_bytes()).hexdigest()
            response = subprocess.check_output([
                sys.executable, str(SCRIPTS / "data_engine.py"), str(path), str(schema),
                "--sheet", "بازرسی", "--range", "B3:D11",
            ], text=True)
            report = json.loads(response)
            self.assertEqual(report["source"], {"format": "xlsx", "sheet": "بازرسی",
                                               "range": "B3:D11", "date_system": "1904"})
            self.assertEqual(report["counts"], {"source": 8, "blank": 1, "valid": 3, "invalid": 4})
            self.assertEqual(report["unmapped_headers"], ["توضیحات"])
            zero, calculated, numeric_id, local, blank, error, text_zero, missing = report["rows"]
            self.assertEqual(zero["normalized"], {"id": "001", "mass": "0"})
            self.assertEqual(zero["raw"][2], "=متن")
            self.assertEqual(calculated["source_cells"]["1"]["stored"], "2")
            self.assertEqual(calculated["source_cells"]["1"]["formula"], "1+1")
            self.assertEqual(calculated["issues"], [{"code": "SOURCE_FORMULA", "field": "mass"}])
            self.assertIsNone(numeric_id["normalized"]["id"])
            self.assertEqual(numeric_id["normalized"]["mass"], "1.25")
            self.assertEqual(local["normalized"]["mass"], "1.25")
            self.assertEqual(blank["raw"], [None, None, None])
            self.assertEqual(blank["record"], 8)
            self.assertEqual(error["source_cells"]["1"]["stored"], "#N/A")
            self.assertEqual(text_zero["normalized"]["mass"], "0")
            self.assertEqual(missing["issues"], [{"code": "MISSING", "field": "mass"}])
            self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), original)

    def test_rejects_ambiguous_or_unsupported_extent(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "source.xlsx"
            with xlsxwriter.Workbook(path) as book:
                sheet = book.add_worksheet("Raw")
                sheet.write_row("A1", ["a", "b"])
                sheet.merge_range("B3:C3", "merged")
                sheet.write_array_formula("A5:B5", "{=1+2}")
            for name, selection, message in (
                ("Missing", "A1:B2", "worksheet"),
                ("Raw", "A1:B3", "merged"),
                ("Raw", "B5:B6", "array"),
                ("Raw", "A1:A1000000", "at most"),
                ("Raw", "B2:A1", "top-left"),
                ("Raw", "A1:C2", "text headers"),
            ):
                with self.subTest(selection=selection), self.assertRaisesRegex(ValueError, message):
                    read_xlsx(path, name, selection)

            modified = Path(directory) / "declared.xlsx"
            with ZipFile(path) as source, ZipFile(modified, "w") as output:
                for part in source.namelist():
                    content = source.read(part)
                    if part == "xl/worksheets/sheet1.xml":
                        content = content.replace(b"<worksheet", b"<!DOCTYPE worksheet><worksheet", 1)
                    output.writestr(part, content)
            with self.assertRaisesRegex(ValueError, "DTD/entity"):
                read_xlsx(modified, "Raw", "A1:B2")
