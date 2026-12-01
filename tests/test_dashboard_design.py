"""Regression tests for the additional executive dashboard, not an Excel rendering test."""
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from build_production import build as production
from build_planning import build as planning
from build_quality import build as quality
from build_finance import build as finance
from build_enterprise import build as enterprise
from audit_xlsx import scan
from workbook_locale import sheet_name, translate_formula

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

class DashboardDesignTests(unittest.TestCase):
    def test_all_families_preserve_original_sheets_and_formula_links(self):
        cases = [
            ("production", lambda p: production(p, "fa", "jalali", 1405, 2), ["Report", "Data", "Calendar"], "Report!B9"),
            ("planning", lambda p: planning(p, "fa", "jalali", 1405, "Test", "kg", 2), ["Report", "Plan", "OPC_FPC", "Calendar", "Equipment"], "Report!B11"),
            ("quality", lambda p: quality(p, "fa", "jalali", 1405, 2), ["Report", "Checks", "CAPA", "Calendar"], "Report!B6"),
            ("pnl", lambda p: finance(p, "pnl", "fa", "jalali", 1405, "IRR"), ["Report", "Inputs", "Calendar"], "Report!B12"),
            ("cost", lambda p: finance(p, "cost", "fa", "jalali", 1405, "IRR"), ["Report", "Inputs", "Calendar"], "Report!B7"),
            ("enterprise", lambda p: enterprise(p, "fa", "jalali", 1405, "Test", "IRR"), ["Scorecard", "Trend", "Inputs", "Catalog", "Calendar"], "Scorecard!$C$4"),
        ]
        with tempfile.TemporaryDirectory() as tmp:
            for name, build, original, expected_ref in cases:
                with self.subTest(family=name):
                    path = Path(tmp) / (name + ".xlsx")
                    build(path)
                    self.assertFalse([x for x in scan(path) if x["severity"] == "error"])
                    with zipfile.ZipFile(path) as z:
                        self.assertIsNone(z.testzip())
                        book = ET.fromstring(z.read("xl/workbook.xml"))
                        self.assertEqual([x.get("name") for x in book.findall("m:sheets/m:sheet", NS)], [sheet_name(n,"fa") for n in original + ["Dashboard"]])
                        self.assertEqual(int(book.find("m:bookViews/m:workbookView", NS).get("activeTab")), len(original))
                        sheet = ET.fromstring(z.read(f"xl/worksheets/sheet{len(original)+1}.xml"))
                        self.assertEqual(sheet.find("m:sheetViews/m:sheetView", NS).get("rightToLeft"), "1")
                        self.assertIsNotNone(sheet.find("m:sheetProtection", NS))
                        formulas = {x.get("r"): x.find("m:f", NS).text for x in sheet.findall(".//m:c", NS) if x.find("m:f", NS) is not None}
                        self.assertIn(translate_formula(expected_ref,"fa",name), formulas["A9"])
                        self.assertIn("ISNUMBER", formulas["A9"])
                        self.assertGreaterEqual(len(formulas), 8)
                        self.assertEqual(len(sheet.findall("m:hyperlinks/m:hyperlink", NS)), len(original))
                        self.assertIsNotNone(sheet.find("m:drawing", NS))

if __name__ == "__main__":
    unittest.main()
