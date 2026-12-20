"""Check the Persian sorting fixture package and reconcile its caches from raw rows."""
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from build_sorting_inspection import build
from qa_batch import inspect


class SortingInspectionTests(unittest.TestCase):
    def test_workbooks(self):
        with tempfile.TemporaryDirectory() as directory:
            for demo in (False, True):
                with self.subTest(demo=demo):
                    path = Path(directory) / f"sorting-{demo}.xlsx"
                    build(path, demo=demo)
                    audit = inspect(path)
                    self.assertEqual(audit["status"], "PASS", audit["errors"])
                    self.assertEqual(audit["stats"]["tables"], 3)
                    self.assertEqual(audit["stats"]["calculated_columns"], 10)
                    with ZipFile(path) as book:
                        shared = ET.fromstring(book.read("xl/sharedStrings.xml"))
                        strings = ["".join(item.itertext()) for item in shared]
                        sheets = [
                            ET.fromstring(book.read(f"xl/worksheets/sheet{i}.xml"))
                            for i in range(1, 5)
                        ]
                        cells = [
                            {cell.attrib["r"]: cell for cell in sheet.findall(".//{*}c")}
                            for sheet in sheets
                        ]
                        self.assertTrue(all(sheet.find(".//{*}sheetView").get("rightToLeft") == "1"
                                            for sheet in sheets))
                    report, inspection, runs, materials = cells

                    def value(sheet_cells, address):
                        cell = sheet_cells.get(address)
                        cache = cell.findtext("{*}v") if cell is not None else None
                        if cache in (None, ""):
                            return None
                        return strings[int(cache)] if cell.get("t") == "s" else float(cache)

                    if not demo:
                        self.assertIsNone(value(inspection, "A5"))
                        self.assertIsNone(value(runs, "A5"))
                        self.assertIsNone(value(materials, "A5"))
                        self.assertIsNone(value(report, "B10"))
                        continue

                    weights = {value(inspection, f"A{r}"): value(inspection, f"C{r}")
                               for r in range(5, 9)}
                    log = [[value(runs, f"{column}{r}") for column in "BDEFG"] for r in range(5, 9)]
                    sorted_weight = sum(weights[k] for k in {entry[0] for entry in log})
                    waste = sum(entry[1] for entry in log)
                    net = sum(entry[2] - entry[3] for entry in log)
                    labor = sum((entry[2] - entry[3]) * entry[4] for entry in log) / 60
                    checks = {"B10": sum(weights.values()), "B11": sorted_weight, "B12": waste,
                              "B13": waste / sorted_weight, "B14": net, "B15": labor}
                    self.assertEqual(checks["B11"], 150)
                    for address, expected in checks.items():
                        self.assertAlmostEqual(value(report, address), expected)
                        self.assertIsNotNone(report[address].find("{*}f"))
                    self.assertEqual(value(runs, "B5"), "001")
                    self.assertEqual(value(inspection, "I6"), 0)
                    self.assertIsNone(value(inspection, "I7"))
                    self.assertEqual(value(inspection, "I8"), 0)
                    self.assertIsNone(value(inspection, "L8"))
                    self.assertIsNone(value(materials, "B6"))
                    self.assertIn("EXACT(Inspections[شناسه محموله]", runs["I5"].findtext("{*}f"))
                    self.assertIn("ISNUMBER", inspection["I5"].findtext("{*}f"))
