"""Structural tests for P01-C, not an Excel rendering certification."""
import base64
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"scripts"))
from theme_engine import resolve
from layout_engine import card_slots, approved_logo, write_selector, DashboardLayout
from build_production import build
import xlsxwriter

NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "d":"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"}
PNG=base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+Wj0sAAAAASUVORK5CYII=")

class LayoutEngineTests(unittest.TestCase):
    def test_card_grid(self):
        self.assertEqual(card_slots(0),[])
        slots=card_slots(8)
        self.assertEqual([(s.row,s.col) for s in slots],[(6,0),(6,3),(6,6),(6,9),(10,0),(10,3),(10,6),(10,9)])
        self.assertTrue(all(s.last_col==s.col+1 for s in slots))
        self.assertEqual(card_slots(3,columns=2)[2].row,10)
        for n in (-1,25,1.5):
            with self.assertRaises(ValueError):card_slots(n)

    def test_logo_local_permission_and_validation(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"fixture.png";p.write_bytes(PNG)
            self.assertIsNone(approved_logo(resolve({})))
            theme=resolve({"owner":"Fixture","brand":{"kind":"user_approved",
                  "primary":"#123456","logo_file":str(p),"logo_permitted":True}})
            stream,sx,sy=approved_logo(theme)
            self.assertEqual(stream.getvalue(),PNG)
            self.assertGreater(sx,0);self.assertGreater(sy,0)
            p.write_bytes(b"not an image")
            with self.assertRaises(ValueError):approved_logo(theme)
            p.unlink()
            with self.assertRaises(ValueError):approved_logo(theme)
            with self.assertRaises(ValueError):approved_logo({"logo":{"local_file":"https://example.com/logo.png"}})

    def test_native_selector_and_literal_header(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"controls.xlsx"
            with xlsxwriter.Workbook(str(p)) as w:
                s=w.add_worksheet()
                f=w.add_format()
                layout=DashboardLayout(s,resolve({"locale":"en"}))
                layout.configure()
                layout.header("=literal","https://example.com",f,f,f)
                write_selector(s,4,0,["Month","Year"],"Month",f)
                with self.assertRaises(ValueError):write_selector(s,4,1,["Month","Month"],"Month",f)
                with self.assertRaises(ValueError):write_selector(s,4,1,["Month"],"Year",f)
                with self.assertRaises(ValueError):write_selector(s,4,1,["a,b"],"a,b",f)
            with zipfile.ZipFile(p) as z:
                s=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                self.assertFalse(s.findall(".//m:f",NS))
                self.assertFalse(s.findall(".//m:hyperlink",NS))
                self.assertEqual(s.find("m:dataValidations/m:dataValidation",NS).get("sqref"),"A5")

    def test_native_logo_and_chart_layout(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"fixture.png";p.write_bytes(PNG)
            out=Path(d)/"report.xlsx"
            req={"owner":"نمونه آزمایشی","brand":{"kind":"user_approved","primary":"#234B35",
                    "logo_file":str(p),"logo_permitted":True}}
            build(out,"fa","jalali",1405,2,design_request=req)
            with zipfile.ZipFile(out) as z:
                self.assertIsNone(z.testzip())
                self.assertTrue(any(n.startswith("xl/media/") and z.read(n)==PNG for n in z.namelist()))
                self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                sheet=ET.fromstring(z.read("xl/worksheets/sheet4.xml"))
                self.assertEqual(sheet.find("m:sheetViews/m:sheetView",NS).get("rightToLeft"),"1")
                self.assertEqual(len(sheet.findall("m:hyperlinks/m:hyperlink",NS)),3)
                merges={c.get("ref") for c in sheet.findall("m:mergeCells/m:mergeCell",NS)}
                self.assertIn("A1:I2",merges);self.assertIn("J1:L2",merges)
                self.assertIn("A7:B8",merges)
                self.assertIn("A9:B9",merges)
                formulas={c.get("r"):c.find("m:f",NS).text for c in sheet.findall(".//m:c",NS) if c.find("m:f",NS) is not None}
                self.assertEqual(set(formulas),{"A9","D9","G9","J9","A13","D13","G13","J13"})
                self.assertIn("ISNUMBER",formulas["A9"])
                drawings=[ET.fromstring(z.read(n)) for n in z.namelist() if n.startswith("xl/drawings/drawing") and n.endswith(".xml")]
                self.assertTrue(any(t.find(".//d:pic",NS) is not None for t in drawings))
                self.assertTrue(any(t.find(".//d:graphicFrame",NS) is not None for t in drawings))
                report=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                self.assertTrue(report.findall("m:dataValidations/m:dataValidation",NS))

if __name__=="__main__":
    unittest.main()
