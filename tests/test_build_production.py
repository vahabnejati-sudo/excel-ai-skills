import sys,tempfile,unittest,zipfile,xml.etree.ElementTree as ET
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_production import build
from audit_xlsx import scan
NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
class GeneratedWorkbook(unittest.TestCase):
    def test_locales_and_native_objects(self):
        with tempfile.TemporaryDirectory() as d:
            for lang,calendar,year in [("fa","jalali",1405),("en","gregorian",2026),("bilingual","jalali",1403)]:
                p=Path(d)/(lang+".xlsx");build(p,lang,calendar,year,3)
                findings=scan(p)
                self.assertFalse([f for f in findings if f["severity"]=="error"],findings)
                with zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip())
                    self.assertIn("xl/charts/chart1.xml",z.namelist())
                    t=ET.fromstring(z.read("xl/tables/table1.xml"))
                    self.assertEqual(t.get("ref"),"A5:N8")
                    self.assertEqual(t.get("displayName"),"tblProduction")
                    sheet=ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
                    self.assertEqual(len(sheet.findall(".//m:f",NS)),15)
                    rtl=sheet.find(".//m:sheetView",NS).get("rightToLeft")
                    self.assertEqual(rtl=="1",lang!="en")
                    formulas=" ".join(f.text or "" for f in ET.fromstring(z.read("xl/worksheets/sheet1.xml")).findall(".//m:f",NS))
                    self.assertIn("SUMIFS(tblProduction",formulas)
                    self.assertIn("NA()",formulas)
                    cal=ET.fromstring(z.read("xl/worksheets/sheet3.xml"))
                    self.assertEqual(len(cal.findall(".//m:row",NS)),367 if year==1403 else 366)
    def test_capacity_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            with self.assertRaises(ValueError):build(Path(d)/"x.xlsx",capacity=0)
