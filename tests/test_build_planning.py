import sys,tempfile,unittest,zipfile,xml.etree.ElementTree as ET
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_planning import build
from audit_xlsx import scan
NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
class PlanningWorkbook(unittest.TestCase):
    def test_all_locales(self):
        with tempfile.TemporaryDirectory() as d:
            for lang,cal,year in [("fa","jalali",1405),("en","gregorian",2026),("bilingual","jalali",1403)]:
                p=Path(d)/(lang+".xlsx");build(p,lang,cal,year,"Demo scope","kg",3)
                self.assertFalse([x for x in scan(p) if x["severity"]=="error"])
                with zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip())
                    self.assertIn("xl/charts/chart1.xml",z.namelist())
                    self.assertIn("xl/tables/table2.xml",z.namelist())
                    xml=ET.fromstring(z.read("xl/worksheets/sheet1.xml"));cells={c.get("r"):c for c in xml.findall(".//m:c",NS)}
                    self.assertIn("B8=B10",cells["B13"].find("m:f",NS).text)
                    self.assertIn("B23/B20",cells["B25"].find("m:f",NS).text)
                    self.assertEqual(xml.find(".//m:sheetView",NS).get("rightToLeft")=="1",lang!="en")
                    t=ET.fromstring(z.read("xl/tables/table1.xml"));self.assertEqual(t.get("ref"),"A5:V8")
                    process=ET.fromstring(z.read("xl/worksheets/sheet3.xml"));self.assertEqual(len(process.findall(".//m:f",NS)),3)
                    equipment=ET.fromstring(z.read("xl/worksheets/sheet5.xml"))
                    self.assertEqual(len(equipment.findall(".//m:f",NS)),15)
                    self.assertIn("xl/tables/table3.xml",z.namelist())
    def test_scope_required(self):
        with tempfile.TemporaryDirectory() as d:
            with self.assertRaises(ValueError):build(Path(d)/"x.xlsx","fa","jalali",1405,"","kg")
