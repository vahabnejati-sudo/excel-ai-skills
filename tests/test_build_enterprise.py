import sys,tempfile,unittest,zipfile,xml.etree.ElementTree as ET
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_enterprise import build
from enterprise_math import catalog
from audit_xlsx import scan
NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
class EnterpriseWorkbook(unittest.TestCase):
    def test_modes(self):
        with tempfile.TemporaryDirectory() as d:
            for lang,cal,year in [("fa","jalali",1405),("en","gregorian",2026),("bilingual","jalali",1403)]:
                p=Path(d)/(lang+".xlsx");build(p,lang,cal,year,"Synthetic empty","IRR")
                self.assertFalse([x for x in scan(p) if x["severity"]=="error"])
                with zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip());self.assertIn("xl/charts/chart1.xml",z.namelist())
                    def root(n):return ET.fromstring(z.read(f"xl/worksheets/sheet{n}.xml"))
                    self.assertEqual(root(1).find(".//m:sheetView",NS).get("rightToLeft")=="1",lang!="en")
                    for n in (1,2,3,4,5):self.assertIsNotNone(root(n).find("m:sheetProtection",NS))
                    def formula(n,cell):
                        return next(c.find("m:f",NS).text for c in root(n).findall(".//m:c",NS) if c.get("r")==cell)
                    self.assertIn("$C$4=0",formula(1,"E6"))
                    self.assertIn("خارج حد مقایسه" if lang=="fa" else "OUTSIDE_LIMIT",formula(3,"L6"))
                    self.assertIn('G6="بله"' if lang=="fa" else 'G6="Y"',formula(3,"K6"))
                    self.assertIn("NA()",formula(2,"B8"))
                    self.assertEqual(len(root(3).findall(".//m:f",NS)),len(catalog())*12*5)
                with self.assertRaises(ValueError):build(p,lang,cal,year,"test","IRR")
