import sys,tempfile,unittest,zipfile,xml.etree.ElementTree as ET
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_quality import build
from audit_xlsx import scan
NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
class QualityWorkbook(unittest.TestCase):
    def test_all_modes(self):
        with tempfile.TemporaryDirectory() as d:
            for lang,cal,year in [("fa","jalali",1405),("en","gregorian",2026),("bilingual","jalali",1403)]:
                p=Path(d)/(lang+".xlsx");build(p,lang,cal,year,3)
                self.assertFalse([x for x in scan(p) if x["severity"]=="error"])
                with zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip());self.assertIn("xl/charts/chart1.xml",z.namelist());self.assertIn("xl/tables/table2.xml",z.namelist())
                    for sh in (1,2,3):
                        root=ET.fromstring(z.read(f"xl/worksheets/sheet{sh}.xml"))
                        self.assertEqual(root.find(".//m:sheetView",NS).get("rightToLeft")=="1",lang!="en")
                        self.assertIsNotNone(root.find("m:sheetProtection",NS))
                    def formula(sh,cell):
                        root=ET.fromstring(z.read(f"xl/worksheets/sheet{sh}.xml"))
                        return next(c.find("m:f",NS).text for c in root.findall(".//m:c",NS) if c.get("r")==cell)
                    self.assertIn("B7+B8+B9+B13",formula(1,"B21"))
                    self.assertIn("تأییدنشده" if lang=="fa" else "UNVERIFIED",formula(2,"K6"))
                    self.assertIn("'گزارش'!$B$4" if lang=="fa" else "Report!$B$4",formula(3,"L6"))
                with self.assertRaises(ValueError):build(p,lang,cal,year,3)
