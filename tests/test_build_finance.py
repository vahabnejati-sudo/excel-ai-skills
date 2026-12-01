import sys,tempfile,unittest,zipfile,xml.etree.ElementTree as ET
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_finance import build
from audit_xlsx import scan
NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
class FinanceWorkbook(unittest.TestCase):
    def test_native_workbooks(self):
        with tempfile.TemporaryDirectory() as d:
            for kind in ("pnl","cost"):
                for lang,cal,year in [("fa","jalali",1405),("en","gregorian",2026),("bilingual","jalali",1403)]:
                    p=Path(d)/f"{kind}-{lang}.xlsx";build(p,kind,lang,cal,year,"IRR")
                    self.assertFalse([x for x in scan(p) if x["severity"]=="error"])
                    with zipfile.ZipFile(p) as z:
                        self.assertIsNone(z.testzip())
                        xml=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                        cells={c.get("r"):c for c in xml.findall(".//m:c",NS)}
                        self.assertEqual(xml.find(".//m:sheetView",NS).get("rightToLeft")=="1",lang!="en")
                        if kind=="pnl":
                            self.assertIn("xl/charts/chart1.xml",z.namelist())
                            self.assertIn("xl/tables/table1.xml",z.namelist())
                            self.assertIn("SUMIFS",cells["B9"].find("m:f",NS).text)
                            self.assertIn("$B$5=$B$4",cells["B9"].find("m:f",NS).text)
                        else:
                            self.assertIn("SUM('ورودی‌ها'!B6:B11)" if lang=="fa" else "SUM(Inputs!B6:B11)",cells["B7"].find("m:f",NS).text)
                            self.assertIn("'ورودی‌ها'!B20<1" if lang=="fa" else "Inputs!B20<1",cells["B11"].find("m:f",NS).text)
    def test_currency_required(self):
        with tempfile.TemporaryDirectory() as d:
            with self.assertRaises(ValueError):build(Path(d)/"x.xlsx","pnl","en","gregorian",2026,"")
