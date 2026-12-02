"""P07-B1 tests for transaction aggregation and native managerial P&L."""
import sys,tempfile,unittest,zipfile
from datetime import date
from decimal import Decimal
from pathlib import Path
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_live_pnl import build,oracle,prepare
from report_engine import Period

N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main","c":"http://schemas.openxmlformats.org/drawingml/2006/chart"}

from build_pnl_examples import request

class LivePnlTests(unittest.TestCase):
    def test_oracle_missing_coverage_and_zero(self):
        p=Period("Jan",date(2026,1,1),date(2026,2,1))
        self.assertIsNone(oracle([], [p],set(),"actual"))
        self.assertEqual(oracle([], [p],{("Jan","actual")},"actual")["net_profit"],0)
        self.assertIsNone(oracle([], [p],{("Jan","actual")},"actual")["net_margin"])
        rows=[("1",date(2026,1,31),"actual","sales",100),("2",date(2026,2,1),"actual","sales",500)]
        self.assertEqual(oracle(rows,[p],{("Jan","actual")},"actual")["net_profit"],100)

    def test_native_three_locales(self):
        with tempfile.TemporaryDirectory() as folder:
            for lang in ("fa","en","bilingual"):
                for demo in (False,True):
                    with self.subTest(lang=lang,demo=demo):
                        p=Path(folder)/(lang+str(demo)+".xlsx")
                        result=build(p,request(lang),demo=demo)["expected"]
                        if demo:
                            self.assertEqual(result["actual"]["net_sales"],1050)
                            self.assertEqual(result["actual"]["gross_profit"],450)
                            self.assertEqual(result["actual"]["operating_profit"],290)
                            self.assertEqual(result["actual"]["net_profit"],250)
                            self.assertEqual(result["actual"]["net_margin"],Decimal(250)/1050)
                            self.assertEqual(result["budget"]["net_profit"],210)
                        else:self.assertEqual(result,{"actual":None,"budget":None})
                        with zipfile.ZipFile(p) as z:
                            self.assertIsNone(z.testzip())
                            self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                            table=ET.fromstring(z.read("xl/tables/table1.xml"))
                            self.assertEqual(table.get("ref"),"A4:F19" if demo else "A4:F6")
                            self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),1)
                            report=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                            def cell(a):return report.find(".//m:c[@r='"+a+"']",N)
                            self.assertIn("SUMIFS(FinanceEntries[",cell("B14").find("m:f",N).text)
                            self.assertIn("ISNUMBER",cell("B30").find("m:f",N).text)
                            self.assertIsNotNone(report.find("m:dataValidations/m:dataValidation[@sqref='B5']",N))
                            for a,v in (("B28",250),("C28",210),("D28",40)):
                                if demo:self.assertEqual(float(cell(a).find("m:v",N).text),v)
                                else:self.assertFalse(cell(a).find("m:v",N).text)
                            chart=ET.fromstring(z.read("xl/charts/chart1.xml"))
                            self.assertEqual(len(chart.findall(".//c:barChart/c:ser",N)),2)
                            self.assertIn(b"FF123456",z.read("xl/styles.xml"))
    def test_reject_invalid_source(self):
        for patch in ({"currency":""},{"periods":[]},{"scale":""}):
            with self.assertRaises(ValueError):prepare({**request(),**patch})
        for raw in (["001","2026-01-01","actual","sales",1],["X","2026-04-01","actual","sales",1],
                    ["X","2026-01-01","actual","sales",-1],["X","2026-01-01","actual","unknown",1]):
            r=request();r["demo_rows"].append(raw)
            with tempfile.TemporaryDirectory() as d,self.assertRaises(ValueError):build(Path(d)/"invalid.xlsx",r,demo=True)

if __name__=="__main__":unittest.main()
