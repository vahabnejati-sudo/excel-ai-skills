"""P07-E exact coverage, aggregation and native chart checks."""
import sys,tempfile,unittest,zipfile
from pathlib import Path
from decimal import Decimal
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_live_enterprise import build,prepare,reference
from build_enterprise_examples import request
N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main","c":"http://schemas.openxmlformats.org/drawingml/2006/chart"}
def cell(tree,addr):return tree.find(".//m:c[@r='"+addr+"']",N)
class LiveEnterpriseTests(unittest.TestCase):
    def test_reference(self):
        r=request();_,_,defs,_=prepare(r);rows=r["demo_rows"]
        v=reference(defs,rows,list(range(1,13)))
        self.assertEqual(v["PROD_WASTE"]["actual"],Decimal(208)/10000)
        self.assertEqual(v["FIN_REVENUE"]["actual"],10800)
        self.assertIsNone(v["PROD_OEE"]["actual"])
        self.assertIsNone(v["QC_DPMO"]["actual"])
        self.assertEqual(v["QC_DPMO"]["reviewed"],2)
        one=reference(defs,rows,[2])
        self.assertEqual(one["QC_DPMO"]["actual"],0)
        self.assertEqual(one["PROD_OEE"]["actual"],Decimal(".8"))
        self.assertEqual(one["FIN_REVENUE"]["actual"],-200)
        self.assertIsNone(reference(defs,rows[1:],list(range(1,13)))["PROD_WASTE"]["actual"])
        with self.assertRaises(ValueError):reference(defs,rows+[rows[0]],[1])
    def test_contract(self):
        for patch in ({"metrics":["unknown"]},{"metrics":["PROD_WASTE","PROD_WASTE"]},{"months":["x"]*12},{"scope":""}):
            with self.subTest(patch=patch),self.assertRaises(ValueError):prepare({**request(),**patch})
        for patch in ({"source":""},{"monthly_scope_confirmed":False},{"target":.05}):
            r=request();r["benchmarks"]["PROD_WASTE"].update(patch)
            with self.assertRaises(ValueError):prepare(r)
    def test_native_three_locales(self):
        with tempfile.TemporaryDirectory() as d:
            for lang in ("fa","en","bilingual"):
                for demo in (False,True):
                    with self.subTest(lang=lang,demo=demo):
                        p=Path(d)/(lang+str(demo)+".xlsx")
                        result=build(p,request(lang),demo=demo)
                        self.assertEqual(result["expected"]["PROD_WASTE"]["actual"],Decimal(".0208") if demo else None)
                        with zipfile.ZipFile(p) as z:
                            self.assertIsNone(z.testzip())
                            self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                            table=ET.fromstring(z.read("xl/tables/table1.xml"))
                            self.assertEqual(table.get("ref"),"A4:H42" if demo else "A4:H6")
                            self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),2)
                            rep=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                            for addr,v in (("E11",.0208),("E12",10800)):
                                c=cell(rep,addr)
                                self.assertIn("SUMIFS",c.find("m:f",N).text)
                                if demo:self.assertAlmostEqual(float(c.find("m:v",N).text),v)
                                else:self.assertFalse(c.find("m:v",N).text)
                            for addr in ("E13","E14","G11","H11"):
                                self.assertFalse(cell(rep,addr).find("m:v",N).text)
                            self.assertIn("ISNUMBER",cell(rep,"I11").find("m:f",N).text)
                            cfg=ET.fromstring(z.read("xl/worksheets/sheet3.xml"))
                            self.assertEqual(float(cell(cfg,"Q19").find("m:v",N).text),2)
                            self.assertEqual(float(cell(cfg,"R19").find("m:v",N).text),3)
                            chart=ET.fromstring(z.read("xl/charts/chart1.xml"))
                            self.assertEqual(len(chart.findall(".//c:barChart/c:ser",N)),1)
                            self.assertEqual(len(chart.findall(".//c:lineChart/c:ser",N)),2)
                            self.assertEqual(len(chart.findall(".//c:valAx",N)),1)
                            self.assertIn(b"FF123456",z.read("xl/styles.xml"))
if __name__=="__main__":unittest.main()
