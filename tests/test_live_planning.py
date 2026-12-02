"""Independent planning arithmetic and native workbook structure checks."""
import sys,tempfile,unittest,zipfile
from pathlib import Path
from decimal import Decimal
from datetime import date
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_live_planning import build,evaluate,prepare,summarize
from build_planning_examples import request
from report_engine import Period
N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main","c":"http://schemas.openxmlformats.org/drawingml/2006/chart"}

class LivePlanningTests(unittest.TestCase):
    def test_reference(self):
        r=request();_,_,p,tol=prepare(r)
        rows=[[date.fromisoformat(x[0]),*x[1:]] for x in r["demo_rows"]]
        s=summarize(rows,Period("All",p[0].start,p[-1].end),tol)
        for k,v in {"plan_count":3,"actual_count":3,"matched_count":2,"plan":150,"actual":130,
                    "capacity":350,"required":320,"overload":20,"spare":50,"attendance":300,
                    "net":270,"loss":25,"matched_plan":100,"matched_actual":90}.items():
            self.assertEqual(s[k],v)
        self.assertEqual(s["achievement"],Decimal(".9"))
        self.assertEqual(s["load"],Decimal(320)/350)
        self.assertEqual(s["loss_rate"],Decimal(25)/270)
        self.assertIsNone(summarize(rows,p[1],tol)["actual"])
        self.assertIsNone(summarize(rows,p[1],tol)["achievement"])
        self.assertIsNone(summarize([],p[0],tol)["load"])
    def test_invalid_blocks(self):
        r=request();_,_,_,tol=prepare(r);row=[date(2026,1,2),*r["demo_rows"][0][1:]]
        for idx,value in ((2,0),(1,None),(8,-1),(6,199),(7,201)):
            v=row.copy();v[idx]=value
            with self.subTest(idx=idx),self.assertRaises(ValueError):evaluate(v,tol)
        with self.assertRaises(ValueError):evaluate([date(2026,1,2)]+[None]*11,tol)
        req=request();req["demo_rows"].append(req["demo_rows"][0])
        with tempfile.TemporaryDirectory() as d,self.assertRaises(ValueError):build(Path(d)/"dup.xlsx",req,demo=True)
    def test_native_three_locales(self):
        with tempfile.TemporaryDirectory() as folder:
            for lang in ("fa","en","bilingual"):
                for demo in (False,True):
                    with self.subTest(lang=lang,demo=demo):
                        p=Path(folder)/(lang+str(demo)+".xlsx")
                        result=build(p,request(lang),demo=demo)["expected"]
                        self.assertEqual(result["overload"],20 if demo else None)
                        with zipfile.ZipFile(p) as z:
                            self.assertIsNone(z.testzip())
                            self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                            table=ET.fromstring(z.read("xl/tables/table1.xml"))
                            self.assertEqual(table.get("ref"),"A4:T8" if demo else "A4:T6")
                            self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),8)
                            report=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                            def cell(a):return report.find(".//m:c[@r='"+a+"']",N)
                            for a,v in (("B17",320),("B18",20),("B19",50),("B29",.9)):
                                self.assertIsNotNone(cell(a).find("m:f",N))
                                if demo:self.assertAlmostEqual(float(cell(a).find("m:v",N).text),v)
                                else:self.assertFalse(cell(a).find("m:v",N).text)
                            self.assertIn("PlanDaily[",cell("B18").find("m:f",N).text)
                            self.assertIn("COUNTIFS",cell("B13").find("m:f",N).text)
                            self.assertIsNotNone(report.find("m:dataValidations/m:dataValidation[@sqref='B5']",N))
                            chart=ET.fromstring(z.read("xl/charts/chart1.xml"))
                            self.assertEqual(len(chart.findall(".//c:barChart/c:ser",N)),2)
                            self.assertIn(b"FF123456",z.read("xl/styles.xml"))

if __name__=="__main__":unittest.main()
