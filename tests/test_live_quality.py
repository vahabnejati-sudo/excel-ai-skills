"""P07-D regression checks for approved benchmark lines and assessment completeness."""
import sys,tempfile,unittest,zipfile
from pathlib import Path
from decimal import Decimal
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_quality_examples import quality_request,assessment_request
from build_live_pair import build as build_pair,prepare as prepare_pair
from build_live_assessment import build,prepare,reference
N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main","c":"http://schemas.openxmlformats.org/drawingml/2006/chart","a":"http://schemas.openxmlformats.org/drawingml/2006/main"}
def xml(z,name):return ET.fromstring(z.read(name))
def cell(tree,addr):return tree.find(".//m:c[@r='"+addr+"']",N)
class LiveQualityTests(unittest.TestCase):
    def test_approval_contract(self):
        for patch in ({"source":""},{"approved_by":""},{"scope_confirmed":False},{"target":.5},{"limit":-1},{"direction":"unknown"}):
            req=quality_request();req["benchmarks"].update(patch)
            with self.subTest(patch=patch),self.assertRaises(ValueError):prepare_pair(req)
        req=quality_request();req["benchmarks"].update(direction="higher",target=.95,limit=.9)
        prepare_pair(req)
    def test_quality_and_complaints_native(self):
        with tempfile.TemporaryDirectory() as d:
            for lang,complaints,demo in [(l,False,m) for l in ("fa","en","bilingual") for m in (False,True)]+[("fa",True,True)]:
                with self.subTest(lang=lang,complaints=complaints,demo=demo):
                    p=Path(d)/(lang+str(complaints)+str(demo)+".xlsx")
                    result=build_pair(p,quality_request(lang,complaints),demo=demo)
                    self.assertEqual(result["expected"]["rate"],Decimal(103)/700 if demo else None)
                    with zipfile.ZipFile(p) as z:
                        self.assertIsNone(z.testzip())
                        chart=xml(z,"xl/charts/chart1.xml")
                        self.assertEqual(len(chart.findall(".//c:barChart/c:ser",N)),4)
                        self.assertEqual(len(chart.findall(".//c:lineChart/c:ser",N)),2)
                        self.assertEqual(len(chart.findall(".//c:valAx",N)),1)
                        report=xml(z,"xl/worksheets/sheet1.xml")
                        for addr,v in (("B16",.005),("B17",.015)):
                            self.assertAlmostEqual(float(cell(report,addr).find("m:v",N).text),v)
                            self.assertIn("$K$9",cell(report,addr).find("m:f",N).text)
                        self.assertIn("ISNUMBER",cell(report,"C16").find("m:f",N).text)
                        self.assertIn("<=",cell(report,"C17").find("m:f",N).text)
    def test_assessment_reference(self):
        req=assessment_request("en");s,c=req["subjects"],req["criteria"];r=req["demo_rows"]
        result=reference(s,c,r)
        self.assertEqual(result["subjects"][s[0]]["score"],Decimal(".8"))
        self.assertIsNone(result["subjects"][s[1]]["score"])
        self.assertEqual(result["subjects"][s[1]]["completed"],1)
        zero=[[s[0],k["label"],0,"E","R"] for k in c]
        self.assertEqual(reference(s,c,zero)["subjects"][s[0]]["score"],0)
        dup=reference(s,c,r+[r[0]])
        self.assertEqual(dup["invalid"],2)
        self.assertIsNone(dup["subjects"][s[0]]["score"])
        bad=reference(s,c,r+[[s[1],c[1]["label"],100,"E","R"]])
        self.assertEqual(bad["invalid"],1)
        self.assertIsNone(bad["subjects"][s[0]]["score"])
        req["criteria"][0]["weight"]=.1
        with self.assertRaises(ValueError):prepare(req)
    def test_assessment_native(self):
        with tempfile.TemporaryDirectory() as d:
            for lang in ("fa","en","bilingual"):
                for demo in (False,True):
                    req=assessment_request(lang);p=Path(d)/(lang+str(demo)+".xlsx")
                    result=build(p,req,demo=demo)
                    self.assertFalse(result["release_authorized"])
                    with zipfile.ZipFile(p) as z:
                        self.assertIsNone(z.testzip())
                        table=xml(z,"xl/tables/table1.xml")
                        self.assertEqual(table.get("ref"),"A4:G8" if demo else "A4:G6")
                        self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),2)
                        report=xml(z,"xl/worksheets/sheet1.xml")
                        self.assertIn("SUMIFS",cell(report,"C10").find("m:f",N).text)
                        self.assertIn("B10=3",cell(report,"C10").find("m:f",N).text)
                        self.assertFalse(cell(report,"C11").find("m:v",N).text)
                        if demo:self.assertAlmostEqual(float(cell(report,"C10").find("m:v",N).text),.8)
                        else:self.assertFalse(cell(report,"C10").find("m:v",N).text)
                        cfg=xml(z,"xl/worksheets/sheet3.xml")
                        self.assertIn("NA()",cell(cfg,"M6").find("m:f",N).text)
if __name__=="__main__":unittest.main()
