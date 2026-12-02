"""P05 independent scope arithmetic and OOXML structure; not live Excel execution."""
import sys,tempfile,unittest,zipfile
from datetime import date
from decimal import Decimal
from pathlib import Path
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from report_engine import Period,validate_periods,scope_formula,report_formulas,summarize
from build_interactive_examples import build
N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main","c":"http://schemas.openxmlformats.org/drawingml/2006/chart"}

def row(d,p,m,n,b,valid=True):
    return dict(date=d,product=p,machine=m,numerator=n,denominator=b,valid=valid)

class ReportEngineTests(unittest.TestCase):
    def setUp(self):
        self.rows=[row(date(2026,1,1),"A","1",10,100),
                   row(date(2026,1,31),"B","2",18,900),
                   row(date(2026,2,1),"A","2",5,200),
                   row(date(2026,4,1),"A","1",4,100)]
        self.jan=Period("Jan",date(2026,1,1),date(2026,2,1))
        self.q1=Period("Q1",date(2026,1,1),date(2026,4,1))
    def test_month_quarter_and_dimensions(self):
        all_=summarize(self.rows,self.jan,{"product":"All","machine":"All"})
        self.assertEqual(all_["count"],2)
        self.assertEqual(all_["rate"],Decimal(".028"))
        self.assertEqual(summarize(self.rows,self.q1,{"product":"A","machine":"All"})["denominator"],300)
        self.assertEqual(summarize(self.rows,self.q1,{"product":"A","machine":"2"})["rate"],Decimal(".025"))
        self.assertIsNone(summarize(self.rows,self.jan,{"product":"A","machine":"2"})["rate"])
    def test_append_zero_invalid(self):
        rows=self.rows+[row(date(2026,1,5),"A","1",0,100)]
        self.assertEqual(summarize(rows,self.jan,{"product":"A"})["rate"],Decimal(".05"))
        self.assertEqual(summarize(rows[-1:],self.jan,{"product":"A"})["rate"],0)
        rows.append(row(date(2026,5,1),"A","1",None,None,False))
        result=summarize(rows,self.jan,{"product":"A"})
        self.assertEqual(result["invalid"],1)
        self.assertIsNone(result["rate"])
    def test_period_validation(self):
        validate_periods([self.jan,self.q1])
        for periods in ([self.jan,self.jan],[Period("bad",date(2026,2,1),date(2026,1,1))],[Period("*",date(2026,1,1),date(2026,2,1))]):
            with self.assertRaises(ValueError):validate_periods(periods)
    def test_shared_scope_contract(self):
        f=scope_formula("RawData",date_header="Date",status_header="State",start="Report!$B$7",end="Report!$D$7",
                        filters=[("Product","Report!$B$5"),("Machine","Report!$B$6")],controls_valid="Data!$K$1")
        self.assertIn("EXACT([[#This Row],[Product]],Report!$B$5)",f)
        self.assertIn("[[#This Row],[Date]]<Report!$D$7",f)
        self.assertIn(",-1",f)
        result=report_formulas("RawData",included="Scope",numerator="Waste",denominator="Input",controls_valid="Data!$K$1")
        self.assertIn("COUNTIF(RawData[Scope],-1)=0",result["rate"])
        self.assertIn("SUMIFS(RawData[Waste],RawData[Scope],1)",result["rate"])
    def test_native_examples(self):
        with tempfile.TemporaryDirectory() as d:
            for lang in ("fa","en"):
                p=Path(d)/(lang+".xlsx")
                expected=build(p,lang)
                self.assertEqual(expected["denominator"],1350)
                self.assertEqual(expected["numerator"],37)
                with zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip())
                    self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                    s=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                    self.assertEqual(s.find("m:sheetViews/m:sheetView",N).get("rightToLeft","0"),"1" if lang=="fa" else "0")
                    validations={x.get("sqref") for x in s.findall("m:dataValidations/m:dataValidation",N)}
                    self.assertTrue({"B4","B5","B6"}<=validations)
                    def cell(addr):return s.find(".//m:c[@r='"+addr+"']",N)
                    for addr,v in (("B11",5),("B12",0),("B13",1350),("B14",37),("B15",37/1350),("D19",.028)):
                        self.assertIsNotNone(cell(addr).find("m:f",N))
                        self.assertAlmostEqual(float(cell(addr).find("m:v",N).text),v)
                    self.assertIn("ReportPeriods",cell("B7").find("m:f",N).text)
                    table=ET.fromstring(z.read("xl/tables/table1.xml"))
                    self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),2)
                    self.assertEqual(table.get("ref"),"A4:H9")
                    chart=ET.fromstring(z.read("xl/charts/chart1.xml"))
                    self.assertTrue(any("$D$19:$D$30" in f.text for f in chart.findall(".//c:f",N)))
if __name__=="__main__":unittest.main()
