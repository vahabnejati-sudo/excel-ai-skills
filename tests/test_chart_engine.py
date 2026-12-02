"""P02 arithmetic and native chart package tests; real Excel QA is separate."""
import sys,tempfile,unittest,zipfile,math
import xml.etree.ElementTree as ET
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from chart_engine import choose_chart, plan_scale, segments
from build_chart_examples import build
N={"c":"http://schemas.openxmlformats.org/drawingml/2006/chart",
   "a":"http://schemas.openxmlformats.org/drawingml/2006/main",
   "m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
class ChartEngineTests(unittest.TestCase):
    def test_selection(self):
        self.assertEqual(choose_chart("trend",count=12,units=["kg"]),"line")
        self.assertEqual(choose_chart("comparison",count=6,units=["kg"]),"column")
        self.assertEqual(choose_chart("comparison",count=6,units=["kg"],long_labels=True),"bar")
        self.assertEqual(choose_chart("relationship",count=20,units=["kg","hours"]),"scatter")
        self.assertEqual(choose_chart("composition",count=3,units=["kg"]),"stacked")
        with self.assertRaises(ValueError):choose_chart("comparison",count=2,units=["kg","hours"])
    def test_isolated_value(self):
        values=[.22,.51,.83,100,.62,.91]
        s=plan_scale(values)
        self.assertAlmostEqual(s.cap,1.001)
        self.assertEqual(s.shortened,(3,))
        self.assertAlmostEqual(sum(segments(100,s)),s.cap)
        self.assertGreater(segments(100,s)[2],0)
        self.assertEqual(segments(.22,s),(.22,0,0,0))
        self.assertEqual(segments(0,s),(0,0,0,0))
        self.assertEqual(segments(None,s),(None,)*4)
        self.assertEqual(values[3],100)
        self.assertEqual(plan_scale([.22,100,.83,.51,.62,.91]).shortened,(1,))
    def test_full_scale_guards(self):
        for values in ([0,0,0],[0,0,100],[1,2],[-.1,.4,100],[.1,50,100],
                       [.1,100,100],[.2,None,100],[1,2,3],[None,None,None]):
            with self.subTest(values=values):self.assertIsNone(plan_scale(values).cap)
        values=[.2,.9,100]
        self.assertIsNone(plan_scale(values,readable=False).cap)
        self.assertIsNone(plan_scale(values,thresholds=[1.2]).cap)
        self.assertIsNone(plan_scale(values,thresholds=[-.2]).cap)
        self.assertIsNotNone(plan_scale(values,thresholds=[.6,.8,None]).cap)
        self.assertIsNotNone(plan_scale([.00001,.00002,1]).cap)
        self.assertIsNone(plan_scale([.1,.2,1],ratio=10).cap)
        with self.assertRaises(ValueError):plan_scale(values,ratio=1)
    def test_missing_and_negative(self):
        self.assertEqual(segments(-2,plan_scale([-2,2,100])),(-2,0,0,0))
        self.assertEqual(segments(float("nan"),plan_scale([1,2,3])),(None,)*4)
        self.assertEqual(plan_scale([.2,None,.9,100]).shortened,(3,))
    def test_native_examples(self):
        with tempfile.TemporaryDirectory() as d:
            for lang in ("fa","en"):
                p=Path(d)/(lang+".xlsx")
                scale=build(p,lang)
                self.assertEqual(scale.shortened,(3,))
                with zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip())
                    self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                    names=[n for n in z.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")]
                    self.assertEqual(len(names),1)
                    chart=ET.fromstring(z.read(names[0]))
                    self.assertEqual(len(chart.findall(".//c:barChart/c:ser",N)),4)
                    self.assertEqual(len(chart.findall(".//c:lineChart/c:ser",N)),2)
                    self.assertEqual(len(chart.findall(".//c:valAx",N)),1)
                    self.assertEqual(chart.find(".//c:barChart/c:grouping",N).get("val"),"stacked")
                    self.assertEqual(len(chart.findall(".//c:barChart/c:ser/c:dLbls/c:dLbl/c:tx/c:strRef/c:f",N)),6)
                    colors={x.get("val") for x in chart.findall(".//a:srgbClr",N)}
                    self.assertTrue({"B45309","FFFFFF","08756B","991B1B"}<=colors)
                    report=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                    self.assertIsNotNone(report.find("m:dataValidations/m:dataValidation[@sqref='B5']",N))
                    data=ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
                    def cell(addr):return data.find(".//m:c[@r='"+addr+"']",N)
                    def value(addr):return float(cell(addr).find("m:v",N).text)
                    self.assertEqual(value("B9"),100)
                    self.assertAlmostEqual(value("H1"),1.001)
                    self.assertAlmostEqual(value("H7"),0)
                    self.assertAlmostEqual(value("J4"),0)
                    # Helper rows start at 4, isolated fourth point is row 7.
                    self.assertAlmostEqual(value("J7"),1.001*.06)
                    self.assertIn("↑",cell("L7").find("m:v",N).text)
                    self.assertIn("LARGE",cell("H1").find("m:f",N).text)
                    self.assertIn("NA()",cell("N4").find("m:f",N).text)
if __name__=="__main__":unittest.main()
