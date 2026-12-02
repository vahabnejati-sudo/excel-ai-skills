"""P07-A synthetic configuration and package checks."""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from decimal import Decimal
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_live_pair import build,prepare

NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "c":"http://schemas.openxmlformats.org/drawingml/2006/chart"}

from build_integrated_examples import request

class IntegratedPairTests(unittest.TestCase):
    def test_three_locales_blank_and_demo(self):
        with tempfile.TemporaryDirectory() as d:
            for lang in ("fa","en","bilingual"):
                for demo in (False,True):
                    with self.subTest(lang=lang,demo=demo):
                        p=Path(d)/(lang+str(demo)+".xlsx")
                        r=build(p,request(lang),demo=demo)
                        self.assertEqual(r["expected"]["count"],3 if demo else 0)
                        self.assertEqual(r["expected"]["rate"],Decimal(103)/700 if demo else None)
                        self.assertEqual(r["visual_acceptance"],"NOT RUN")
                        with zipfile.ZipFile(p) as z:
                            self.assertIsNone(z.testzip())
                            self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                            table=ET.fromstring(z.read("xl/tables/table1.xml"))
                            self.assertEqual(table.get("ref"),"A4:G7" if demo else "A4:G6")
                            self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",NS)),2)
                            report=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                            formulas={x.get("r"):x.find("m:f",NS).text for x in report.findall(".//m:c",NS) if x.find("m:f",NS) is not None}
                            self.assertIn("LiveInput[",formulas["B15"])
                            self.assertIn("ISNUMBER",formulas["D19"])
                            self.assertTrue({"B5","B6","G8"}<={x.get("sqref") for x in report.findall("m:dataValidations/m:dataValidation",NS)})
                            chart=ET.fromstring(z.read("xl/charts/chart1.xml"))
                            self.assertEqual(len(chart.findall(".//c:barChart/c:ser",NS)),4)
                            self.assertIn(b"FF123456",z.read("xl/styles.xml"))
                            data=ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
                            def cell(addr):return data.find(".//m:c[@r='"+addr+"']",NS)
                            self.assertIsNotNone(cell("F5").find("m:f",NS))
                            if demo:
                                self.assertEqual(float(cell("D7").find("m:v",NS).text),100)
                                self.assertAlmostEqual(float(cell("T1").find("m:v",NS).text),.011)
                            else:
                                for addr in ("A5","B5","C5","D5","E5"):
                                    c=cell(addr)
                                    self.assertTrue(c is None or c.find("m:v",NS) is None)

    def test_other_domain(self):
        with tempfile.TemporaryDirectory() as d:
            result=build(Path(d)/"quality.xlsx",request("en","quality"),demo=True)
            self.assertEqual(result["expected"]["numerator"],103)
            self.assertEqual(result["expected"]["denominator"],700)

    def test_fractional_counts_rejected(self):
        r=request("en","quality");r["demo_rows"][0][-1]=100.5
        with tempfile.TemporaryDirectory() as d,self.assertRaises(ValueError):
            build(Path(d)/"bad.xlsx",r,demo=True)

    def test_explicit_contract(self):
        for patch in ({"metric_id":"invented"},{"subset":None},{"periods":[]},
                      {"dimensions":[{"header":"X","options":["All"]}]}):
            with self.subTest(patch=patch),self.assertRaises(ValueError):
                prepare({**request("en"),**patch})

if __name__=="__main__":unittest.main()
