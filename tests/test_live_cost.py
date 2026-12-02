"""P07-B2 independent numeric and workbook package checks."""
import sys,tempfile,unittest,zipfile
from pathlib import Path
from decimal import Decimal
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_live_cost import build,reference
from build_cost_examples import request

N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main",
   "c":"http://schemas.openxmlformats.org/drawingml/2006/chart"}

class LiveCostTests(unittest.TestCase):
    def test_reference(self):
        r=request()
        result=reference(r["demo_rows"],r["demo_settings"],True)
        for k,v in {"materials":450,"packaging":36,"labor":300,
                    "allocated_fixed_overhead":100,"unallocated_overhead":100,
                    "cogm":966,"unit_cost":23,"period_expense":120}.items():
            self.assertEqual(result[k],v)
        self.assertIsNone(reference(r["demo_rows"],r["demo_settings"],False))
        self.assertIsNone(reference(r["demo_rows"],{},True))
        s={**r["demo_settings"],"normal_capacity":0}
        self.assertIsNone(reference(r["demo_rows"],s,True))
        s={**r["demo_settings"],"actual_activity":200}
        self.assertEqual(reference(r["demo_rows"],s,True)["allocated_fixed_overhead"],200)
        self.assertEqual(reference(r["demo_rows"],s,True)["unallocated_overhead"],0)
        s={**r["demo_settings"],"completed_qty":0}
        self.assertIsNone(reference(r["demo_rows"],s,True)["unit_cost"])
        s={**r["demo_settings"],"closing_wip":5000}
        self.assertIsNone(reference(r["demo_rows"],s,True))
        self.assertIsNone(reference(r["demo_rows"]+[["999","material_return","kg",1000,5]],r["demo_settings"],True))

    def test_native_three_locales(self):
        with tempfile.TemporaryDirectory() as folder:
            for lang in ("fa","en","bilingual"):
                for demo in (False,True):
                    with self.subTest(lang=lang,demo=demo):
                        p=Path(folder)/(lang+str(demo)+".xlsx")
                        result=build(p,request(lang),demo=demo)["expected"]
                        self.assertEqual(result["cogm"] if result else None,966 if demo else None)
                        with zipfile.ZipFile(p) as z:
                            self.assertIsNone(z.testzip())
                            self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                            table=ET.fromstring(z.read("xl/tables/table1.xml"))
                            self.assertEqual(table.get("ref"),"A4:G12" if demo else "A4:G6")
                            self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),2)
                            report=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                            def cell(a):return report.find(".//m:c[@r='"+a+"']",N)
                            self.assertIn("SUMIFS(CostLines[",cell("B11").find("m:f",N).text)
                            self.assertIn("MIN(",cell("B16").find("m:f",N).text)
                            self.assertIn("ISNUMBER",cell("B21").find("m:f",N).text)
                            for addr,value in (("B19",966),("B21",23),("B24",120)):
                                self.assertIsNotNone(cell(addr).find("m:f",N))
                                cached=cell(addr).find("m:v",N).text
                                if demo:self.assertEqual(float(cached),value)
                                else:self.assertFalse(cached)
                            chart=ET.fromstring(z.read("xl/charts/chart1.xml"))
                            self.assertEqual(len(chart.findall(".//c:barChart/c:ser",N)),1)
                            self.assertIn(b"FF123456",z.read("xl/styles.xml"))
    def test_reject_duplicate_and_invalid(self):
        for row in (["001","labor","hours",1,10],["009","unknown","kg",1,1],
                    ["009","labor","hours",-1,1],["009","labor","",1,1]):
            req=request();req["demo_rows"].append(row)
            with tempfile.TemporaryDirectory() as folder,self.assertRaises(ValueError):
                build(Path(folder)/"bad.xlsx",req,demo=True)

if __name__=="__main__":unittest.main()
