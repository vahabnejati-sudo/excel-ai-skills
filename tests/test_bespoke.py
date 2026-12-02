"""P07-F independent calculations and native custom workbook structure."""
import sys,tempfile,unittest,zipfile
from pathlib import Path
from decimal import Decimal
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_bespoke import build,prepare,evaluate_rows,reference
from build_bespoke_examples import request
N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
def cell(tree,addr):return tree.find(".//m:c[@r='"+addr+"']",N)
class BespokeTests(unittest.TestCase):
    def test_oracle(self):
        req=request("en","study");_,_,fields,keys,calcs,sums,_=prepare(req)
        rows=req["demo_rows"]
        result=reference(evaluate_rows(fields,keys,calcs,rows),sums)
        self.assertEqual(result["valid"],3)
        self.assertEqual(result["summaries"]["Total pages"],50)
        self.assertEqual(result["summaries"]["Weighted progress"],Decimal(50)/130)
        result=reference(evaluate_rows(fields,keys,calcs,rows+[rows[0]]),sums)
        self.assertEqual(result["invalid"],2)
        self.assertIsNone(result["summaries"]["Total pages"])
        result=reference(evaluate_rows(fields,keys,calcs,[["001","2026-01-01",0,0]]),sums)
        self.assertEqual(result["invalid"],1)
        self.assertIsNone(result["summaries"]["Weighted progress"])
    def test_expression_and_header_guards(self):
        for expr in ({"field":"Unknown"},{"formula":"=WEBSERVICE(A1)"},{"field":"Progress"},{"constant":True}):
            r=request("en");r["calculations"][0]["expression"]=expr
            with self.subTest(expr=expr),self.assertRaises(ValueError):prepare(r)
        for name in ("ID","Status","Bad[header]"):
            r=request("en");r["calculations"][0]["header"]=name
            with self.subTest(name=name),self.assertRaises(ValueError):prepare(r)
    def test_missing_numeric_is_not_zero(self):
        r=request("en","study")
        r["fields"][2]["required"]=False
        _,_,f,k,c,s,_=prepare(r)
        result=reference(evaluate_rows(f,k,c,[["001","2026-01-01",None,10]]),s)
        self.assertEqual(result["invalid"],1)
        self.assertIsNone(result["summaries"]["Weighted progress"])
        result=reference(evaluate_rows(f,k,c,[["001","2026-01-01",0,10]]),s)
        self.assertEqual(result["invalid"],0)
        self.assertEqual(result["summaries"]["Weighted progress"],0)
    def test_native_examples(self):
        with tempfile.TemporaryDirectory() as folder:
            for lang in ("fa","en","bilingual"):
                for scenario in ("register","study","research"):
                    for demo in (False,True):
                        with self.subTest(lang=lang,scenario=scenario,demo=demo):
                            p=Path(folder)/(lang+scenario+str(demo)+".xlsx")
                            result=build(p,request(lang,scenario),demo=demo)
                            self.assertEqual(result["sheets"],1 if scenario=="register" else 2)
                            with zipfile.ZipFile(p) as z:
                                self.assertIsNone(z.testzip())
                                self.assertFalse(any(n.startswith(("xl/externalLinks/","xl/charts/")) for n in z.namelist()))
                                table=ET.fromstring(z.read("xl/tables/table1.xml"))
                                self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),{"register":1,"study":2,"research":3}[scenario])
                                data=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                                self.assertEqual(data.find("m:sheetViews/m:sheetView",N).get("rightToLeft","0"),"0" if lang=="en" else "1")
                                if scenario=="register":
                                    self.assertNotIn("xl/worksheets/sheet2.xml",z.namelist())
                                    if demo:
                                        self.assertIn(b"=literal",z.read("xl/sharedStrings.xml"))
                                        self.assertIsNone(cell(data,"D5").find("m:f",N))
                                else:
                                    rep=ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
                                    expected=(50,50/130) if scenario=="study" else (1,)
                                    for i,v in enumerate(expected,9):
                                        c=cell(rep,"B"+str(i))
                                        self.assertIn("SUMIFS",c.find("m:f",N).text)
                                        if demo:self.assertAlmostEqual(float(c.find("m:v",N).text),v)
                                        else:self.assertFalse(c.find("m:v",N).text)
if __name__=="__main__":unittest.main()
