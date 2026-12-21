"""P01-D independent structural/numeric fixture checks."""
import sys,tempfile,unittest,zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_design_examples import generate
N={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
def read(z,n):return ET.fromstring(z.read(n))
def cell(tree,addr):return tree.find(".//m:c[@r='"+addr+"']",N)
class DesignExampleTests(unittest.TestCase):
    def test_six_examples(self):
        with tempfile.TemporaryDirectory() as d:
            files=generate(d)
            self.assertEqual(len(files),6)
            for p in files:
                with self.subTest(file=p.name),zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip())
                    self.assertFalse(any(n.startswith("xl/externalLinks/") for n in z.namelist()))
                    book=read(z,"xl/workbook.xml")
                    sheets=book.findall("m:sheets/m:sheet",N)
                    first=read(z,"xl/worksheets/sheet1.xml")
                    self.assertEqual(first.find("m:sheetViews/m:sheetView",N).get("rightToLeft","0"),"1" if "-fa" in p.name else "0")
                    table=read(z,"xl/tables/table1.xml")
                    if p.name.startswith("register"):
                        self.assertEqual(len(sheets),1)
                        self.assertIsNotNone(table.find("m:autoFilter",N))
                        self.assertEqual(first.find("m:dataValidations/m:dataValidation",N).get("sqref"),"C6:C1048576")
                    elif p.name.startswith("finance"):
                        self.assertEqual(len(sheets),1)
                        self.assertEqual(len(table.findall(".//m:calculatedColumnFormula",N)),1)
                        for addr,expected in (("B3",22000000),("C3",20250000),("D3",1750000),("D7",-250000)):
                            c=cell(first,addr)
                            self.assertIsNotNone(c.find("m:f",N))
                            self.assertAlmostEqual(float(c.find("m:v",N).text),expected)
                    else:
                        self.assertEqual(len(sheets),2)
                        for addr,expected in (("A9",4500),("E9",151.5),("I9",151.5/4500)):
                            c=cell(first,addr)
                            self.assertIsNotNone(c.find("m:f",N))
                            self.assertAlmostEqual(float(c.find("m:v",N).text),expected)
                        self.assertEqual(len([n for n in z.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")]),1)
if __name__=="__main__":unittest.main()
