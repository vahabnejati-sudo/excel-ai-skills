"""P08-A audit positive and adversarial synthetic packages."""
import sys,tempfile,unittest,zipfile
from pathlib import Path
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
import xlsxwriter
from qa_batch import inspect,batch,area,tag,M,C

def fixture(path):
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        s=w.add_worksheet("Data")
        s.add_table("A1:B3",{"name":"QAInput","columns":[{"header":"Value"},{"header":"Twice","formula":"=[@Value]*2"}]})
        s.write_number("A2",3);s.write_formula("B2","=[@Value]*2",None,6)
        s.write_formula("B3",'=IF(ISNUMBER(A3),A3*2,"")',None,"")
        s.write_formula("D2","=NA()",None,"#N/A")
        chart=w.add_chart({"type":"column"});chart.add_series({"values":"=Data!$B$2:$B$3"})
        s.insert_chart("F2",chart)
def mutate(src,dst,part,fn):
    with zipfile.ZipFile(src) as a,zipfile.ZipFile(dst,"w",zipfile.ZIP_DEFLATED) as b:
        for name in a.namelist():
            raw=a.read(name)
            if name==part:
                root=ET.fromstring(raw);fn(root);raw=ET.tostring(root,encoding="utf-8")
            b.writestr(name,raw)
class BatchQATests(unittest.TestCase):
    def test_valid_fixture(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"good.xlsx";fixture(p);r=inspect(p)
            self.assertEqual(r["status"],"PASS",r["errors"])
            self.assertEqual(r["stats"]["calculated_columns"],1)
            self.assertEqual(r["stats"]["charts"],1)
            self.assertEqual(r["stats"]["na_cache"],1)
            self.assertEqual(r["stats"]["blank_string_cache"],1)
            self.assertEqual(batch([d])["gates"]["excel_recalculation"],"NOT RUN")
    def test_missing_formula(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"good.xlsx";q=Path(d)/"bad.xlsx";fixture(p)
            def change(root):
                c=next(x for x in root.iter(tag(M,"c")) if x.get("r")=="B3")
                c.remove(c.find(tag(M,"f")))
            mutate(p,q,"xl/worksheets/sheet1.xml",change)
            r=inspect(q);self.assertIn("MISSING_TABLE_FORMULA",{e["code"] for e in r["errors"]})
            self.assertEqual(batch([d])["status"],"FAIL")
    def test_unknown_chart_sheet(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"good.xlsx";q=Path(d)/"bad.xlsx";fixture(p)
            def change(root):next(root.iter(tag(C,"f"))).text="Absent!$A$1:$A$2"
            mutate(p,q,"xl/charts/chart1.xml",change)
            self.assertIn("CHART_UNKNOWN_SHEET",{e["code"] for e in inspect(q)["errors"]})
    def test_empty_directory_and_range(self):
        with tempfile.TemporaryDirectory() as d:self.assertEqual(batch([d])["status"],"FAIL")
        self.assertEqual(area("A1:B2"),(0,0,1,1))
        for ref in ("A0","XFE1","A1048577","B2:A1","A1:B2:C3"):
            with self.assertRaises(ValueError):area(ref)
if __name__=="__main__":unittest.main()
