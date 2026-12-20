"""P08-A audit positive and adversarial synthetic packages."""
import io,sys,tempfile,unittest,zipfile
from pathlib import Path
import xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
import xlsxwriter
from qa_batch import inspect,batch,area,tag,M,C
from audit_xlsx import scan,stream_worksheet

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
    def test_same_count_does_not_hide_a_missing_fixture(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d)/"fixtures"
            root.mkdir()
            fixture(root/"replacement.xlsx")
            report=batch([root], ["fixtures/expected.xlsx"])
            self.assertEqual(report["status"],"FAIL")
            self.assertEqual(report["gates"]["package_structure"],"PASS")
            self.assertEqual(report["inventory"]["missing"],["fixtures/expected.xlsx"])
            self.assertEqual(report["inventory"]["unexpected"],["fixtures/replacement.xlsx"])
            expected=["fixtures/replacement.xlsx"]
            self.assertEqual(batch([root],expected)["inventory"]["status"],"PASS")
            self.assertEqual(batch([root,root],expected)["inventory"]["duplicates"],expected)

    def test_valid_fixture(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"good.xlsx";fixture(p);r=inspect(p)
            self.assertEqual(r["status"],"PASS",r["errors"])
            self.assertEqual(r["stats"]["calculated_columns"],1)
            self.assertEqual(r["stats"]["charts"],1)
            self.assertEqual(r["stats"]["na_cache"],1)
            self.assertEqual(r["stats"]["empty_value_cache"],1)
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

    def test_stream_keeps_metadata_and_last_row(self):
        rows="".join(f'<row r="{i}"><c r="A{i}"><f>1+1</f><v>2</v></c></row>' for i in range(1,1001))
        xml=f'<worksheet xmlns="{M}"><sheetData>{rows}</sheetData><mergeCells><mergeCell ref="B1:C1"/></mergeCells></worksheet>'
        seen=[]
        root=stream_worksheet(io.BytesIO(xml.encode()),lambda c:seen.append(c.get("r")))
        self.assertEqual(len(seen),1000)
        self.assertEqual(seen[-1],"A1000")
        self.assertEqual(len(root.find(tag(M,"sheetData"))),0)
        self.assertEqual(root.find(".//"+tag(M,"mergeCell")).get("ref"),"B1:C1")
    def test_duplicate_cell_address(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"good.xlsx";q=Path(d)/"bad.xlsx";fixture(p)
            def change(root):
                row=next(x for x in root.iter(tag(M,"row")) if x.get("r")=="2")
                c=next(x for x in row if x.get("r")=="B2")
                row.append(ET.fromstring(ET.tostring(c)))
            mutate(p,q,"xl/worksheets/sheet1.xml",change)
            self.assertIn("DUPLICATE_CELL_ADDRESS",{e["code"] for e in inspect(q)["errors"]})
    def test_scanner_rejects_declarations_and_malformed_sheet(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"good.xlsx";fixture(p)
            for name,prefix,suffix,code in (
                ("dtd",b'<!DOCTYPE worksheet []>',b'',"XML_DECLARATION"),
                ("malformed",b'',b'<broken>',"BAD_XML")):
                q=Path(d)/(name+".xlsx")
                with zipfile.ZipFile(p) as src,zipfile.ZipFile(q,"w",zipfile.ZIP_DEFLATED) as dst:
                    for part in src.namelist():
                        raw=src.read(part)
                        if part=="xl/worksheets/sheet1.xml":
                            if prefix:raw=raw.replace(b"<worksheet",prefix+b"<worksheet",1)
                            raw+=suffix
                        dst.writestr(part,raw)
                self.assertIn(code,{f["code"] for f in scan(q)})
    def test_empty_directory_and_range(self):
        with tempfile.TemporaryDirectory() as d:self.assertEqual(batch([d])["status"],"FAIL")
        self.assertEqual(area("A1:B2"),(0,0,1,1))
        for ref in ("A0","XFE1","A1048577","B2:A1","A1:B2:C3"):
            with self.assertRaises(ValueError):area(ref)
if __name__=="__main__":unittest.main()
