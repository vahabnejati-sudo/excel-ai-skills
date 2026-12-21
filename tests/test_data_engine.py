"""P03 tests: explicit mappings, lossless profiling, native formula structure."""
import csv
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from data_engine import decimal_value, date_key, read_csv, profile, native_checks
import xlsxwriter

NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

class DataEngineTests(unittest.TestCase):
    def test_numeric_conventions(self):
        self.assertEqual(decimal_value("۱٬۲۳۴٫۵۶",separator="٫",thousands="٬"),Decimal("1234.56"))
        self.assertEqual(decimal_value(".966"),Decimal(".966"))
        self.assertEqual(decimal_value("0200"),Decimal("200"))
        self.assertEqual(decimal_value("−۱.۲"),Decimal("-1.2"))
        self.assertEqual(decimal_value("۲٫۵٪",separator="٫",percent=True),Decimal(".025"))
        for value,options in [("1,23",{"thousands":","}),("1.2",{"separator":","}),("1,2",{}),
                              ("NaN",{}),("2%",{}),(True,{}),("1٬2٫3",{"separator":"٫","thousands":"٬"})]:
            with self.subTest(value=value),self.assertRaises(ValueError):decimal_value(value,**options)

    def test_dates(self):
        self.assertEqual(date_key("۲۰۲۴/۲/۲۹","gregorian"),"2024-02-29")
        self.assertEqual(date_key("۱۴۰۵/۹/۱","jalali",{"1405/09/01":"2026-11-22"}),"2026-11-22")
        for v in ("2023-02-29","2024/2-29","02/03/2024"):
            with self.assertRaises(ValueError):date_key(v,"gregorian")
        with self.assertRaises(ValueError):date_key("1405/09/01","jalali")

    def test_lossless_profile(self):
        headers=["کد","وزن","تاریخ","توضیحات"]
        schema={"key":["id"],"fields":[
            {"name":"id","source":"کد","kind":"identifier","required":True},
            {"name":"mass","source":"وزن","kind":"number","required":True,"minimum":"0"},
            {"name":"date","source":"تاریخ","kind":"gregorian","required":True}]}
        raw=[["0001","0","2026-01-01","=literal"],["0001","2","2026-01-02","duplicate"],
             ["0002","0.300","2026-01-03","ok"],["0003","","bad date","missing"],
             ["0004","-1","2026-01-03","negative"],["","","",""],["0005","1"]]
        result=profile(headers,[{"record":i,"values":v} for i,v in enumerate(raw,2)],schema)
        self.assertEqual([r["raw"] for r in result["rows"]],raw)
        self.assertEqual(result["counts"],{"source":7,"valid":1,"invalid":5,"blank":1})
        self.assertEqual(result["issue_counts"]["DUPLICATE_KEY"],2)
        self.assertEqual(result["unmapped_headers"],["توضیحات"])
        self.assertEqual(result["rows"][0]["normalized"]["mass"],0)
        self.assertEqual(result["rows"][0]["normalized"]["id"],"0001")
        self.assertEqual(result["rows"][2]["normalized"]["mass"],Decimal("0.300"))
        self.assertIsNone(result["rows"][3]["normalized"]["mass"])

    def test_composite_key_case_and_exact_text(self):
        fields=[{"name":k,"source":k,"kind":"identifier"} for k in ("a","b")]
        raw=[["A","01"],["a","01"],["A","1"],["A","01"],["*","?"],["x","?"]]
        result=profile(["a","b"],[{"record":i,"values":v} for i,v in enumerate(raw,2)],{"key":["a","b"],"fields":fields})
        self.assertEqual(result["counts"]["valid"],4)
        self.assertEqual(result["issue_counts"]["DUPLICATE_KEY"],2)

    def test_percent_and_conversion(self):
        fields=[{"name":"ratio","source":"p","kind":"percent","percent_input":"points"},
                {"name":"kg","source":"g","kind":"number","unit":"kg","factor":"0.001"}]
        r=profile(["p","g"],[{"record":2,"values":["2.5","2500"]}],{"fields":fields})["rows"][0]
        self.assertEqual(r["normalized"],{"ratio":Decimal(".025"),"kg":Decimal("2.500")})
        with self.assertRaises(ValueError):profile(["p"],[],{"fields":[{"name":"p","source":"p","kind":"percent"}]})

    def test_csv_ragged_and_bom(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"source.csv"
            p.write_text('\ufeffid,notes\n001,"hello, world"\n002\n\n003,extra,field\n',encoding="utf-8")
            h,rows=read_csv(p)
            self.assertEqual(h,["id","notes"])
            self.assertEqual([r["values"] for r in rows],[["001","hello, world"],["002"],[],["003","extra","field"]])
            self.assertEqual(rows[-1]["record"],5)
            p.write_text("x,x\n1,2\n",encoding="utf-8")
            with self.assertRaises(ValueError):read_csv(p)

    def test_schema_rejects_ambiguous_mapping(self):
        for schema in ({"fields":[]},{"fields":[{"name":"n","source":"missing","kind":"number"}]},
                       {"fields":[{"name":"x","source":"x","kind":"text","minimum":0}]},
                       {"fields":[{"name":"x","source":"x","kind":"number","factor":"0.001"}]}):
            with self.assertRaises(ValueError):profile(["x"],[],schema)

    def test_native_calculated_column(self):
        fields=[("شناسه","identifier",True),("وزن","number",True),("تاریخ","date",True)]
        formula=native_checks("InputData",fields,["شناسه"],valid="معتبر",invalid="نامعتبر")
        self.assertIn("SUMPRODUCT(--EXACT(InputData[شناسه]",formula)
        self.assertIn("ISNUMBER",formula)
        self.assertIn("2958465",formula)
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"input.xlsx"
            with xlsxwriter.Workbook(str(p),{"strings_to_formulas":False}) as w:
                s=w.add_worksheet("داده")
                s.add_table("A5:D7",{"name":"InputData","columns":[
                    {"header":"شناسه"},{"header":"وزن"},{"header":"تاریخ"},{"header":"وضعیت","formula":formula}]})
                s.write_formula("D6",formula,None,"")
                s.write_formula("D7",formula,None,"")
                s.write_formula("A2",'=COUNTIF(InputData[وضعیت],"نامعتبر")',None,0)
            with zipfile.ZipFile(p) as z:
                t=ET.fromstring(z.read("xl/tables/table1.xml"))
                f=t.find(".//m:calculatedColumnFormula",NS)
                self.assertIsNotNone(f)
                self.assertIn("EXACT",f.text)
                sheet=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                self.assertIn("InputData[وضعیت]",sheet.find(".//m:c[@r='A2']/m:f",NS).text)

if __name__=="__main__":unittest.main()
