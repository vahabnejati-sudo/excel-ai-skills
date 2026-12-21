"""P01-B sizing, formatting and regression tests; not a visual Excel audit."""
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"scripts"))
from theme_engine import resolve
from format_engine import NativeStyles, visible_width, fit_column, fit_row, display_value
from build_production import build

NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

class FakeWorkbook:
    def __init__(self):
        self.formats=[]
    def add_format(self,p):
        self.formats.append(p)
        return p

class FormatEngineTests(unittest.TestCase):
    def test_persian_combining_marks(self):
        self.assertEqual(visible_width("مَتن"),visible_width("متن"))
        self.assertEqual(visible_width("می‌رود"),visible_width("میرود"))
        self.assertGreater(visible_width("توضیحات طولانی"),visible_width("نام"))
        self.assertEqual(visible_width("aa\naaaa"),visible_width("aaaa"))

    def test_numeric_display_width(self):
        self.assertEqual(display_value(.0231,"percent"),"2.31%")
        self.assertEqual(display_value(1234567,"integer"),"1,234,567")
        self.assertGreater(fit_column("مبلغ",[123456789012],kind="currency").width,
                           fit_column("مبلغ",[1],kind="currency").width)

    def test_adaptive_bounds(self):
        short=fit_column("ماه",kind="text")
        long=fit_column("شرح علت مغایرت و اقدام اصلاحی",kind="description")
        self.assertGreater(long.width,short.width)
        self.assertLessEqual(long.width,44)
        extreme=fit_column("عنوان "*500,["متن "*300],kind="description")
        self.assertLessEqual(extreme.width,44)
        self.assertLessEqual(extreme.header_height,90)
        self.assertTrue(extreme.overflow)

    def test_wrapping_and_density(self):
        a=fit_row(["نام"],[18],density="compact")
        b=fit_row(["نام"],[18],density="comfortable")
        c=fit_row(["توضیح طولانی "*12],[18])
        self.assertLess(a[0],b[0])
        self.assertGreater(c[0],a[0])
        self.assertTrue(fit_row(["متن "*1000],[12])[1])
        self.assertEqual(fit_row(["متن "*1000],[12])[0],90)

    def test_cached_styles_and_formats(self):
        w=FakeWorkbook()
        s=NativeStyles(w,resolve({"locale":"fa","archetype":"finance"}),available_fonts=["B Titr","B Nazanin"])
        self.assertEqual(s.get("title")["font_name"],"B Titr")
        self.assertEqual(s.get("label")["font_name"],"B Nazanin")
        inp=s.get("input","mass")
        self.assertFalse(inp["locked"])
        self.assertIs(inp,s.get("input","mass"))
        calc=s.get("calculated","mass")
        self.assertTrue(calc["locked"])
        self.assertEqual(calc["num_format"],"#,##0.000")
        self.assertNotEqual(inp["bg_color"],calc["bg_color"])
        self.assertEqual(s.get("calculated","duration")["num_format"],"[h]:mm")
        self.assertEqual(s.get("calculated","percent")["num_format"],"0.00%")
        self.assertEqual(s.get("input","text")["num_format"],"@")
        self.assertLess(len(w.formats),10)

    def test_language_and_font_fallback(self):
        s=NativeStyles(FakeWorkbook(),resolve({"locale":"en"}),available_fonts=["Calibri"])
        self.assertEqual(s.get("label")["align"],"left")
        self.assertEqual(s.get("title")["font_name"],"Calibri")
        fa=NativeStyles(FakeWorkbook(),resolve({"locale":"fa"}))
        self.assertEqual(fa.get("label")["align"],"right")
        self.assertTrue(fa.warnings)

    def test_invalid_parameters(self):
        with self.assertRaises(ValueError):fit_column("X",kind="bad")
        with self.assertRaises(ValueError):fit_row(["x"],[10,20])
        with self.assertRaises(ValueError):NativeStyles(FakeWorkbook(),resolve({})).get("bad")
        with self.assertRaises(ValueError):NativeStyles(FakeWorkbook(),resolve({})).get("input","bad")

    def test_native_pilot_preserves_formulas(self):
        def inspect(path):
            with zipfile.ZipFile(path) as z:
                self.assertIsNone(z.testzip())
                sheets=[n for n in z.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")]
                formulas={}
                for name in sheets:
                    tree=ET.fromstring(z.read(name))
                    formulas[name]={c.get("r"):c.find("m:f",NS).text for c in tree.findall(".//m:c",NS) if c.find("m:f",NS) is not None}
                data=ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
                table=ET.fromstring(z.read("xl/tables/table1.xml"))
                style=ET.fromstring(z.read("xl/styles.xml"))
                return formulas,data,table,style
        with tempfile.TemporaryDirectory() as d:
            for lang in ("fa","en","bilingual"):
                with self.subTest(lang=lang):
                    base=Path(d)/(lang+"-base.xlsx")
                    styled=Path(d)/(lang+"-styled.xlsx")
                    build(base,lang,"jalali",1405,2)
                    build(styled,lang,"jalali",1405,2,design_request={"archetype":"food","density":"compact"})
                    a,_,ta,_=inspect(base)
                    b,data,tb,style=inspect(styled)
                    self.assertEqual(a,b)
                    self.assertEqual(ta.get("ref"),tb.get("ref"))
                    self.assertEqual([f.text for f in ta.findall(".//m:calculatedColumnFormula",NS)],
                                     [f.text for f in tb.findall(".//m:calculatedColumnFormula",NS)])
                    widths=[float(c.get("width")) for c in data.findall("m:cols/m:col",NS)]
                    self.assertGreater(len(set(widths)),2)
                    self.assertLess(max(widths),30)
                    self.assertLess(len(style.find("m:cellXfs",NS)),100)

if __name__=="__main__":
    unittest.main()
