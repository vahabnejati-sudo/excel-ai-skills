"""Verify language separation in visible generated workbook UI.

Formula syntax, technical identifiers in hidden cells, Excel error codes, and
arbitrary user-entered source data are outside the presentation-language check.
"""
import re
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_production import build as production
from build_planning import build as planning
from build_quality import build as quality
from build_finance import build as finance
from build_enterprise import build as enterprise
from workbook_locale import translate_formula
from xlsxwriter.utility import xl_cell_to_rowcol

NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
CH={"c":"http://schemas.openxmlformats.org/drawingml/2006/chart","a":"http://schemas.openxmlformats.org/drawingml/2006/main"}

def visible_strings(path):
    with zipfile.ZipFile(path) as z:
        def read(p):return ET.fromstring(z.read(p))
        ss=["".join(t.text or "" for t in s.findall(".//m:t",NS)) for s in read("xl/sharedStrings.xml").findall("m:si",NS)]
        for sheet in read("xl/workbook.xml").findall("m:sheets/m:sheet",NS):
            yield "sheet name",sheet.get("name")
        for p in z.namelist():
            if re.fullmatch(r"xl/worksheets/sheet\d+\.xml",p):
                tree=read(p)
                hidden=set()
                for col in tree.findall("m:cols/m:col",NS):
                    if col.get("hidden")=="1":
                        hidden.update(range(int(col.get("min"))-1,int(col.get("max"))))
                for row in tree.findall("m:sheetData/m:row",NS):
                    if row.get("hidden")=="1":continue
                    for cell in row.findall("m:c",NS):
                        if xl_cell_to_rowcol(cell.get("r"))[1] in hidden:continue
                        value=cell.find("m:v",NS)
                        if value is not None and value.text is not None:
                            if cell.get("t")=="s":yield p+" "+cell.get("r"),ss[int(value.text)]
                            elif cell.get("t")=="str":yield p+" "+cell.get("r"),value.text
                for rule in tree.findall("m:dataValidations/m:dataValidation",NS):
                    f=rule.find("m:formula1",NS)
                    if f is not None and rule.get("type")=="list" and f.text and f.text.startswith('"'):
                        yield p+" dropdown",f.text
            elif re.fullmatch(r"xl/charts/chart\d+\.xml",p):
                tree=read(p)
                for node in tree.findall(".//a:t",CH)+tree.findall(".//c:strCache/c:pt/c:v",CH):
                    if node.text:yield p,node.text

class LocaleTests(unittest.TestCase):
    def test_formula_references_and_codes(self):
        self.assertEqual(translate_formula('=IF(Report!B4="Y",1,0)',"fa","quality"),'=IF(\'گزارش\'!B4="بله",1,0)')
        self.assertEqual(translate_formula('=IF(Report!B4="Y",1,0)',"en","quality"),'=IF(Report!B4="Y",1,0)')
    def test_visible_language(self):
        with tempfile.TemporaryDirectory() as tmp:
            for lang,cal,year,currency in [("fa","jalali",1405,"IRR"),("en","gregorian",2026,"USD")]:
                builders=[
                    ("production",lambda p:production(p,lang,cal,year,2)),
                    ("planning",lambda p:planning(p,lang,cal,year,"Blank demo scope","kg",2)),
                    ("quality",lambda p:quality(p,lang,cal,year,2)),
                    ("pnl",lambda p:finance(p,"pnl",lang,cal,year,currency)),
                    ("cost",lambda p:finance(p,"cost",lang,cal,year,currency)),
                    ("enterprise",lambda p:enterprise(p,lang,cal,year,"Blank public demo",currency)),
                ]
                bad=re.compile(r"[A-Za-z]" if lang=="fa" else r"[\u0600-\u06ff]")
                for name,builder in builders:
                    with self.subTest(lang=lang,family=name):
                        path=Path(tmp)/(name+"-"+lang+".xlsx")
                        builder(path)
                        errors=[(where,value) for where,value in visible_strings(path) if value not in ("#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!") and bad.search(value)]
                        self.assertFalse(errors,errors[:20])

if __name__=="__main__":unittest.main()
