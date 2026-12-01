import csv
import json
import re
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
from audit_xlsx import scan

class TestPackage(unittest.TestCase):
    def test_metadata_references(self):
        s=(ROOT/'SKILL.md').read_text(encoding='utf-8')
        self.assertTrue(s.startswith('---\nname: excel-professional-master\ndescription: '))
        for path in re.findall(r'\]\(([^)]+)\)',s):
            self.assertTrue((ROOT/path).is_file(),path)
        self.assertIn('فارسی',s)
        self.assertTrue((ROOT/'README.fa.md').is_file())
    def test_kpi_catalog(self):
        with (ROOT/'assets/kpi-catalog.csv').open(encoding='utf-8',newline='') as f: rows=list(csv.DictReader(f))
        self.assertGreaterEqual(len(rows),20)
        self.assertEqual(len({r['id'] for r in rows}),len(rows))
        for r in rows:
            self.assertNotIn(None,r)
            self.assertTrue(all(r.values()),r)
            self.assertRegex(r['fa'],r'[\u0600-\u06ff]')
    def test_contrast(self):
        c=json.loads((ROOT/'assets/design-tokens.json').read_text())['color']
        def lum(h):
            v=[int(h[i:i+2],16)/255 for i in (1,3,5)]
            v=[x/12.92 if x<=0.04045 else ((x+0.055)/1.055)**2.4 for x in v]
            return sum(x*y for x,y in zip(v,[0.2126,0.7152,0.0722]))
        for a,b in [('headerText','header'),('text','background'),('mutedText','surface'),('inputText','inputFill'),('success','successFill'),('warning','warningFill'),('danger','dangerFill'),('unknown','unknownFill')]:
            x,y=sorted([lum(c[a]),lum(c[b])]); self.assertGreaterEqual((y+0.05)/(x+0.05),4.5,(a,b))
    def test_blank_spec_template(self):
        with (ROOT/'assets/spec-register-template.csv').open() as f: r=csv.DictReader(f); self.assertIn('approval_owner',r.fieldnames); self.assertEqual(list(r),[])

class TestScanner(unittest.TestCase):
    def fixture(self, path, cell, extras=None):
        n='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        with ZipFile(path,'w') as z:
            z.writestr('[Content_Types].xml','<Types/>');z.writestr('_rels/.rels','<Relationships/>');z.writestr('xl/workbook.xml',f'<workbook xmlns="{n}"/>')
            z.writestr('xl/worksheets/sheet1.xml',f'<worksheet xmlns="{n}"><sheetData><row>{cell}</row></sheetData></worksheet>')
            for name,content in (extras or {}).items(): z.writestr(name,content)
    def test_clean_xml_fixture(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'x.xlsx'; self.fixture(p,'<c r="A1"><v>5</v></c>'); self.assertEqual(scan(p),[])
    def test_formula_and_cache(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'x.xlsx'; self.fixture(p,'<c r="A1" t="e"><f>#REF!</f><v>#REF!</v></c><c r="A2" t="e"><v>#N/A</v></c><c r="A3"><f>1+1</f></c>')
            self.assertEqual({x['code'] for x in scan(p)},{'FORMULA_REF','CACHED_ERROR','UNCACHED_FORMULA'})
            self.assertEqual(sum(x['severity']=='error' for x in scan(p)),2)
    def test_bad_package(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'x.xlsx'; p.write_text('not zip'); self.assertEqual(scan(p)[0]['code'],'BAD_PACKAGE')
    def test_external_and_unsafe_xml(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'x.xlsx'; self.fixture(p,'<c/>',{'xl/externalLinks/externalLink1.xml':'<x/>','xl/evil.xml':'<!DOCTYPE x [<!ENTITY y "x">]><x>&y;</x>'})
            self.assertEqual({x['code'] for x in scan(p)},{'EXTERNAL_LINK','XML_DECLARATION'})

if __name__=='__main__': unittest.main()
