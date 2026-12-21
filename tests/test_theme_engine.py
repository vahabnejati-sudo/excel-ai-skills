"""P01-A tests; palette math and native workbook structure, not visual acceptance."""
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"scripts"))
from theme_engine import (resolve,contrast,accessible_ink,ARCHETYPES,CONTRAST_PAIRS,
                          SEMANTIC,SERIES,CATEGORY_COLORS)
from build_production import build

class ThemeEngineTests(unittest.TestCase):
    def test_contrast_reference(self):
        self.assertAlmostEqual(contrast("#000000","#FFFFFF"),21)
        self.assertEqual(contrast("#FFFFFF","#FFFFFF"),1)
        self.assertGreaterEqual(contrast(accessible_ink("#FFFF00","#FFFFFF"),"#FFFFFF"),4.5)

    def test_all_contexts_and_languages(self):
        headers=set()
        for kind in ARCHETYPES:
            for locale in ("fa","en","bilingual"):
                t=resolve({"archetype":kind,"locale":locale})
                self.assertEqual(t["layout"]["rtl"],locale!="en")
                self.assertTrue(t["provenance"]["fallback"])
                headers.add(t["color"]["header"])
                for fg,bg in CONTRAST_PAIRS.items():
                    self.assertGreaterEqual(contrast(t["color"][fg],t["color"][bg]),4.5)
                for role in SERIES:
                    self.assertGreaterEqual(contrast(t["color"][role],"#FFFFFF"),3)
        self.assertGreaterEqual(len(headers),10)

    def test_brand_conflict_semantics(self):
        t=resolve({"owner":"Synthetic brand","brand":{"kind":"user_approved",
                   "primary":"#FF0000","secondary":"#FFFF00"}})
        self.assertEqual(t["color"]["header"],"#FF0000")
        self.assertEqual(t["color"]["headerText"],"#000000")
        for role,c in SEMANTIC.items():
            self.assertEqual(t["color"][role],c)
        self.assertNotEqual(t["color"]["actual"],t["color"]["danger"])
        self.assertNotEqual(t["color"]["accentText"],"#FFFF00")

    def test_white_brand(self):
        t=resolve({"brand":{"kind":"user_selected","primary":"#FFFFFF"}})
        self.assertGreaterEqual(contrast(t["color"]["headerText"],"#FFFFFF"),4.5)

    def test_unverified_brand_falls_back(self):
        t=resolve({"owner":"Unknown owner","archetype":"food",
                   "brand":{"kind":"unverified","primary":"#FF0000","logo_file":"logo.png","logo_permitted":True}})
        self.assertEqual(t["color"]["header"],ARCHETYPES["food"][0])
        self.assertIsNone(t["logo"]["local_file"])
        self.assertTrue(t["warnings"])

    def test_web_provenance(self):
        b={"kind":"website_inferred","primary":"#123456","source_url":"https://example.com/brand",
           "access_date":"2026-12-01","logo_file":"approved.png","logo_permitted":True}
        t=resolve({"owner":"Synthetic","brand":b})
        self.assertEqual(t["provenance"]["kind"],"website_inferred")
        self.assertFalse(t["provenance"]["identity_verified_by_resolver"])
        self.assertEqual(t["logo"]["local_file"],"approved.png")
        self.assertFalse(t["logo"]["embedded"])
        for patch in ({"source_url":"http://example.com"},{"access_date":"2026-02-30"},
                      {"source_url":"https://user:password@example.com"},
                      {"logo_file":"https://example.com/logo.png"}):
            with self.assertRaises(ValueError):
                resolve({"owner":"Synthetic","brand":{**b,**patch}})

    def test_stable_categories(self):
        categories=["محصول الف","محصول ب","دستگاه ۱"]
        a=resolve({"categories":categories,"season":"spring"})
        b=resolve({"categories":["new",*reversed(categories)],"season":"winter","archetype":"food"})
        for k in categories:
            self.assertEqual(a["categories"][k],b["categories"][k])
        for k in SEMANTIC:
            self.assertEqual(a["color"][k],b["color"][k])
        self.assertNotEqual(a["color"]["seasonAccent"],b["color"]["seasonAccent"])
        for c in CATEGORY_COLORS:
            self.assertGreaterEqual(contrast(c,"#FFFFFF"),3)

    def test_collisions_and_overrides(self):
        t=resolve({"categories":[str(i) for i in range(20)]})
        self.assertTrue(t["category_collision"])
        t=resolve({"categories":["A"],"category_overrides":{"A":"#123456"}})
        self.assertEqual(t["categories"]["A"],"#123456")
        with self.assertRaises(ValueError):
            resolve({"categories":["A"],"category_overrides":{"A":"#FFFFFF"}})

    def test_invalid_request(self):
        for request in ({"locale":"xx"},{"archetype":"unknown"},{"season":"wrong"},
                        {"brand":{"kind":"user_selected","primary":"red"}},
                        {"categories":["A","A"]},{"density":"huge"},{"unknown":True}):
            with self.subTest(request=request),self.assertRaises(ValueError):
                resolve(request)

    def test_json_cli(self):
        with tempfile.TemporaryDirectory() as folder:
            p=Path(folder)/"design.json"
            p.write_text(json.dumps({"archetype":"finance","locale":"en"}),encoding="utf-8")
            output=subprocess.check_output([sys.executable,str(ROOT/"scripts/theme_engine.py"),str(p)])
            self.assertEqual(json.loads(output)["context"]["archetype"],"finance")

    def test_production_native_theme(self):
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/"brand.xlsx"
            build(path,"fa","jalali",1405,2,design_request={
                "brand":{"kind":"user_selected","primary":"#123456","secondary":"#DEA500"}})
            with zipfile.ZipFile(path) as z:
                self.assertIsNone(z.testzip())
                styles=z.read("xl/styles.xml")
                self.assertIn(b"FF123456",styles)
                self.assertIn(b"FF991B1B",styles)
                charts=[z.read(n) for n in z.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")]
                self.assertTrue(charts)
                self.assertTrue(any(b"1D4ED8" in c for c in charts))
                self.assertTrue(any(b"08756B" in c for c in charts))
            with self.assertRaises(ValueError):
                build(Path(folder)/"bad.xlsx","fa","jalali",1405,2,design_request={"locale":"en"})

if __name__=="__main__":
    unittest.main()
