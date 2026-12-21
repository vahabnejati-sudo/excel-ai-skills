"""Verify expandable table formula metadata; actual Excel append/recalculation is a separate gate."""
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from build_production import build
from audit_xlsx import scan

NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

class RawFirstProduction(unittest.TestCase):
    def test_native_calculated_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            for lang,calendar,year in [("fa","jalali",1405),("en","gregorian",2026),("bilingual","jalali",1405)]:
                with self.subTest(lang=lang):
                    path=Path(tmp)/(lang+".xlsx")
                    build(path,lang,calendar,year)
                    self.assertFalse([f for f in scan(path) if f["severity"]=="error"])
                    with zipfile.ZipFile(path) as z:
                        table=ET.fromstring(z.read("xl/tables/table1.xml"))
                        self.assertEqual(table.get("ref"),"A5:N7")
                        columns=table.findall("m:tableColumns/m:tableColumn",NS)
                        self.assertEqual(len(columns),14)
                        self.assertTrue(all(c.find("m:calculatedColumnFormula",NS) is None for c in columns[:9]))
                        for column in columns[9:]:
                            f=column.find("m:calculatedColumnFormula",NS)
                            self.assertIsNotNone(f,column.get("name"))
                            self.assertIn("#This Row",f.text)
                            if lang=="fa":
                                self.assertNotIn("Calendar!",f.text)
                        data=ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
                        self.assertTrue(any(v.get("sqref")=="C6:I1048576" for v in data.findall("m:dataValidations/m:dataValidation",NS)))
                        report=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                        fs={c.get("r"):c.find("m:f",NS).text for c in report.findall(".//m:c",NS) if c.find("m:f",NS) is not None}
                        for address in ("B7","B8","B9","B10","B11","B12","C28","C39"):
                            self.assertIn("tblProduction[",fs[address])
                        self.assertIn("B11/B9",fs["B15"])
                        self.assertIn("B7=0",fs["B19"])

if __name__=="__main__":unittest.main()
