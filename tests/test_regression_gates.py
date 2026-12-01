import sys,unittest,tempfile,zipfile,xml.etree.ElementTree as ET
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"scripts"))
from audit_project import inspect
from build_production import build as production
from build_planning import build as planning
from spec_check import check
NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
def formula(path,cell):
    with zipfile.ZipFile(path) as z:
        r=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        return next(c.find("m:f",NS).text for c in r.findall(".//m:c",NS) if c.get("r")==cell)
class Regression(unittest.TestCase):
    def test_repo(self):
        r=inspect();self.assertEqual(r["errors"],[],r)
    def test_production_gate(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/"p.xlsx";production(p,"en","gregorian",2026,2)
            self.assertIn("B7=0",formula(p,"B19"))
    def test_planning_gates(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/"p.xlsx";planning(p,"en","gregorian",2026,"demo","kg",2)
            for cell in ("B13","B32"):
                self.assertIn("B6=0,B7=0",formula(p,cell))
    def test_spec_whitespace(self):
        keys=("criterion_id","jurisdiction","product","grade","process","matrix","parameter","method","unit")
        o={**dict.fromkeys(keys,"test"),"date":"2026-04-01","value":1,"result_status":"valid","qualifier":"=","decision_rule":"direct_numeric"}
        s={**o,"status":"approved","effective_from":"2026-01-01","spec_id":"S","revision":"1","document_id":" ","evidence_id":"E","approval_owner":"A","approved_on":"2026-01-01","operator":"<=","upper_limit":1}
        self.assertEqual(check(o,[s])["status"],"UNVERIFIED")
