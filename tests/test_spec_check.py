import sys,unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from spec_check import check
class Spec(unittest.TestCase):
    def setUp(self):
        self.o=dict(criterion_id="synthetic",jurisdiction="test",product="test",grade="A",process="test",matrix="test",parameter="test",method="test",unit="test",date="2026-06-01",value=10,result_status="valid",qualifier="=",decision_rule="direct_numeric")
        self.s={**self.o,"spec_id":"S1","revision":"1","status":"approved","effective_from":"2026-01-01","effective_to":"2027-01-01","document_id":"synthetic","evidence_id":"synthetic","approval_owner":"test","approved_on":"2025-12-01","operator":"<=","upper_limit":10}
    def test_limits(self):
        self.assertEqual(check(self.o,[self.s])["status"],"PASS")
        self.assertEqual(check(self.o,[{**self.s,"operator":"<"}])["status"],"FAIL")
        self.assertFalse(check(self.o,[self.s])["release_authorized"])
    def test_unknown(self):
        for specs in [[],[self.s,self.s],[{**self.s,"unit":"other"}],[{**self.s,"upper_limit":None}],[{**self.s,"effective_to":"2026-06-01"}],[{**self.s,"approved_on":"2026-07-01"}]]:
            self.assertEqual(check(self.o,specs)["status"],"UNVERIFIED")
    def test_measurement(self):
        for change in [{"qualifier":"<"},{"result_status":"pending"},{"decision_rule":"uncertainty"},{"value":"NaN"}]:
            self.assertEqual(check({**self.o,**change},[self.s])["status"],"UNVERIFIED")
