import sys,unittest
from pathlib import Path
from decimal import Decimal
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from quality_math import *
class Quality(unittest.TestCase):
    def test_sampling(self):
        p=dict(kind="single_attribute",revision="synthetic",evidence="synthetic",approved_by="test",n=10,ac=1,re=2,lot_size=100)
        self.assertEqual(sampling(p,10,1)["status"],"PASS")
        self.assertEqual(sampling(p,10,2)["status"],"FAIL")
        self.assertFalse(sampling(p,10,0)["release_authorized"])
        for bad in [{**p,"re":3},{**p,"ac":None},{**p,"evidence":" "},{**p,"lot_size":5}]:
            self.assertEqual(sampling(bad,10,1)["status"],"UNVERIFIED")
        self.assertEqual(sampling(p,9,0)["status"],"UNVERIFIED")
    def test_capability(self):
        x=capability([9,10,11],7,13,1,model_approved=True)
        self.assertEqual(x["cp"],1);self.assertEqual(x["cpk"],1)
        self.assertEqual(x["pp"],1);self.assertEqual(x["ppk"],1)
        self.assertIsNone(capability([10,10],7,13,model_approved=True)["pp"])
        with self.assertRaises(ValueError):capability([9,10],7,13)
    def test_imr(self):
        x=imr_baseline([9,10,11],model_approved=True)
        self.assertEqual(x["center"],10);self.assertEqual(x["mr_center"],1);self.assertEqual(x["mr_ucl"],Decimal("3.267"))
        with self.assertRaises(ValueError):imr_baseline([1,1],model_approved=True)
    def test_coverage(self):
        r=quality_rates(100,98,1,1)
        self.assertTrue(r["review_required"]);self.assertEqual(r["coverage"],Decimal("0.99"))
        self.assertEqual(r["unverified"],1)
        self.assertIsNone(quality_rates(0,0,0,0)["conformity"])
        with self.assertRaises(ValueError):quality_rates(1,2,0,0)
    def test_dpmo(self):
        self.assertEqual(dpmo(2,1000),2000);self.assertIsNone(dpmo(0,0))
        with self.assertRaises(ValueError):dpmo(2,1)
