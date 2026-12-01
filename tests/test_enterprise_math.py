import unittest,sys
from decimal import Decimal
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from enterprise_math import catalog,evaluate,rollup
C=catalog()
def row(id,m,n,d=None,**kw):
    return dict(metric_id=id,month=m,numerator=n,denominator=d,evidence_id="synthetic",reviewed="Y",**kw)
class Enterprise(unittest.TestCase):
    def test_catalog(self):
        self.assertEqual(len(C),158);self.assertEqual(len({x["department"] for x in C.values()}),20)
    def test_weighted(self):
        k=C["PROD_WASTE"];r=[row(k["id"],1,10,100),row(k["id"],2,18,900)]
        self.assertEqual(rollup(k,r,[1,2]),Decimal("0.028"))
        self.assertIsNone(rollup(k,r,[1,2,3]))
        self.assertIsNone(rollup(k,r+[r[0]],[1,2]))
    def test_thresholds(self):
        k=C["PROD_WASTE"]
        for target,limit,status in [(".04",".05","TARGET_MET"),(".02",".05","TARGET_MISSED"),(".01",".02","OUTSIDE_LIMIT"),(".05",".01","REVIEW_THRESHOLD")]:
            r=row(k["id"],1,3,100,target=target,limit=limit,threshold_evidence="approved synthetic")
            self.assertEqual(evaluate(k,r)["status"],status)
        self.assertEqual(evaluate(k,row(k["id"],1,3,100,target=".04"))["status"],"REVIEW_THRESHOLD")
    def test_zero_missing_signed(self):
        k=C["FIN_NET"]
        self.assertEqual(evaluate(k,row(k["id"],1,0))["actual"],0)
        self.assertEqual(evaluate(k,row(k["id"],1,-50))["actual"],-50)
        self.assertEqual(evaluate(k,{})["status"],"NO_DATA")
        self.assertEqual(evaluate(C["QC_PASS"],row("QC_PASS",1,4,3))["status"],"INVALID")
        self.assertEqual(evaluate(C["QC_PASS"],row("QC_PASS",1,0,0))["status"],"INVALID")
    def test_nonadditive_and_scale(self):
        k=C["WH_STOCK"]
        self.assertIsNone(rollup(k,[row(k["id"],1,100),row(k["id"],2,200)],[1,2]))
        self.assertEqual(evaluate(C["QC_DPMO"],row("QC_DPMO",1,2,1000))["actual"],2000)
        self.assertEqual(evaluate(C["QC_DPMO"],row("QC_DPMO",1,"0.5",1000))["status"],"INVALID")
        self.assertEqual(evaluate(C["QC_DPMO"],row("QC_DPMO",1,1001,1000))["status"],"INVALID")
