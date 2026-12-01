import sys,unittest
from decimal import Decimal
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from kpi_math import summarize
def row(id,input,waste,hours,**kw):
    return dict(id=id,input_kg=input,waste_kg=waste,good_kg=input-waste,opening_kg=0,other_kg=0,closing_kg=0,labor_h=hours,**kw)
class KPIs(unittest.TestCase):
    def test_weighted(self):
        r=summarize([row("a",100,10,2),row("b",900,18,18)])
        self.assertEqual(r["waste_rate"],Decimal("0.028"))
        self.assertEqual(r["kg_per_person_hour"],50)
        self.assertEqual(r["person_minutes_per_kg"],Decimal("1.2"))
        self.assertEqual(r["mass_balance_kg"],0)
    def test_missing_zero_duplicate(self):
        r=summarize([row("a",0,0,0),row("b",10,1,1),row("B",10,1,1),dict(id="c")])
        self.assertEqual(r["accepted"],1)
        self.assertEqual(len(r["rejected"]),3)
        self.assertIsNone(r["waste_rate"])
        self.assertIsNone(r["kg_per_person_hour"])
    def test_nonfinite_and_negative(self):
        for v in ["NaN","Infinity",-1,True,None]:
            r=row("a",10,1,1);r["labor_h"]=v
            self.assertEqual(summarize([r])["accepted"],0)
    def test_wip(self):
        r=dict(id="a",opening_kg=20,input_kg=100,good_kg=90,waste_kg=5,other_kg=10,closing_kg=15,labor_h=4)
        self.assertEqual(summarize([r])["mass_balance_kg"],0)
