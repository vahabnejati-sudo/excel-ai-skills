import unittest,sys
from pathlib import Path
from decimal import Decimal
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from finance_math import *
class Finance(unittest.TestCase):
    def test_pnl(self):
        r=pnl([dict(zip(PNL_FIELDS,[1000,50,50,500,100,50,10,20,-10,30]))])
        self.assertEqual(r["net_sales"],900)
        self.assertEqual(r["gross_profit"],400)
        self.assertEqual(r["operating_profit"],260)
        self.assertEqual(r["net_profit"],200)
        self.assertEqual(r["net_margin"],Decimal(200)/900)
        self.assertIsNone(pnl([]))
    def test_missing(self):
        with self.assertRaises(ValueError):pnl([{}])
        self.assertIsNone(pnl([dict.fromkeys(PNL_FIELDS,0)])["gross_margin"])
    def test_cost(self):
        r=cost(dict(zip(COST_FIELDS,[20,100,10,30,20,20,15,5,4,6,50])))
        self.assertEqual(r["cogm"],180)
        self.assertEqual(r["unit_cost"],Decimal("3.6"))
        self.assertEqual(r["period_expense"],10)
        self.assertEqual(cogs(10,180,40),150)
    def test_overhead_and_pricing(self):
        self.assertEqual(fixed_allocation(100,100,60),(60,40))
        self.assertEqual(fixed_allocation(100,100,120),(100,0))
        self.assertEqual(target_price(80,"0.2"),100)
        self.assertEqual(breakeven(100,20,10),10)
        self.assertIsNone(breakeven(100,10,10))
        with self.assertRaises(ValueError):target_price(100,1)
    def test_variance_and_cash(self):
        r=cost_variances(11,12,10,10)
        self.assertEqual(r["price"]+r["usage"],r["total"])
        self.assertEqual(cash_closing(10,20,-5,4,-1),28)
    def test_cost_invalid(self):
        a=dict.fromkeys(COST_FIELDS,0);a["closing_wip"]=1
        with self.assertRaises(ValueError):cost(a)
        a["closing_wip"]=0
        self.assertIsNone(cost(a)["unit_cost"])
