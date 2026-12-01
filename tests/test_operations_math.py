import sys,unittest
from pathlib import Path
from decimal import Decimal
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from operations_math import plan,labor,productivity,oee,standard_time,net_requirement,takt
class Operations(unittest.TestCase):
    def test_capacity(self):
        x=plan(100,3,30,300)
        self.assertEqual(x["required_person_min"],330)
        self.assertEqual(x["gap_person_min"],-30)
        self.assertEqual(x["max_good_qty"],90)
        self.assertIsNone(plan(10,2,0,0)["load_ratio"])
        with self.assertRaises(ValueError):plan(10,0,0,100)
    def test_labor(self):
        x=labor(480,30,300,60,60,30)
        self.assertEqual(x["net_person_h"],Decimal("7.5"))
        self.assertEqual(x["loss_ratio"],Decimal(60)/450)
        with self.assertRaises(ValueError):labor(480,30,300,60,60,0)
        self.assertIsNone(labor(0,0,0,0,0,0)["loss_ratio"])
    def test_productivity(self):
        x=productivity(60,120)
        self.assertEqual(x["person_min_per_unit"],2)
        self.assertEqual(x["units_per_person_hour"],30)
        self.assertIsNone(productivity(0,0)["units_per_person_hour"])
    def test_oee(self):
        x=oee(480,400,300,270,1)
        self.assertAlmostEqual(float(x["oee"]),0.5625)
        self.assertTrue(oee(60,50,100,90,1)["performance_above_100"])
        self.assertIsNone(oee(60,0,0,0,1)["oee"])
        with self.assertRaises(ValueError):oee(60,61,10,10,1)
    def test_workstudy(self):
        self.assertEqual(standard_time(8,1,"0.2","standard"),10)
        self.assertEqual(standard_time(8,1,"0.25","normal"),10)
        with self.assertRaises(ValueError):standard_time(8,1,1,"standard")
    def test_mrp_takt(self):
        self.assertEqual(net_requirement(100,20,40,30),50)
        self.assertEqual(net_requirement(10,0,50,0),0)
        self.assertEqual(takt(480,120),4)
        self.assertIsNone(takt(480,0))
