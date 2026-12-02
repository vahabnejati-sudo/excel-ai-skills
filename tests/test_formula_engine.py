"""P04 independent calculations and native formula contract tests."""
import sys
import unittest
from datetime import datetime
from decimal import Decimal
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"scripts"))
from formula_engine import (select_method,weighted_ratio,ratio_formula,
    literal_criteria,paired_aggregate_formulas,labor_summary,labor_formula)

class FormulaEngineTests(unittest.TestCase):
    def test_capability_selection(self):
        self.assertEqual(select_method("lookup").name,"INDEX / MATCH")
        self.assertEqual(select_method("lookup",capabilities=["xlookup"]).name,"XLOOKUP")
        self.assertEqual(select_method("filter",capabilities=["dynamic_arrays"]).name,"FILTER / SORT")
        self.assertEqual(select_method("repeat_expression").name,"Helper columns")
        self.assertEqual(select_method("aggregate",capabilities=["data_model"],complex_model=True).update,"recalculate")
        self.assertEqual(select_method("aggregate",capabilities=["data_model"],complex_model=True,live=False).update,"refresh")
        self.assertEqual(select_method("import",capabilities=["power_query"],live=False).name,"Power Query")
        self.assertNotEqual(select_method("import",capabilities=["power_query"]).name,"Power Query")
        with self.assertRaises(ValueError):select_method("lookup",capabilities=["invented"])
    def test_weighted_rate(self):
        result=weighted_ratio([(10,100),(18,900),(0,0)])
        self.assertEqual(result["rate"],Decimal(".028"))
        self.assertEqual(result["numerator"],28)
        self.assertEqual(result["denominator"],1000)
        self.assertEqual(result["valid"],3)
        self.assertFalse(result["partial"])
        self.assertEqual(weighted_ratio([(0,10)])["rate"],0)
        self.assertIsNone(weighted_ratio([])["rate"])
        self.assertIsNone(weighted_ratio([(0,0)])["rate"])
    def test_invalid_pairs_and_partial(self):
        data=[(10,100),(1,0),(None,10),(0,-2),(-1,1),(1,"NaN")]
        result=weighted_ratio(data)
        self.assertIsNone(result["rate"])
        self.assertEqual(result["invalid_rows"],[2,3,4,5,6])
        partial=weighted_ratio(data,block_invalid=False)
        self.assertEqual(partial["rate"],Decimal(".1"))
        self.assertTrue(partial["partial"])
        self.assertEqual(weighted_ratio([(-1,10)],allow_signed=True,factor=100)["rate"],-10)
    def test_literal_criteria_and_window(self):
        self.assertEqual(literal_criteria('>A*?~"'),'"=>A~*~?~~"""')
        f=paired_aggregate_formulas("RawData","Waste","Input","State",
                  valid_label="Valid",invalid_label="Invalid",date_column="Date",
                  start="$B$2",end="$C$2")
        self.assertIn('RawData[Date],">="&$B$2,RawData[Date],"<"&$C$2',f["rate"])
        self.assertIn('COUNTIFS(RawData[State],"=Invalid"',f["rate"])
        self.assertIn("SUMIFS(RawData[Waste]",f["numerator"])
        self.assertIn("ISNUMBER($B$2)",f["rate"])
        self.assertIn('ISNUMBER(B2)',ratio_formula("A2","B2"))
        with self.assertRaises(ValueError):ratio_formula("A2+1","B2")
        with self.assertRaises(ValueError):paired_aggregate_formulas("RawData","Waste","Input","State",date_column="Date")
    def test_labor_overnight_and_factors(self):
        rows=[{"person":"A","start":datetime(2026,1,1,23),"end":datetime(2026,1,2,1),"stop_minutes":20,"factor":1},
              {"person":"B","start":datetime(2026,1,1,23),"end":datetime(2026,1,2,1),"stop_minutes":20,"factor":".5"}]
        result=labor_summary(rows)
        self.assertEqual(result["person_minutes"],150)
        self.assertEqual(result["valid"],2)
        self.assertIn("*1440",labor_formula("A2","B2","C2","D2"))
        self.assertIn("D2<=1",labor_formula("A2","B2","C2","D2"))
    def test_overlap_and_invalid_stop(self):
        def seg(person,start,end,stop=0):
            return {"person":person,"start":datetime(2026,1,1,start),"end":datetime(2026,1,1,end),"stop_minutes":stop,"factor":1}
        rows=[seg("A",8,10),seg("A",9,11),seg("B",9,10),seg("C",9,10,61)]
        result=labor_summary(rows)
        self.assertIsNone(result["person_minutes"])
        self.assertEqual(result["issues"],{4:"INVALID_SEGMENT",1:"OVERLAP",2:"OVERLAP"})
        self.assertEqual(labor_summary(rows,block_invalid=False)["person_minutes"],60)
        self.assertEqual(labor_summary([seg("A",8,9),seg("A",9,10)])["person_minutes"],120)
if __name__=="__main__":unittest.main()
